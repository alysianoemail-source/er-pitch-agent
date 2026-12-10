#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
arq —— 年报查询工具（annual report query）

只做一件事：在 MinerU 解析出的 markdown 里定位、取原文、取表格。
不做的事：不解析 PDF、不判断数据价值、不写证据表。

为什么必须是工具，而不能让 agent 直接 Read 整份 md：
- 一份年报 md 有 1–2 MB、几十万字符，整份读入就把上下文烧完了
- 定位失败的模式是固定的：大小写不符、中英文科目名不符、命中的是附注不是报表正文
- 这三点用脚本一次解决，放在 prompt 里每份报告都会复发

「必须走 MinerU」怎么保证：
打开 md 之前先检查它所在目录有没有 MinerU 的产物（content_list.json 或
*_model.json）。没有就拒绝工作，并提示先跑解析脚本。PyMuPDF 出来的 txt
进不了这个工具——这是机械手段，不靠自觉。

命令：
    python tools/arq.py list
    python tools/arq.py outline annual2025
    python tools/arq.py find annual2025 "NON-CURRENT ASSETS"
    python tools/arq.py read annual2025 232329 --chars 4000
    python tools/arq.py table annual2025 232329
"""

import argparse
import bisect
import html
import pathlib
import re
import sys

DEFAULT_ROOT = "output"
CONTEXT_LINES = 12          # find 命中时上下的行数
MAX_HITS_DEFAULT = 10
MAX_READ_DEFAULT = 6000

# MinerU 产出的标志性文件，用来校验来源
MINERU_MARKERS = ("content_list.json", "_model.json", "layout.json")

# 命中所在章节含这些字样 → 提示这是附注区，不是报表正文
NOTES_MARKERS = ("notes to the financial", "附注", "附註", "財務報表附註", "财务报表附注")
# 附注区的总标题。附注内的子标题（如「3. SIGNIFICANT ACCOUNTING JUDGEMENTS」）
# 不带「notes」字样，只靠最近标题判断会漏，所以再用「附注起点之后的字符位置」兜底。
NOTES_HEADING = (
    "notes to the financial statements",
    "notes to consolidated financial statements",
    "notes to the consolidated financial statements",
    "财务报表附注",
    "財務報表附註",
)

HEADING_RE = re.compile(r"^\s{0,3}(#{1,4})\s+(.+?)\s*$")

# ── 中英文科目名同义词组 ──────────────────────────────────────────────
# 查组内任意一个，自动扩展成整组。港股用英文主键，A 股用中文。
# 只做精确匹配（归一化后），不做模糊匹配——可预期比聪明重要。
SYNONYMS = [
    ["statement of financial position", "balance sheet", "合并财务状况表", "财务状况表", "资产负债表", "資產負債表"],
    ["income statement", "statement of profit or loss", "合并损益表", "利润表", "综合收益表", "損益表"],
    ["statement of cash flows", "cash flow statement", "现金流量表", "現金流量表"],
    ["non-current assets", "非流动资产", "非流動資產"],
    ["current assets", "流动资产", "流動資產"],
    ["total assets", "资产总计", "资产总额", "總資產", "总资产"],
    ["trade and bills receivables", "trade receivables", "贸易应收款项", "应收账款", "應收賬款", "应收款项"],
    ["prepayments, other receivables and other assets", "prepayments", "预付款项", "预付款项及其他应收款", "其他应收款", "預付款項"],
    ["inventories", "存货", "存貨"],
    ["cash and cash equivalents", "现金及现金等价物", "货币资金", "貨幣資金"],
    ["contract acquisition costs", "合同取得成本", "合同取得成本"],
    ["trade payables", "贸易应付款项", "应付账款", "應付賬款", "应付款项"],
    ["other payables and accruals", "其他应付款", "其他應付款", "应计费用"],
    ["contract liabilities", "合同负债", "合约负债", "合同負債", "预收款项"],
    ["interest-bearing bank and other borrowings", "计息银行及其他借款", "有息借款", "银行借款", "银行及其他借款"],
    ["lease liabilities", "租赁负债", "租賃負債"],
    ["revenue", "收入", "营业额", "收益", "營業額", "营业收入"],
    ["cost of sales", "销售成本", "营业成本", "銷售成本"],
    ["gross profit", "毛利", "毛損"],
    ["research and development", "研发", "研發", "研发开支"],
    ["administrative expenses", "行政开支", "管理费用", "行政開支"],
    ["selling and distribution", "销售及分销", "销售费用", "銷售及分銷"],
    ["finance costs", "融资成本", "财务费用", "財務費用"],
    ["profit attributable to owners", "母公司拥有人应占", "归母", "歸母", "归属于母公司"],
    ["impairment", "减值", "減值", "减值亏损"],
    ["expected credit loss", "ecl", "预期信用损失", "預期信貸虧損", "预期信贷亏损"],
    ["related party", "关联方", "關連交易", "关连交易", "关联交易"],
    ["contingent liabilities", "或有负债", "或然負債"],
    ["capital commitments", "资本承诺", "資本承諾"],
    ["segment", "分部", "分部资料"],
    ["customer", "客户", "客戶"],
    ["supplier", "供应商", "供應商"],
]


def norm(s: str) -> str:
    """归一化：去首尾、合并空白、小写。中英文共用。"""
    return re.sub(r"\s+", " ", s.strip().lower())


def expand_keyword(keyword: str) -> tuple[list[str], str]:
    """把关键词扩展成同义词组。返回（别名列表，说明）。"""
    k = norm(keyword)
    for group in SYNONYMS:
        if k in (norm(a) for a in group):
            return [norm(a) for a in group], f"同义词组（{len(group)} 个别名）"
    return [k], "未在同义词表中，按原文匹配"


def find_docs(root: pathlib.Path) -> list[pathlib.Path]:
    """扫 parsed 目录下的 md，按修改时间倒序。"""
    docs = [p for p in root.rglob("*.md") if "parsed" in p.parts and p.is_file()]
    return sorted(docs, key=lambda p: p.stat().st_mtime, reverse=True)


def is_mineru_parsed(md: pathlib.Path) -> bool:
    """校验 md 是否 MinerU 产出：同目录得有标志文件。"""
    return any(list(md.parent.glob(f"*{m}")) for m in MINERU_MARKERS)


def resolve_doc(root: pathlib.Path, name: str) -> pathlib.Path:
    """按名字片段找文档，找不到就把候选列出来。"""
    docs = find_docs(root)
    if not docs:
        sys.exit(f"[错误] 在 {root} 下没找到已解析的 md。\n先跑解析：python tools/mineru_parse.py <pdf> --out <输出目录>")

    hits = [p for p in docs if norm(name) in norm(p.stem)]
    if not hits:
        listed = "\n".join(f"  - {p.stem}  ({p})" for p in docs[:20])
        sys.exit(f"[错误] 没找到匹配「{name}」的文档。可用文档：\n{listed}")
    if len(hits) > 1:
        # 完全同名优先，否则要求更精确
        exact = [p for p in hits if norm(p.stem) == norm(name)]
        if len(exact) == 1:
            return exact[0]
        listed = "\n".join(f"  - {p.stem}  ({p})" for p in hits)
        sys.exit(f"[错误] 「{name}」匹配到多份文档，请写得更具体：\n{listed}")
    return hits[0]


def load(md: pathlib.Path) -> tuple[str, list[str], list[int]]:
    """读文件并建行索引。返回（全文，行列表，每行起始字符位置）。"""
    if not is_mineru_parsed(md):
        sys.exit(
            f"[错误] {md.name} 不是 MinerU 解析产物（同目录缺 content_list.json）。\n"
            f"本工具只处理 MinerU 结果，请先跑：\n"
            f"  python tools/mineru_parse.py <pdf> --out {md.parent.parent}"
        )
    text = md.read_text(encoding="utf-8", errors="replace")
    lines = text.split("\n")
    offsets, pos = [], 0
    for ln in lines:
        offsets.append(pos)
        pos += len(ln) + 1
    return text, lines, offsets


def notes_start(lines: list[str], offsets: list[int]) -> int | None:
    """附注区的起始字符位置。找不到返回 None。"""
    for i, ln in enumerate(lines):
        m = HEADING_RE.match(ln)
        if not m:
            continue
        if any(norm(m.group(2)).startswith(k) for k in NOTES_HEADING):
            return offsets[i]
    return None


def heading_above(lines: list[str], idx: int) -> tuple[int, str] | tuple[None, None]:
    """向上找最近的标题行。返回（行号，标题文本）。"""
    for i in range(idx, -1, -1):
        m = HEADING_RE.match(lines[i])
        if m:
            return i, m.group(2).strip()
    return None, None


def shorten(ln: str, limit: int = 300) -> str:
    """长行截断。MinerU 会把整张表压成一行 HTML，直接打出来淹没上下文。"""
    if len(ln) <= limit:
        return ln
    rows = ln.count("<tr")
    if rows:
        return f"<表格：{rows} 行、{len(ln):,} 字符 —— 用 arq.py table 取全文>"
    return f"{ln[:limit]} …（长行截断，共 {len(ln):,} 字符 —— 用 arq.py read 取全文）"


def print_context(lines: list[str], idx: int, pad: int = CONTEXT_LINES) -> None:
    """打印命中行上下若干行，带行号。"""
    lo = max(0, idx - pad)
    hi = min(len(lines), idx + pad + 1)
    for i in range(lo, hi):
        mark = "→" if i == idx else " "
        print(f"  {mark} {i + 1:>6} | {shorten(lines[i])}")


def cmd_list(root: pathlib.Path) -> None:
    docs = find_docs(root)
    if not docs:
        print(f"在 {root} 下没有已解析的文档。")
        print("先跑：python tools/mineru_parse.py <pdf> --out <输出目录>")
        return
    print(f"已解析文档（{len(docs)} 份，root={root}）\n")
    for p in docs:
        ok = "MinerU ✓" if is_mineru_parsed(p) else "MinerU ✗（本工具会拒绝处理）"
        size = p.stat().st_size / 1024
        print(f"  {p.stem:<24} {size:>8.0f} KB  {ok}")
        print(f"  {'':<24} {p}")
    print("\n用法：python tools/arq.py outline <文档名>")


def cmd_outline(root: pathlib.Path, name: str) -> None:
    md = resolve_doc(root, name)
    text, lines, offsets = load(md)
    print(f"# {md.stem} · {len(text):,} 字符 · {len(lines):,} 行\n")
    print("章节结构（字符位置用 arq.py read <文档> <位置> 取原文）：\n")
    found = 0
    for i, ln in enumerate(lines):
        m = HEADING_RE.match(ln)
        if m:
            indent = "  " * (len(m.group(1)) - 1)
            print(f"  {offsets[i]:>8,}  {indent}{m.group(2).strip()}")
            found += 1
    if not found:
        print("  （没有 markdown 标题。MinerU 对某些版式不出标题，改用 find 定关键词。）")


def cmd_find(root: pathlib.Path, name: str, keyword: str, max_hits: int) -> None:
    md = resolve_doc(root, name)
    text, lines, offsets = load(md)

    aliases, why = expand_keyword(keyword)
    low = text.lower()

    raw = []
    for a in aliases:
        start = 0
        while True:
            i = low.find(a, start)
            if i < 0:
                break
            raw.append((i, a))
            start = i + len(a)
    raw.sort()

    # 去重：同一行只留一个。MinerU 把整张表压成一行，一行里能命中十几次，
    # 按字符距离去重不够——232,329 和 232,871 是同一张表。
    hits = []
    seen_lines = set()
    for pos, a in raw:
        idx = bisect.bisect_right(offsets, pos) - 1
        if idx in seen_lines:
            continue
        if hits and pos - hits[-1][0] < 5:
            continue
        seen_lines.add(idx)
        hits.append((pos, a))

    if not hits:
        print(f"没找到「{keyword}」（{why}）。")
        print("\n可能的下一步：")
        print("  1. python tools/arq.py outline <文档>   —— 先看章节名，确认科目怎么叫的")
        print("  2. 换一个更短的关键词再试，例如只查「prepayment」")
        print("  3. 读合并财务状况表原文一页，抄下科目名——清单 F0 的硬规则")
        return

    print(f"「{keyword}」命中 {len(hits)} 处（{why}）")
    print(f"别名：{' / '.join(aliases)}\n")

    ns = notes_start(lines, offsets)
    if ns is not None:
        print(f"（附注区起于字符 {ns:,}，其后命中会标注）\n")

    for n, (pos, a) in enumerate(hits[:max_hits], 1):
        idx = bisect.bisect_right(offsets, pos) - 1
        h_idx, h_text = heading_above(lines, idx)
        head = f"章节「{h_text}」" if h_text else "无标题"
        print(f"── [{n}] 字符 {pos:,} · 第 {idx + 1} 行 · {head} ──")

        in_notes = (h_text and any(m in h_text.lower() for m in NOTES_MARKERS)) or (
            ns is not None and pos >= ns
        )
        if in_notes:
            print("  ⚠ 该命中位于附注区，不是报表正文。附注给的是明细，表内数字要去合并报表取。")

        print_context(lines, idx)
        print()

    if len(hits) > max_hits:
        print(f"（还有 {len(hits) - max_hits} 处未显示，加 --max 调整）\n")

    pos, _ = hits[0]
    print("下一步取原文：")
    print(f"  python tools/arq.py read {md.stem} {pos} --chars {MAX_READ_DEFAULT}")
    print(f"  python tools/arq.py table {md.stem} {pos}")


def cmd_read(root: pathlib.Path, name: str, pos: int, chars: int) -> None:
    md = resolve_doc(root, name)
    text, lines, offsets = load(md)

    if pos < 0 or pos >= len(text):
        sys.exit(f"[错误] 位置 {pos} 越界（全文 {len(text):,} 字符）")

    start = pos
    end = min(len(text), pos + chars)
    idx = bisect.bisect_right(offsets, start) - 1
    h_idx, h_text = heading_above(lines, idx)

    print(f"# {md.stem} · 字符 {start:,}–{end:,}（{end - start:,} 字）")
    if h_text:
        print(f"# 所在章节：{h_text}")
    print()
    print(text[start:end])
    if end < len(text):
        print(f"\n……（已截断，继续读：arq.py read {md.stem} {end} --chars {chars}）")


CELL_RE = re.compile(r"<t([dh])([^>]*)>(.*?)</t\1>", re.S)
ROW_RE = re.compile(r"<tr[^>]*>(.*?)</tr>", re.S)
COLSPAN_RE = re.compile(r"colspan=[\"']?(\d+)")


def html_table_to_md(ln: str) -> str | None:
    """把 MinerU 的单行 HTML 表格转成 markdown 管道表，列对不齐就没法读数。"""
    rows = []
    for raw_row in ROW_RE.findall(ln):
        cells = []
        for _tag, attrs, body in CELL_RE.findall(raw_row):
            text = html.unescape(re.sub(r"<[^>]+>", " ", body))
            text = re.sub(r"\s+", " ", text).strip()
            cells.append(text)
            # colspan 补齐空格，让分区标题落在第一列而不是错位
            m = COLSPAN_RE.search(attrs)
            if m:
                cells.extend([""] * (int(m.group(1)) - 1))
        if cells:
            rows.append(cells)
    if not rows:
        return None

    width = max(len(r) for r in rows)
    out = []
    for i, r in enumerate(rows):
        r = r + [""] * (width - len(r))
        out.append("| " + " | ".join(r) + " |")
        if i == 0:
            out.append("|" + "---|" * width)
    return "\n".join(out)


def _is_table_line(ln: str) -> bool:
    s = ln.strip()
    return s.startswith("|") or s.startswith("<tr") or s.startswith("<td") or s.startswith("<table")


def cmd_table(root: pathlib.Path, name: str, pos: int) -> None:
    md = resolve_doc(root, name)
    text, lines, offsets = load(md)

    idx = bisect.bisect_right(offsets, pos) - 1

    # 命中的不是表格行 → 往上往下各找最近的一张表
    if not _is_table_line(lines[idx]):
        up = next((i for i in range(idx, max(-1, idx - 40), -1) if _is_table_line(lines[i])), None)
        down = next((i for i in range(idx, min(len(lines), idx + 40)) if _is_table_line(lines[i])), None)
        target = up if up is not None else down
        if target is None:
            sys.exit(f"[错误] 字符 {pos} 附近 40 行内没有表格。先用 find 定位，再取表格。")
        print(f"（字符 {pos} 不在表格内，取最近的一张表：第 {target + 1} 行起）\n")
        idx = target

    lo = idx
    while lo > 0 and _is_table_line(lines[lo - 1]):
        lo -= 1
    hi = idx
    while hi + 1 < len(lines) and _is_table_line(lines[hi + 1]):
        hi += 1

    h_idx, h_text = heading_above(lines, lo)
    print(f"# {md.stem} · 表格：第 {lo + 1}–{hi + 1} 行 · 字符 {offsets[lo]:,}–{offsets[hi] + len(lines[hi]):,}")
    if h_text:
        print(f"# 所在章节：{h_text}")
    print()
    for i in range(lo, hi + 1):
        ln = lines[i]
        if ln.lstrip().startswith("<table"):
            md = html_table_to_md(ln)
            print(md if md else ln)
        else:
            print(ln)


def main() -> None:
    # Windows 控制台默认 GBK，中文和 ✓ 会直接崩。强制 UTF-8（stderr 一起改，否则报错是乱码）。
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(
        description="年报查询：在 MinerU 解析结果里定位、取原文、取表格",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    # 公共参数放在父解析器上，这样 `--root` 写在子命令前后都能用
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--root", default=DEFAULT_ROOT, help=f"parsed 所在根目录（默认 {DEFAULT_ROOT}）")

    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list", parents=[common], help="列出已解析文档")

    p = sub.add_parser("outline", parents=[common], help="输出章节标题与字符位置")
    p.add_argument("doc")

    p = sub.add_parser("find", parents=[common], help="关键词定位（大小写不敏感 + 中英同义词）")
    p.add_argument("doc")
    p.add_argument("keyword")
    p.add_argument("--max", type=int, default=MAX_HITS_DEFAULT, help=f"最多显示几处（默认 {MAX_HITS_DEFAULT}）")

    p = sub.add_parser("read", parents=[common], help="按字符区间取原文")
    p.add_argument("doc")
    p.add_argument("pos", type=int)
    p.add_argument("--chars", type=int, default=MAX_READ_DEFAULT, help=f"取多少字符（默认 {MAX_READ_DEFAULT}）")

    p = sub.add_parser("table", parents=[common], help="取该位置所在的完整表格")
    p.add_argument("doc")
    p.add_argument("pos", type=int)

    args = parser.parse_args()
    root = pathlib.Path(args.root).resolve()

    if args.cmd == "list":
        cmd_list(root)
    elif args.cmd == "outline":
        cmd_outline(root, args.doc)
    elif args.cmd == "find":
        cmd_find(root, args.doc, args.keyword, args.max)
    elif args.cmd == "read":
        cmd_read(root, args.doc, args.pos, args.chars)
    elif args.cmd == "table":
        cmd_table(root, args.doc, args.pos)


if __name__ == "__main__":
    main()
