# -*- coding: utf-8 -*-
"""
单 sheet 经营驱动模型生成器（迈富时 02556.HK）

设计原则
--------
1. 只要 1 个 sheet。左边拆商业模型（怎么赚钱、怎么增长），右边放带颜色的假设。
   左边公式引用右边假设，假设一改，全表重算。
2. 颜色沿用卖方惯例：
      黑 = 年报实际数
      红 = 假设（可手改，也是全表唯一输入端）
      蓝 = 公式计算
3. 毛利必须"算出来"，不能倒推。AI应用拆「硬件采购 / 其他成本」两条线；
   精准营销拆「流水 × (方案占比 + 投放占比 × 佣金率)」，成本即投放分成。
4. 敏感性 → 估值 → 可比，放在模型下面，不单独开 sheet。

用法
----
    python build_driver_model.py --out ../output/xxx/model_V8_driver.xlsx
"""
from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- 样式
FONT = "微软雅黑"
C_BLACK = "000000"   # 年报实际
C_RED = "C00000"     # 假设
C_BLUE = "0000FF"    # 公式
C_AXIS = "404040"

F_BASE = Font(name=FONT, size=10, color=C_BLACK)
F_BLACK = Font(name=FONT, size=10, color=C_BLACK)
F_RED = Font(name=FONT, size=10, color=C_RED, bold=True)
F_BLUE = Font(name=FONT, size=10, color=C_BLUE)
F_TITLE = Font(name=FONT, size=15, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT, size=9, color="595959")
F_SEC = Font(name=FONT, size=11, bold=True, color="1F3864")
F_HEAD = Font(name=FONT, size=9, bold=True, color="FFFFFF")
F_BOLD = Font(name=FONT, size=10, bold=True, color=C_BLACK)
F_TOTAL = Font(name=FONT, size=10, bold=True, color="1F3864")
F_NOTE = Font(name=FONT, size=9, color="595959")
F_LEGEND = Font(name=FONT, size=9, color="404040", bold=True)

FILL_TITLE = PatternFill("solid", fgColor="1F3864")
FILL_SEC = PatternFill("solid", fgColor="D9E1F2")
FILL_HEAD = PatternFill("solid", fgColor="4472C4")
FILL_INPUT = PatternFill("solid", fgColor="FDEBEA")   # 假设单元格浅红底
FILL_TOTAL = PatternFill("solid", fgColor="EDF2F9")
FILL_AXIS = PatternFill("solid", fgColor="FFF2CC")
FILL_HI = PatternFill("solid", fgColor="E2EFDA")

THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# 数字格式
N_AMT = '#,##0.0;[Red]-#,##0.0'
N_AMT2 = '#,##0.00;[Red]-#,##0.00'
N_CNT = '#,##0'
N_PCT = '0.0%'
N_PCT2 = '0.00%'
N_PRICE = '0.00'
N_X = '0.0"x"'

# 列
COL_LABEL, COL_UNIT = 1, 2
COLS_HIST = [3, 4]                  # C=2024A  D=2025A
COLS_FC = [5, 6, 7]                 # E=2026E F=2027E G=2028E
COL_NOTE = 8
COL_ASP_LABEL, COL_ASP_UNIT = 10, 11
COLS_ASP = [12, 13, 14]             # L=2026E M=2027E N=2028E
COL_ASP_NOTE = 15


class Sheet:
    """按行追加的建表助手，记录每行的 key 供公式引用。"""

    def __init__(self, ws):
        self.ws = ws
        self.r = 0
        self.row = {}
        self.col = {}
        # 记录每个假设单元格，便于最后统一样式（红字+浅红底）
        self.inputs: list[tuple[int, int]] = []

    def next(self) -> int:
        self.r += 1
        return self.r

    def skip(self, n: int = 1):
        self.r += n

    def section(self, text: str, note: str = ""):
        r = self.next()
        self.ws.cell(r, COL_LABEL, text).font = F_SEC
        self.ws.cell(r, COL_LABEL).fill = FILL_SEC
        for c in range(COL_UNIT, COL_ASP_NOTE + 1):
            self.ws.cell(r, c).fill = FILL_SEC
        self.ws.row_dimensions[r].height = 22
        if note:
            self.ws.cell(r, COL_NOTE, note).font = F_NOTE
        return r

    def line(self, key, label, unit="", note="", indent=0, style="num",
             fmt=None, bold=False, total=False):
        """新建一行并登记 key。返回行号。"""
        r = self.next()
        if key:
            self.row[key] = r
        lab = "　" * indent + label
        c = self.ws.cell(r, COL_LABEL, lab)
        c.font = F_TOTAL if total else (F_BOLD if bold else F_BASE)
        if unit:
            u = self.ws.cell(r, COL_UNIT, unit)
            u.font = F_NOTE
            u.alignment = Alignment(horizontal="left")
        if note:
            self.ws.cell(r, COL_NOTE, note).font = F_NOTE
        if total:
            for c_ in range(COL_LABEL, COL_ASP_NOTE + 1):
                self.ws.cell(r, c_).fill = FILL_TOTAL
        return r

    # -- 写值 -------------------------------------------------------
    def hist(self, key, values, fmt=N_AMT, style="black"):
        """写 2024/2025 实际值（黑字）。values 长度 2，None 跳过。"""
        r = self.row[key]
        f = F_BLACK if style == "black" else F_BASE
        for col, v in zip(COLS_HIST, values):
            if v is None:
                continue
            c = self.ws.cell(r, col, v)
            c.font = f
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")

    def fml(self, key, formulas, fmt=N_AMT, style="blue", cols=None):
        """写公式（蓝字）。formulas 与 cols 对应。"""
        r = self.row[key]
        cols = cols or COLS_FC
        f = F_BLUE if style == "blue" else (F_TOTAL if style == "total" else F_BASE)
        for col, fx in zip(cols, formulas):
            if fx is None:
                continue
            c = self.ws.cell(r, col, fx)
            c.font = f
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")

    def asp(self, key, values, fmt=N_PCT2, note="", label=None, unit=""):
        """写右侧假设（红字+浅红底）。"""
        r = self.row[key]
        if label is not None:
            lc = self.ws.cell(r, COL_ASP_LABEL, label)
            lc.font = F_BASE
        if unit:
            self.ws.cell(r, COL_ASP_UNIT, unit).font = F_NOTE
        for col, v in zip(COLS_ASP, values):
            if v is None:
                continue
            c = self.ws.cell(r, col, v)
            c.font = F_RED
            c.fill = FILL_INPUT
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")
            c.border = BOX
            self.inputs.append((r, col))
        if note:
            nc = self.ws.cell(r, COL_ASP_NOTE, note)
            nc.font = F_NOTE
            nc.alignment = Alignment(vertical="center", wrap_text=True)


def cell(row, col, absolute=False):
    """生成单元格引用，如 $D$7 / E7。"""
    if absolute:
        return f"${get_column_letter(col)}${row}"
    return f"{get_column_letter(col)}{row}"


def add_source_sheet(wb, evidence_path: Path | None) -> None:
    """把 evidence.md 原样搬成「数据底稿」sheet。

    只搬不加工：一行一个数，每行带来源。目的是让模型里的假设能指回具体证据行，
    也让人能顺着「来源与位置」列回去核对。
    """
    ws = wb.create_sheet("数据底稿")
    ws.sheet_view.showGridLines = False

    t = ws.cell(1, 1, "数据底稿 · 由 evidence.md 自动生成，勿在本页手改")
    t.font = F_TITLE
    t.fill = FILL_TITLE
    t.alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
    ws.row_dimensions[1].height = 26

    if evidence_path is None or not Path(evidence_path).exists():
        c = ws.cell(3, 1, "未找到 evidence.md——用 --evidence 指定路径后重新生成。")
        c.font = F_NOTE
        return

    headers = ["主张 / 指标", "数值", "原文摘要", "期间 / 币种 / 单位",
               "来源与位置", "类型", "状态", "影响层"]
    for j, h in enumerate(headers, start=1):
        c = ws.cell(3, j, h)
        c.font = F_HEAD
        c.fill = FILL_HEAD
        c.alignment = Alignment(horizontal="center", vertical="center")

    rows, skipped = 0, 0
    text = Path(evidence_path).read_text(encoding="utf-8")
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        line = line.lstrip("-*>").strip()
        if "｜" in line:
            parts = [p.strip().strip("*").strip() for p in line.split("｜")]
        elif line.count("|") >= 3:
            parts = line.split("|")
            if not parts[0].strip():
                parts = parts[1:]
            if parts and not parts[-1].strip():
                parts = parts[:-1]
            parts = [p.strip().strip("*").strip() for p in parts]
        else:
            skipped += 1
            continue
        # 跳过表头行和 markdown 分隔行
        if not parts or parts[0] in {"主张 / 指标", "主张", "指标"}:
            continue
        if all(set(p) <= set("-: ") for p in parts if p):
            continue
        # evidence.md 规定的是 8 列；列数太少的行多半是说明文字或别的表，跳过
        if len(parts) < 5 or parts[0].startswith("#"):
            skipped += 1
            continue

        r = 4 + rows
        for j in range(len(headers)):
            v = parts[j] if j < len(parts) else ""
            c = ws.cell(r, j + 1, v)
            c.font = F_BASE
            c.alignment = Alignment(vertical="top", wrap_text=True)

        # 数值列尽量转成数字，方便下游公式直接引用；转不了就留原样
        nc = ws.cell(r, 2)
        try:
            nc.value = float(str(nc.value).replace(",", ""))
            nc.number_format = "General"
        except (TypeError, ValueError):
            pass

        # 类型列标色，和「经营模型」页颜色含义保持一致：假设=红底，指引=黄底
        tc = ws.cell(r, 6)
        tv = str(tc.value or "")
        if "假设" in tv:
            tc.fill = FILL_INPUT
            tc.font = F_RED
        elif "指引" in tv:
            tc.fill = FILL_AXIS
        rows += 1

    widths = {1: 34, 2: 13, 3: 42, 4: 18, 5: 30, 6: 14, 7: 9, 8: 9}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A4"

    note = ws.cell(5 + rows, 1,
                   f"共 {rows} 行；evidence.md 中 {skipped} 行不是表格式，未搬入。"
                   "假设行标红，指引行标黄。")
    note.font = F_NOTE


def build(out_path: Path, evidence_path: Path | None = None):
    wb = Workbook()
    ws = wb.active
    ws.title = "经营模型"
    S = Sheet(ws)

    # ------------------------------------------------------------ 表头
    r = S.next()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=COL_ASP_NOTE)
    c = ws.cell(r, 1, "迈富时（02556.HK）经营驱动模型")
    c.font = F_TITLE
    c.fill = FILL_TITLE
    c.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    ws.row_dimensions[r].height = 30

    r = S.next()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=COL_ASP_NOTE)
    c = ws.cell(r, 1, "单位：人民币百万元（另有标注除外）　｜　左侧＝测算　右侧＝假设（红色可改，全表唯一输入端）　｜　"
                      "预测口径：2026–2028E")
    c.font = F_SUB
    c.alignment = Alignment(vertical="center", indent=1)

    r = S.next()
    for col, txt in [(COL_LABEL, "项目"), (COL_UNIT, "单位"),
                     (3, "2024A"), (4, "2025A"), (5, "2026E"), (6, "2027E"), (7, "2028E"),
                     (COL_NOTE, "驱动逻辑 / 依据"),
                     (COL_ASP_LABEL, "假设项"), (COL_ASP_UNIT, "单位"),
                     (12, "2026E"), (13, "2027E"), (14, "2028E"),
                     (COL_ASP_NOTE, "假设依据")]:
        cc = ws.cell(r, col, txt)
        cc.font = F_HEAD
        cc.fill = FILL_HEAD
        cc.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r].height = 20

    r = S.next()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=16)
    c = ws.cell(r, 1, "图例：黑色＝年报实际数　　红色＝假设（可直接改，改完全表联动）　　蓝色＝公式计算")
    c.font = F_LEGEND
    c.fill = FILL_AXIS
    c.alignment = Alignment(vertical="center", indent=1)

    S.skip()

    # ============================================================ 一、AI应用
    S.section("一、AI 应用业务：客户数 × 单客年费（ACV）", "收入＝Σ(客户数 × ACV)，两条客户线各自驱动")

    S.line("ka_cust", "KA 客户数", "个", "年报主席报告：1,609 家（+105.5%）", indent=1, bold=False)
    S.hist("ka_cust", [783, 1609], N_CNT)
    S.asp("ka_cust", [0.50, 0.35, 0.25], N_PCT, "KA 客户增速",
          label="KA 客户数 · 同比", unit="%")
    S.fml("ka_cust", [f"={cell(S.row['ka_cust'],4)}*(1+{cell(S.row['ka_cust'],12)})",
                      f"={cell(S.row['ka_cust'],5)}*(1+{cell(S.row['ka_cust'],13)})",
                      f"={cell(S.row['ka_cust'],6)}*(1+{cell(S.row['ka_cust'],14)})"], N_CNT)

    S.line("ka_acv", "KA 单客年费 ACV", "万元/年",
           "2024 由 2025 值 ÷ (1+60.6%) 反推，保证披露增速自洽", indent=1)
    S.hist("ka_acv", [22.005, 35.341], N_AMT2)
    S.asp("ka_acv", [0.28, 0.18, 0.12], N_PCT, "ACV 增速（客单价）",
          label="KA ACV · 同比", unit="%")
    S.fml("ka_acv", [f"={cell(S.row['ka_acv'],4)}*(1+{cell(S.row['ka_acv'],12)})",
                     f"={cell(S.row['ka_acv'],5)}*(1+{cell(S.row['ka_acv'],13)})",
                     f"={cell(S.row['ka_acv'],6)}*(1+{cell(S.row['ka_acv'],14)})"], N_AMT2)

    S.line("ka_rev", "KA 收入", "", "＝客户数 × ACV ÷ 100", indent=1)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ka_cust'],col)}*{cell(S.row['ka_acv'],col)}/100"
        cc = ws.cell(S.row["ka_rev"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("smb_cust", "SMB 客户数", "个", "年报主席报告：27,000 家（+3.0%）", indent=1)
    S.hist("smb_cust", [26214, 27000], N_CNT)
    S.asp("smb_cust", [0.04, 0.04, 0.04], N_PCT, "SMB 客户增速（已近饱和）",
          label="SMB 客户数 · 同比", unit="%")
    S.fml("smb_cust", [f"={cell(S.row['smb_cust'],4)}*(1+{cell(S.row['smb_cust'],12)})",
                       f"={cell(S.row['smb_cust'],5)}*(1+{cell(S.row['smb_cust'],13)})",
                       f"={cell(S.row['smb_cust'],6)}*(1+{cell(S.row['smb_cust'],14)})"], N_CNT)

    S.line("smb_acv", "SMB 单客年费 ACV", "万元/年",
           "2024 由 2025 值 ÷ (1+33.1%) 反推", indent=1)
    S.hist("smb_acv", [2.5545, 3.400], N_AMT2)
    S.asp("smb_acv", [0.18, 0.12, 0.09], N_PCT, "ACV 增速（模块数扩张）",
          label="SMB ACV · 同比", unit="%")
    S.fml("smb_acv", [f"={cell(S.row['smb_acv'],4)}*(1+{cell(S.row['smb_acv'],12)})",
                      f"={cell(S.row['smb_acv'],5)}*(1+{cell(S.row['smb_acv'],13)})",
                      f"={cell(S.row['smb_acv'],6)}*(1+{cell(S.row['smb_acv'],14)})"], N_AMT2)

    S.line("smb_rev", "SMB 收入", "", "＝客户数 × ACV ÷ 100", indent=1)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['smb_cust'],col)}*{cell(S.row['smb_acv'],col)}/100"
        cc = ws.cell(S.row["smb_rev"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_rev", "AI 应用收入（模型还原）", "", "＝KA + SMB", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ka_rev'],col)}+{cell(S.row['smb_rev'],col)}"
        cc = ws.cell(S.row["ai_rev"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_rev_rep", "AI 应用收入（年报）", "", "分部收入表披露数")
    S.hist("ai_rev_rep", [842.161, 1486.633])

    S.line("ai_err", "还原误差", "", "＝模型 − 年报；应 <0.5%")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_rev'],col)}-{cell(S.row['ai_rev_rep'],col)}" if col <= 4 \
            else None
        if fx:
            cc = ws.cell(S.row["ai_err"], col, fx)
            cc.font = F_NOTE
            cc.number_format = N_AMT2
            cc.alignment = Alignment(horizontal="right")

    S.line("ai_g", "AI 应用收入增速", "", "模型口径")
    for col in (4, 5, 6, 7):
        fx = f"={cell(S.row['ai_rev'],col)}/{cell(S.row['ai_rev'],col-1)}-1"
        cc = ws.cell(S.row["ai_g"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_PCT
        cc.alignment = Alignment(horizontal="right")

    S.line("ka_share", "KA 收入占比", "", "从 38% 往 50% 走是全球趋势")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ka_rev'],col)}/{cell(S.row['ai_rev'],col)}"
        cc = ws.cell(S.row["ka_share"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_PCT
        cc.alignment = Alignment(horizontal="right")

    S.skip()

    # ---- 成本与毛利
    S.line("ai_hw_rate", "硬件采购成本率", "%收",
           "2025 新增：KA 私有化部署需采购硬件（附注 7 存货成本 191.1，2024 为 0）", bold=False)
    S.hist("ai_hw_rate", [0.0, 191.103 / 1486.633], N_PCT2)
    S.asp("ai_hw_rate", [0.140, 0.140, 0.135], N_PCT2, "私有化部署渗透率继续上行，硬件占比见顶",
          label="硬件采购成本率", unit="%收入")
    S.fml("ai_hw_rate", [c for c in [None, None, None]], N_PCT2)
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["ai_hw_rate"], col, f"={cell(S.row['ai_hw_rate'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_PCT2
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_hw_cost", "硬件采购成本", "", "＝AI应用收入 × 硬件成本率")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_rev'],col)}*{cell(S.row['ai_hw_rate'],col)}"
        cc = ws.cell(S.row["ai_hw_cost"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_oth_rate", "其他成本率", "%收",
           "人力＋云资源＋外包＋折旧，合并为一条；拆解见下方「成本结构还原」")
    S.hist("ai_oth_rate", [(115.666 - 0) / 842.161, (369.231 - 191.103) / 1486.633], N_PCT2)
    S.asp("ai_oth_rate", [0.120, 0.120, 0.118], N_PCT2, "规模效应小幅摊薄",
          label="其他成本率", unit="%收入")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["ai_oth_rate"], col, f"={cell(S.row['ai_oth_rate'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_PCT2
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_oth_cost", "其他成本", "", "＝AI应用收入 × 其他成本率")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_rev'],col)}*{cell(S.row['ai_oth_rate'],col)}"
        cc = ws.cell(S.row["ai_oth_cost"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_cost", "AI 应用营业成本", "", "＝硬件 + 其他", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_hw_cost'],col)}+{cell(S.row['ai_oth_cost'],col)}"
        cc = ws.cell(S.row["ai_cost"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_gp", "AI 应用毛利", "", "＝收入 − 成本（不是倒推的）", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_rev'],col)}-{cell(S.row['ai_cost'],col)}"
        cc = ws.cell(S.row["ai_gp"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_gm", "AI 应用毛利率", "", "年报：86.3% → 75.2%，模型应吻合", bold=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_gp'],col)}/{cell(S.row['ai_rev'],col)}"
        cc = ws.cell(S.row["ai_gm"], col, fx)
        cc.font = F_BOLD
        cc.number_format = N_PCT
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_cust_tot", "客户总数（KA+SMB）", "个",
           "年报「Total users」2024=26,606 / 2025=27,637，与本表口径有差")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ka_cust'],col)}+{cell(S.row['smb_cust'],col)}"
        cc = ws.cell(S.row["ai_cust_tot"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_CNT
        cc.alignment = Alignment(horizontal="right")

    S.line("ai_gp_per", "单客毛利", "万元/客户/年", "＝毛利 ÷ 客户总数")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_gp'],col)}*100/{cell(S.row['ai_cust_tot'],col)}"
        cc = ws.cell(S.row["ai_gp_per"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT2
        cc.alignment = Alignment(horizontal="right")

    S.skip()

    # ---- 成本结构还原（2025A）
    S.section("附：AI 应用成本结构还原（2025A）——回答「毛利到底怎么拆出来的」",
              "集团附注 7 按性质披露，分部落点是估算；合计锚定分部成本 369.2")

    S.line("d_hw", "硬件采购", "", "证据 A：附注 7「Cost of inventories sold」＝191,103（2024 为 0）",
           indent=1)
    cc = ws.cell(S.row["d_hw"], 4, 191.103)
    cc.font = F_BLACK
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("d_cloud", "云资源、带宽与外包交付", "",
           "证据 B：集团「服务成本（不含薪酬折旧）」1,342.8 − 精准营销流量采购 1,264.7", indent=1)
    cc = ws.cell(S.row["d_cloud"], 4, 1342.752 - 1264.660)
    cc.font = F_BLACK
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("d_dep", "折旧摊销", "", "证据 C：集团折旧摊销 55.4 × AI应用收入占比（分摊假设）",
           indent=1)
    cc = ws.cell(S.row["d_dep"], 4, 55.376 * 1486.633 / 2818.023)
    cc.font = F_BLACK
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("d_labor", "自有交付人力", "", "证据 C：残差倒挤（集团口径 COS 内薪酬仅 44.7）",
           indent=1)
    cc = ws.cell(S.row["d_labor"], 4,
                 f"=369.231-{cell(S.row['d_hw'],4)}-{cell(S.row['d_cloud'],4)}-{cell(S.row['d_dep'],4)}")
    cc.font = F_BLACK
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("d_sum", "合计", "", "应等于分部成本 369.231", total=True)
    cc = ws.cell(S.row["d_sum"], 4,
                 f"={cell(S.row['d_hw'],4)}+{cell(S.row['d_cloud'],4)}+"
                 f"{cell(S.row['d_dep'],4)}+{cell(S.row['d_labor'],4)}")
    cc.font = F_TOTAL
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("d_chk", "与分部成本差", "", "应为 0")
    cc = ws.cell(S.row["d_chk"], 4, f"={cell(S.row['d_sum'],4)}-369.231")
    cc.font = F_NOTE
    cc.number_format = N_AMT2
    cc.alignment = Alignment(horizontal="right")

    S.skip()

    # ============================================================ 二、精准营销
    S.section("二、精准营销：广告流水 × 变现结构（总额法 vs 净额法）",
              "收入＝流水×(方案占比 + 投放占比×佣金率)；成本＝投放流水分成，毛利只来自佣金与方案加价")

    S.line("pm_cust", "广告客户数", "个", "年报：912 → 722（-20.8%），客户在减少", indent=1)
    S.hist("pm_cust", [912, 722], N_CNT)
    S.asp("pm_cust", [-0.05, 0.0, 0.0], N_PCT, "大客户化，中小客户退出",
          label="广告客户数 · 同比", unit="%")
    S.fml("pm_cust", [f"={cell(S.row['pm_cust'],4)}*(1+{cell(S.row['pm_cust'],12)})",
                      f"={cell(S.row['pm_cust'],5)}*(1+{cell(S.row['pm_cust'],13)})",
                      f"={cell(S.row['pm_cust'],6)}*(1+{cell(S.row['pm_cust'],14)})"], N_CNT)

    S.line("pm_bill_per", "单客广告流水", "千元/客户",
           "2024＝7,226,050÷912；2025＝9,942,755÷722", indent=1)
    S.hist("pm_bill_per", [7226050 / 912, 9942755 / 722], N_AMT)
    S.asp("pm_bill_per", [0.12, 0.08, 0.06], N_PCT, "单客投放预算继续放大",
          label="单客流水 · 同比", unit="%")
    S.fml("pm_bill_per", [f"={cell(S.row['pm_bill_per'],4)}*(1+{cell(S.row['pm_bill_per'],12)})",
                          f"={cell(S.row['pm_bill_per'],5)}*(1+{cell(S.row['pm_bill_per'],13)})",
                          f"={cell(S.row['pm_bill_per'],6)}*(1+{cell(S.row['pm_bill_per'],14)})"], N_AMT)

    S.line("pm_bill", "广告流水（Gross billing）", "",
           "＝客户数 × 单客流水 ÷ 1000", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pm_cust'],col)}*{cell(S.row['pm_bill_per'],col)}/1000"
        cc = ws.cell(S.row["pm_bill"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_sol_share", "解决方案服务流水占比", "%流水",
           "总额法确认，100% 计入收入；2024 8.65% → 2025 12.80%", indent=1)
    S.hist("pm_sol_share", [625318 / 7226050, 1272667 / 9942755], N_PCT2)
    S.asp("pm_sol_share", [0.150, 0.170, 0.180], N_PCT2,
          "↑ 占比越高，收入越虚、毛利率越低", label="解决方案流水占比", unit="%流水")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["pm_sol_share"], col, f"={cell(S.row['pm_sol_share'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_PCT2
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_sol_gm", "解决方案服务毛利率", "%收入",
           "2024 1.31% → 2025 0.63%，基本是过账", indent=1)
    S.hist("pm_sol_gm", [(99.3 - 58.7) / 625.318 / 0.0865 if False else 0.0131,
                         0.0063], N_PCT2)
    S.asp("pm_sol_gm", [0.010, 0.012, 0.012], N_PCT2, "过账性质，不指望提升",
          label="解决方案毛利率", unit="%收入")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["pm_sol_gm"], col, f"={cell(S.row['pm_sol_gm'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_PCT2
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_comm", "投放服务佣金率", "%流水",
           "2024 1.38% → 2025 0.68%，媒体返点被压缩", indent=1)
    S.hist("pm_comm", [0.0138, 0.00677], N_PCT2)
    S.asp("pm_comm", [0.0065, 0.0062, 0.0060], N_PCT2, "平台返点持续下行",
          label="投放佣金率", unit="%流水")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["pm_comm"], col, f"={cell(S.row['pm_comm'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_PCT2
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_sol_rev", "解决方案服务收入（总额法）", "", "＝流水 × 方案占比")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pm_bill'],col)}*{cell(S.row['pm_sol_share'],col)}"
        cc = ws.cell(S.row["pm_sol_rev"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_dist_rev", "投放服务收入（净额法）", "", "＝流水 ×(1−方案占比)× 佣金率")
    for col in (3, 4, 5, 6, 7):
        fx = (f"={cell(S.row['pm_bill'],col)}*(1-{cell(S.row['pm_sol_share'],col)})"
              f"*{cell(S.row['pm_comm'],col)}")
        cc = ws.cell(S.row["pm_dist_rev"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_rev", "精准营销收入", "", "＝方案收入 + 投放佣金", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pm_sol_rev'],col)}+{cell(S.row['pm_dist_rev'],col)}"
        cc = ws.cell(S.row["pm_rev"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_rev_rep", "精准营销收入（年报）", "", "分部收入表披露数")
    S.hist("pm_rev_rep", [716.425, 1331.390])

    S.line("pm_media_pass", "投放业务媒体流水（表外）", "",
           "净额法下真实付给媒体的钱，不进收入也不进成本——这是 PS 被低估的根源")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pm_bill'],col)}*(1-{cell(S.row['pm_sol_share'],col)})"
        cc = ws.cell(S.row["pm_media_pass"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_cost", "精准营销营业成本", "",
           "＝解决方案流水对应媒体成本 ×(1−方案毛利率)；净额法投放部分不确认成本", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pm_sol_rev'],col)}*(1-{cell(S.row['pm_sol_gm'],col)})"
        cc = ws.cell(S.row["pm_cost"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_gp", "精准营销毛利", "", "＝收入 − 成本 = 方案加价 + 投放佣金", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pm_rev'],col)}-{cell(S.row['pm_cost'],col)}"
        cc = ws.cell(S.row["pm_gp"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_gm", "精准营销毛利率", "", "年报：14.0% → 5.0%，模型应吻合", bold=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pm_gp'],col)}/{cell(S.row['pm_rev'],col)}"
        cc = ws.cell(S.row["pm_gm"], col, fx)
        cc.font = F_BOLD
        cc.number_format = N_PCT
        cc.alignment = Alignment(horizontal="right")

    S.line("pm_arpu", "单客收入", "千元/客户", "年报 786 → 1,844，模型应复原", bold=False)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pm_rev'],col)}*1000/{cell(S.row['pm_cust'],col)}"
        cc = ws.cell(S.row["pm_arpu"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.skip()

    # ============================================================ 三、集团损益
    S.section("三、集团损益表：费用率直接挂假设", "费用率以 2025 实际为锚，逐年小幅优化；研发费用为最大单项")

    S.line("rev", "营业收入", "", "＝AI应用 + 精准营销", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_rev'],col)}+{cell(S.row['pm_rev'],col)}"
        cc = ws.cell(S.row["rev"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("cost", "营业成本", "", "＝两分部成本之和", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ai_cost'],col)}+{cell(S.row['pm_cost'],col)}"
        cc = ws.cell(S.row["cost"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("gp", "毛利", "", "", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['rev'],col)}-{cell(S.row['cost'],col)}"
        cc = ws.cell(S.row["gp"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("gm", "综合毛利率", "", "2024 53.0% → 2025 42.0%", bold=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['gp'],col)}/{cell(S.row['rev'],col)}"
        cc = ws.cell(S.row["gm"], col, fx)
        cc.font = F_BOLD
        cc.number_format = N_PCT
        cc.alignment = Alignment(horizontal="right")

    def rate_item(key, label, hist_vals, asp_vals, note="", asp_note="", sign=1):
        S.line(key, label, "%收入", note, indent=1)
        S.hist(key, hist_vals, N_PCT2)
        S.asp(key, asp_vals, N_PCT2, asp_note, label=f"{label.split(' ')[0]} · 占收入", unit="%")
        for col, src in zip(COLS_FC, COLS_ASP):
            cc = ws.cell(S.row[key], col, f"={cell(S.row[key], src)}")
            cc.font = F_BLUE
            cc.number_format = N_PCT2
            cc.alignment = Alignment(horizontal="right")
        S.line(key + "_amt", label.replace("率", ""), "", f"＝收入 × 率")
        for col in (3, 4, 5, 6, 7):
            fx = f"={cell(S.row['rev'],col)}*{cell(S.row[key],col)}*{sign}"
            cc = ws.cell(S.row[key + "_amt"], col, fx)
            cc.font = F_BLUE
            cc.number_format = N_AMT
            cc.alignment = Alignment(horizontal="right")

    rate_item("r_othinc", "其他收入及收益率", [28.379 / 1558.586, 82.411 / 2818.023],
              [0.028, 0.028, 0.028], "含政府补助、利息收入、投资收益",
              "利率下行，维持 2.8%", sign=1)
    rate_item("r_sell", "销售及分销费用率", [327.480 / 1558.586, 407.742 / 2818.023],
              [0.140, 0.135, 0.132], "2025 已从 21.0% 降至 14.5%，效率改善显著",
              "规模效应继续摊薄", sign=-1)
    rate_item("r_admin", "管理费用率", [264.747 / 1558.586, 192.678 / 2818.023],
              [0.066, 0.065, 0.065], "2025 下降主因股份支付 155.1→78.2 及上市费用消除",
              "股份支付已基本消化", sign=-1)
    rate_item("r_rd", "研发费用率", [245.449 / 1558.586, 440.886 / 2818.023],
              [0.150, 0.146, 0.142], "最大费用项，2025 占收入 15.6%（含研发薪酬 394.3）",
              "AI Agent 迭代刚性，降幅有限", sign=-1)
    rate_item("r_other", "其他费用率", [13.653 / 1558.586, 28.432 / 2818.023],
              [0.010, 0.010, 0.010], "汇兑损失等", "维持", sign=-1)
    rate_item("r_imp", "金融资产减值率", [59.672 / 1558.586, 74.520 / 2818.023],
              [0.026, 0.025, 0.025], "应收＋合同资产减值，随收入线性增长",
              "应收增长快于收入，不再下降", sign=-1)

    S.line("fin_cost", "财务费用", "", "计息借款 1,843.5，2025 实际 48.3", indent=1)
    S.hist("fin_cost", [39.302, 48.290])
    S.asp("fin_cost", [60.0, 70.0, 78.0], N_AMT, "借款规模继续上升",
          label="财务费用（绝对额）", unit="百万元")
    S.fml("fin_cost", [f"=-{cell(S.row['fin_cost'],c)}" for c in COLS_ASP])

    S.line("crps", "可转换可赎回优先股公允值变动", "",
           "上市前一次性非现金损益：2024 −780.5，2025 已为 0；这是 2024 巨亏的唯一原因", indent=1)
    S.hist("crps", [-780.539, 0.0])
    S.asp("crps", [0.0, 0.0, 0.0], N_AMT, "上市后不再发生", label="优先股公允值变动", unit="百万元")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["crps"], col, f"={cell(S.row['crps'], src)}+0")
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("pbt", "税前利润", "", "", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = (f"={cell(S.row['gp'],col)}+{cell(S.row['r_othinc_amt'],col)}"
              f"+{cell(S.row['r_sell_amt'],col)}+{cell(S.row['r_admin_amt'],col)}"
              f"+{cell(S.row['r_rd_amt'],col)}+{cell(S.row['r_other_amt'],col)}"
              f"+{cell(S.row['r_imp_amt'],col)}+{cell(S.row['fin_cost'],col)}"
              f"+{cell(S.row['crps'],col)}")
        cc = ws.cell(S.row["pbt"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("tax_rate", "实际税率", "%", "2024/2025 近零（累计亏损抵税）", indent=1)
    S.hist("tax_rate", [0.0, 0.0098], N_PCT2)
    S.asp("tax_rate", [0.10, 0.15, 0.15], N_PCT2, "亏损结转用尽后回归正常",
          label="有效税率", unit="%")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["tax_rate"], col, f"={cell(S.row['tax_rate'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_PCT2
        cc.alignment = Alignment(horizontal="right")

    S.line("tax", "所得税费用", "", "＝税前利润 × 税率")
    for col in (3, 4, 5, 6, 7):
        fx = f"=-{cell(S.row['pbt'],col)}*{cell(S.row['tax_rate'],col)}+0"
        cc = ws.cell(S.row["tax"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("ni", "净利润", "", "", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pbt'],col)}+{cell(S.row['tax'],col)}"
        cc = ws.cell(S.row["ni"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("nci", "少数股东损益", "", "2025 −15.7（新并入非全资子公司）；预测归零", indent=1)
    S.hist("nci", [0.0, -15.675])
    S.asp("nci", [0.0, 0.0, 0.0], N_AMT, "暂估为 0", label="少数股东损益", unit="百万元")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["nci"], col, f"={cell(S.row['nci'], src)}+0")
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("ni_parent", "归母净利润", "", "", total=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ni'],col)}-{cell(S.row['nci'],col)}"
        cc = ws.cell(S.row["ni_parent"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.line("npm", "归母净利率", "", "2025 仅 3.2%——这决定了估值必须用 PS 而不是 PE", bold=True)
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['ni_parent'],col)}/{cell(S.row['rev'],col)}"
        cc = ws.cell(S.row["npm"], col, fx)
        cc.font = F_BOLD
        cc.number_format = N_PCT
        cc.alignment = Alignment(horizontal="right")

    S.line("ebitda", "EBITDA", "", "＝税前利润 + 财务费用 + 折旧摊销(55.4)")
    for col in (3, 4, 5, 6, 7):
        fx = f"={cell(S.row['pbt'],col)}-{cell(S.row['fin_cost'],col)}+55.4"
        cc = ws.cell(S.row["ebitda"], col, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.skip()

    # ============================================================ 四、净现金
    S.section("四、净现金：估值的加回项", "2025 年报合并资产负债表")
    S.line("cash", "货币资金", "", "", indent=1)
    S.hist("cash", [790.916, 1244.063])
    S.line("td", "定期存款（>3 个月）", "", "", indent=1)
    S.hist("td", [183.304, 901.755])
    S.line("fvtpl", "按公允价值计量的金融资产", "", "", indent=1)
    S.hist("fvtpl", [0.0, 41.907])
    S.line("debt", "计息银行及其他借款", "", "", indent=1)
    S.hist("debt", [1022.586, 1843.486])
    S.line("lease", "租赁负债", "", "", indent=1)
    S.hist("lease", [37.991, 36.777])
    S.line("netcash", "净现金", "", "＝现金 + 定存 + 金融资产 − 借款 − 租赁负债", total=True)
    for col in (3, 4):
        fx = (f"={cell(S.row['cash'],col)}+{cell(S.row['td'],col)}+{cell(S.row['fvtpl'],col)}"
              f"-{cell(S.row['debt'],col)}-{cell(S.row['lease'],col)}")
        cc = ws.cell(S.row["netcash"], col, fx)
        cc.font = F_TOTAL
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")
    S.asp("netcash", [307.5, 307.5, 307.5], N_AMT, "假设不增资、不分红、经营现金流自平衡",
          label="净现金（估值加回）", unit="百万元")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["netcash"], col, f"={cell(S.row['netcash'], src)}+0")
        cc.font = F_BLUE
        cc.number_format = N_AMT
        cc.alignment = Alignment(horizontal="right")

    S.skip()

    # ============================================================ 五、敏感性
    S.section("五、敏感性分析：目标价 = f(2027E AI应用收入, AI应用 PS)",
              "PS 是主锚。收入端只动 AI 应用，精准营销毛利与净现金按基准值固定")

    # 估值参数（先定义，敏感性引用）
    r_shares = S.line("shares", "总股本", "万股", "已发行股本 278.44 百万股")
    cc = ws.cell(r_shares, 4, 27844.0)
    cc.font = F_BLACK
    cc.number_format = N_CNT
    cc.alignment = Alignment(horizontal="right")

    r_fx = S.line("fx", "汇率 HKD/CNY", "", "港元兑人民币")
    cc = ws.cell(r_fx, 4, 0.8566)
    cc.font = F_BLACK
    cc.number_format = '0.0000'
    cc.alignment = Alignment(horizontal="right")

    r_px = S.line("px", "当前股价", "港元", "2026-10 收盘参考")
    cc = ws.cell(r_px, 4, 47.72)
    cc.font = F_BLACK
    cc.number_format = N_PRICE
    cc.alignment = Alignment(horizontal="right")

    r_ps = S.line("ps", "AI 应用 PS 倍数", "x",
                  "同赛道港股中位 1.27x，美股 martech 中位 3.84x；迈富时 AI 应用业务按其毛利率应取上限")
    S.asp("ps", [3.5, 3.5, 3.5], N_X, "基准 3.5x：略低于美股同组中位（HK 折价）",
          label="AI 应用 PS 倍数", unit="x")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["ps"], col, f"={cell(S.row['ps'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_X
        cc.alignment = Alignment(horizontal="right")

    r_pmm = S.line("pm_mult", "精准营销 P/毛利 倍数", "x",
                   "毛利口径相当于成熟代理业务，给 6x（≈15x PE）")
    S.asp("pm_mult", [6.0, 6.0, 6.0], N_X, "代理业务按毛利估值，不给 PS",
          label="精准营销 P/毛利", unit="x")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["pm_mult"], col, f"={cell(S.row['pm_mult'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_X
        cc.alignment = Alignment(horizontal="right")

    S.skip()

    # 敏感性表：行 = 2027E AI应用收入（百万元），列 = PS
    base_ai27 = "F" + str(S.row["ai_rev"])   # 2027E AI 应用收入
    rows_ai = [2200, 2600, 3050, 3500, 3900]
    cols_ps = [2.5, 3.0, 3.5, 4.0, 4.5]

    r_hdr = S.next()
    cc = ws.cell(r_hdr, COL_LABEL, "2027E AI 应用收入 →")
    cc.font = F_HEAD
    cc.fill = FILL_HEAD
    cc.alignment = Alignment(horizontal="center")
    cc2 = ws.cell(r_hdr, COL_UNIT, "百万元")
    cc2.font = F_HEAD
    cc2.fill = FILL_HEAD
    for i, ps in enumerate(cols_ps):
        col = COL_UNIT + 1 + i
        S.col[f"ps_{i}"] = col
        c = ws.cell(r_hdr, col, ps)
        c.font = F_HEAD
        c.fill = FILL_HEAD
        c.number_format = N_X
        c.alignment = Alignment(horizontal="center")
    c = ws.cell(r_hdr, COL_UNIT + 1 + len(cols_ps), "← AI 应用 PS")
    c.font = F_HEAD
    c.fill = FILL_HEAD
    c.alignment = Alignment(horizontal="center")

    tbl_first = r_hdr + 1
    for j, ai in enumerate(rows_ai):
        r_ = S.next()
        c = ws.cell(r_, COL_LABEL, ai)
        c.font = F_BOLD
        c.fill = FILL_AXIS
        c.number_format = N_CNT
        c.alignment = Alignment(horizontal="center")
        for i, ps in enumerate(cols_ps):
            col = COL_UNIT + 1 + i
            fx = (f"=({cell(r_,COL_LABEL)}*{cell(r_hdr,S.col[f'ps_{i}'])}"
                  f"+{cell(S.row['pm_gp'],6)}*{cell(S.row['pm_mult'],6)}"
                  f"+{cell(S.row['netcash'],6)})"
                  f"/{cell(S.row['shares'],4)}*100/{cell(S.row['fx'],4)}")
            c = ws.cell(r_, col, fx)
            c.number_format = N_PRICE
            c.font = F_BLUE
            c.alignment = Alignment(horizontal="center")
            c.border = BOX
    tbl_last = r_hdr + len(rows_ai)

    r_ = S.next()
    c = ws.cell(r_, COL_LABEL, f"当前股价 {47.72} 港元对应「合理」区域：3.0–3.5x")
    c.font = F_NOTE

    S.skip()

    # PS ÷ 毛利率 敏感性（说明为什么 PS 3.5x 已经算贵）
    S.section("附：为什么 3.5x 已经不便宜——PS ÷ 毛利率 归一化",
              "过账收入把 PS 分母做大、毛利率做小；两者一除，迈富时是港股可比里最贵的")
    r_hdr2 = S.next()
    for col, txt in [(1, "公司"), (2, "代码"), (3, "PS"), (4, "毛利率"),
                     (5, "PS÷毛利率"), (6, "收入增速"), (7, "备注")]:
        c = ws.cell(r_hdr2, col, txt)
        c.font = F_HEAD
        c.fill = FILL_HEAD
        c.alignment = Alignment(horizontal="center")

    comps = [
        ("迈富时", "02556.HK", 3.03, 0.420, 1.112, "本标的"),
        ("明略科技-W", "2718.HK", 2.54, 0.513, 0.180, "同赛道，2025-11 上市，新股折价"),
        ("微盟集团", "2013.HK", 1.53, 0.704, 0.121, "同赛道"),
        ("中国有赞", "6051.HK", 0.99, 0.655, 0.078, "同赛道"),
        ("汇量科技", "1860.HK", 1.01, 0.215, 0.232, "同赛道，广告技术"),
        ("光云科技", "688365.SH", 10.76, 0.731, 0.151, "A 股同赛道，估值体系不同"),
        ("The Trade Desk", "TTD.US", 1.94, 0.739, 0.072, "美股广告科技锚"),
        ("HubSpot", "HUBS.US", 3.39, 0.829, 0.215, "美股 martech 锚"),
        ("Klaviyo", "KVYO.US", 3.59, 0.738, 0.272, "美股 martech 锚"),
        ("Braze", "BRZE.US", 4.09, 0.663, 0.281, "美股 martech 锚"),
        ("Salesforce", "CRM.US", 4.54, 0.768, 0.120, "美股 SaaS 锚"),
        ("AppLovin", "APP.US", 13.19, 0.886, 0.558, "美股 AI 广告，极端值"),
    ]
    for name, code, ps, gm, g, memo in comps:
        r_ = S.next()
        hi = name == "迈富时"
        vals = [name, code, ps, gm, None, g, memo]
        for col, v in enumerate(vals, start=1):
            if v is None:
                continue
            c = ws.cell(r_, col, v)
            c.font = F_BOLD if hi else F_BASE
            c.number_format = (N_X if col == 3 else N_PCT if col in (4, 6)
                               else "@" if col == 2 else "General")
            if col in (3, 4, 5, 6):
                c.alignment = Alignment(horizontal="right")
            if hi:
                c.fill = FILL_HI
        c = ws.cell(r_, 5, f"=C{r_}/D{r_}")
        c.font = F_BOLD if hi else F_BLUE
        c.number_format = N_X
        c.alignment = Alignment(horizontal="right")
        if hi:
            c.fill = FILL_HI

    S.skip()

    # ============================================================ 六、估值
    S.section("六、估值：分部加总（主口径 PS）", "迈富时净利率仅 3.2%，PS 是主锚，PE 只做交叉检验")

    S.line("v_ai_rev", "AI 应用收入（2027E）", "", "取本表 F 列", indent=1)
    cc = ws.cell(S.row["v_ai_rev"], 4, f"={cell(S.row['ai_rev'],6)}")
    cc.font = F_BLUE
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("v_ai_val", "AI 应用权益价值", "", "＝收入 × PS", indent=1, total=True)
    cc = ws.cell(S.row["v_ai_val"], 4,
                 f"={cell(S.row['v_ai_rev'],4)}*{cell(S.row['ps'],6)}")
    cc.font = F_TOTAL
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("v_pm_gp", "精准营销毛利（2027E）", "", "取本表 F 列", indent=1)
    cc = ws.cell(S.row["v_pm_gp"], 4, f"={cell(S.row['pm_gp'],6)}")
    cc.font = F_BLUE
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("v_pm_val", "精准营销权益价值", "", "＝毛利 × P/毛利", indent=1, total=True)
    cc = ws.cell(S.row["v_pm_val"], 4,
                 f"={cell(S.row['v_pm_gp'],4)}*{cell(S.row['pm_mult'],6)}")
    cc.font = F_TOTAL
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("v_nc", "加：净现金", "", "2025A 净现金", indent=1)
    cc = ws.cell(S.row["v_nc"], 4, f"={cell(S.row['netcash'],4)}")
    cc.font = F_BLUE
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("v_eq", "股权价值合计", "", "", total=True)
    cc = ws.cell(S.row["v_eq"], 4,
                 f"={cell(S.row['v_ai_val'],4)}+{cell(S.row['v_pm_val'],4)}+{cell(S.row['v_nc'],4)}")
    cc.font = F_TOTAL
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("v_ps_cny", "每股价值（人民币）", "元", "＝股权价值 ÷ 股本 × 100", indent=1)
    cc = ws.cell(S.row["v_ps_cny"], 4,
                 f"={cell(S.row['v_eq'],4)}/{cell(S.row['shares'],4)}*100")
    cc.font = F_BLUE
    cc.number_format = N_PRICE
    cc.alignment = Alignment(horizontal="right")

    S.line("v_tp", "目标价（港元）", "港元", "＝人民币每股 ÷ 汇率", indent=1, total=True)
    cc = ws.cell(S.row["v_tp"], 4,
                 f"={cell(S.row['v_ps_cny'],4)}/{cell(S.row['fx'],4)}")
    cc.font = F_TOTAL
    cc.number_format = N_PRICE
    cc.alignment = Alignment(horizontal="right")

    S.line("v_up", "相对当前股价", "%", "正为上行空间", indent=1, bold=True)
    cc = ws.cell(S.row["v_up"], 4,
                 f"={cell(S.row['v_tp'],4)}/{cell(S.row['px'],4)}-1")
    cc.font = F_BOLD
    cc.number_format = N_PCT
    cc.alignment = Alignment(horizontal="right")

    S.skip()

    S.line("imp_ps", "反算：当前股价隐含 AI 应用 PS", "x",
           "＝(当前市值 − 精准营销价值 − 净现金) ÷ AI应用 2027E 收入", bold=True)
    cc = ws.cell(S.row["imp_ps"], 4,
                 f"=({cell(S.row['px'],4)}*{cell(S.row['fx'],4)}*{cell(S.row['shares'],4)}/100"
                 f"-{cell(S.row['v_pm_val'],4)}-{cell(S.row['v_nc'],4)})"
                 f"/{cell(S.row['v_ai_rev'],4)}")
    cc.font = F_BOLD
    cc.number_format = N_X
    cc.alignment = Alignment(horizontal="right")

    S.skip()

    S.line("pe_mult", "PE 倍数（交叉检验）", "x", "2027E 归母利润口径", indent=1)
    S.asp("pe_mult", [25.0, 25.0, 25.0], N_X, "刚转盈、净利率仍低，给 25x 不保守",
          label="PE 倍数", unit="x")
    for col, src in zip(COLS_FC, COLS_ASP):
        cc = ws.cell(S.row["pe_mult"], col, f"={cell(S.row['pe_mult'], src)}")
        cc.font = F_BLUE
        cc.number_format = N_X
        cc.alignment = Alignment(horizontal="right")

    S.line("v_ni", "归母净利润（2027E）", "", "取本表 F 列", indent=1)
    cc = ws.cell(S.row["v_ni"], 4, f"={cell(S.row['ni_parent'],6)}")
    cc.font = F_BLUE
    cc.number_format = N_AMT
    cc.alignment = Alignment(horizontal="right")

    S.line("v_pe_tp", "PE 法目标价（港元）", "港元",
           "＝归母 × PE ÷ 股本 × 100 ÷ 汇率", indent=1, total=True)
    cc = ws.cell(S.row["v_pe_tp"], 4,
                 f"={cell(S.row['v_ni'],4)}*{cell(S.row['pe_mult'],6)}"
                 f"/{cell(S.row['shares'],4)}*100/{cell(S.row['fx'],4)}")
    cc.font = F_TOTAL
    cc.number_format = N_PRICE
    cc.alignment = Alignment(horizontal="right")

    S.line("imp_pe", "反算：当前股价隐含 2027E PE", "x",
           "＝当前市值 ÷ 2027E 归母。这才是市场真正在付的价钱", bold=True)
    cc = ws.cell(S.row["imp_pe"], 4,
                 f"={cell(S.row['px'],4)}*{cell(S.row['fx'],4)}*{cell(S.row['shares'],4)}/100"
                 f"/{cell(S.row['v_ni'],4)}")
    cc.font = F_BOLD
    cc.number_format = N_X
    cc.alignment = Alignment(horizontal="right")

    S.line("v_gap", "PE 法 − SOTP 法", "%", "差异大说明利润尚未 normalize，PS 更可信",
           indent=1, bold=True)
    cc = ws.cell(S.row["v_gap"], 4,
                 f"={cell(S.row['v_pe_tp'],4)}/{cell(S.row['v_tp'],4)}-1")
    cc.font = F_BOLD
    cc.number_format = N_PCT
    cc.alignment = Alignment(horizontal="right")

    S.skip()

    # ============================================================ 七、校验
    S.section("七、勾稽校验", "任何一条不为 0 / 不为空，说明模型内部对不上")
    checks = [
        ("chk_rev", "AI应用收入还原误差（2025A）", f"={cell(S.row['ai_err'],4)}"),
        ("chk_pm", "精准营销收入 − 年报（2025A）",
         f"={cell(S.row['pm_rev'],4)}-{cell(S.row['pm_rev_rep'],4)}"),
        ("chk_gm", "综合毛利 − 收入 + 成本（2025A）",
         f"={cell(S.row['gp'],4)}-{cell(S.row['rev'],4)}+{cell(S.row['cost'],4)}"),
        ("chk_ni", "归母 + 少数 − 净利（2025A）",
         f"={cell(S.row['ni_parent'],4)}+{cell(S.row['nci'],4)}-{cell(S.row['ni'],4)}"),
        ("chk_ai_gm", "AI应用毛利率 − 年报 75.2%",
         f"={cell(S.row['ai_gm'],4)}-0.752"),
        ("chk_pm_gm", "精准营销毛利率 − 年报 5.0%",
         f"={cell(S.row['pm_gm'],4)}-0.050"),
    ]
    for key, label, fx in checks:
        S.line(key, label, "", "", indent=1)
        cc = ws.cell(S.row[key], 4, fx)
        cc.font = F_BLUE
        cc.number_format = N_AMT2
        cc.alignment = Alignment(horizontal="right")

    # ---------------------------------------------------------- 列宽
    widths = {1: 40, 2: 14, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 52,
              9: 2, 10: 26, 11: 12, 12: 11, 13: 11, 14: 11, 15: 42, 16: 10}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.freeze_panes = "C5"
    ws.sheet_view.showGridLines = False
    wb.calculation.fullCalcOnLoad = True

    # ============================================================ 数据底稿
    add_source_sheet(wb, evidence_path)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    ap.add_argument("--evidence", default=None,
                    help="evidence.md 路径；给了就把证据表搬进「数据底稿」sheet")
    args = ap.parse_args()
    p = build(Path(args.out), Path(args.evidence) if args.evidence else None)
    print(f"saved: {p}")


if __name__ == "__main__":
    main()
