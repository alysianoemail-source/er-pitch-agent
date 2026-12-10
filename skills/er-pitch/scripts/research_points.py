#!/usr/bin/env python3
"""Read-only, progressive access to the research library; standard library only.

用法：
  python research_points.py list
  python research_points.py search 竞争
  python research_points.py search --dimension 行业竞争 --scenario 通用
  python research_points.py get RP004 RP012
  python research_points.py RP004 RP012        # 兼容旧写法
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


ALIASES = {
    "id": ("id", "ID", "编号"),
    "dimension": ("dimension", "研究维度", "维度"),
    "point": ("point", "研究点"),
    "question": ("question", "判断问题", "研究问题", "问题"),
    "research_chain": ("research_chain", "研究链条", "研究链"),
    "evidence_needed": ("evidence_needed", "需查资料", "所需证据"),
    "suggested_sources": ("suggested_sources", "建议来源"),
    "applicable_to": ("applicable_to", "适用场景", "适用范围"),
    "impact": ("impact", "影响判断", "影响"),
    "review_status": ("review_status", "审核状态"),
}


def read_records(path: Path) -> list[dict]:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if isinstance(data, dict):
        lists = [data[k] for k in ("records", "research_points", "points", "items", "data")
                 if isinstance(data.get(k), list)]
        if not lists:
            lists = [v for v in data.values() if isinstance(v, list)]
        if len(lists) != 1:
            raise ValueError("无法唯一识别记录列表；请使用数组或单一记录列表容器")
        data = lists[0]
    if not isinstance(data, list) or not all(isinstance(row, dict) for row in data):
        raise ValueError("研究库应包含对象记录数组")
    records = []
    seen = set()
    for row in data:
        record = {}
        for field, aliases in ALIASES.items():
            for alias in aliases:
                if alias in row:
                    record[field] = row[alias]
                    break
        identifier = str(record.get("id", "")).strip().upper()
        if not identifier or identifier in seen:
            raise ValueError("研究库存在空编号或重复编号")
        record["id"] = identifier
        seen.add(identifier)
        records.append(record)
    return records


def cell(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, list):
        return "、".join(cell(item) for item in value)
    return " ".join(str(value).split()).replace("|", "／")


def print_index(rows: list[dict], with_question: bool = False) -> None:
    if with_question:
        print("ID | 维度 | 研究点 | 判断问题 | 适用场景")
        keys = ("id", "dimension", "point", "question", "applicable_to")
    else:
        print("ID | 维度 | 研究点 | 适用场景")
        keys = ("id", "dimension", "point", "applicable_to")
    for row in rows:
        print(" | ".join(cell(row.get(key, "")) for key in keys))


def main() -> int:
    parser = argparse.ArgumentParser(description="研究链条短索引 / 搜索 / 按ID读取；不修改母库")
    parser.add_argument("command", nargs="?", help="list | search | get；也可直接给 RP 编号")
    parser.add_argument("rest", nargs="*", help="search 的关键词，或 get 的编号")
    parser.add_argument("--search", "-s", help="按关键词搜索")
    parser.add_argument("--dimension", help="按研究维度筛选")
    parser.add_argument("--scenario", help="按适用场景筛选")
    parser.add_argument("--library", type=Path,
                        default=Path(__file__).resolve().parents[1] / "references" / "research-points.json")
    args = parser.parse_args()

    try:
        records = read_records(args.library)
        command = (args.command or "").lower()

        if command == "list" or (not command and not args.rest):
            print_index(records)
            return 0

        if command == "search" or args.search or args.dimension or args.scenario:
            keyword = (args.search or " ".join(args.rest)).strip().lower()

            def match(row: dict) -> bool:
                if args.dimension and args.dimension not in cell(row.get("dimension", "")):
                    return False
                if args.scenario and args.scenario not in cell(row.get("applicable_to", "")):
                    return False
                if not keyword:
                    return True
                haystack = " ".join(cell(row.get(k, "")) for k in
                                    ("id", "dimension", "point", "question", "research_chain",
                                     "evidence_needed", "suggested_sources", "applicable_to")).lower()
                return keyword in haystack

            hits = [row for row in records if match(row)]
            print(f"匹配 {len(hits)} 条")
            print_index(hits, with_question=True)
            return 0

        raw_ids = args.rest if command == "get" else ([args.command] if args.command else []) + args.rest
        ids = [part.strip().upper() for arg in raw_ids
               for part in arg.replace("，", ",").split(",") if part.strip()]
        ids = list(dict.fromkeys(ids))
        by_id = {row["id"]: row for row in records}
        missing = [identifier for identifier in ids if identifier not in by_id]
        if missing:
            raise ValueError("未找到研究点：" + ", ".join(missing))
        print(json.dumps([by_id[identifier] for identifier in ids], ensure_ascii=False, indent=2))
        return 0
    except (OSError, ValueError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
