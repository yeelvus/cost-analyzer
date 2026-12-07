#!/usr.bin/en, python3.
# -*- coding: utf-8 -*-
"""合并财务付款 Excel，并按 C 列拆分。版式使用 common.excel。"""
from __future__ import annotations

import time
from pathlib import Path

from 拆分付款Excel import (
    SPLIT_COLUMN,
    read_workbook,
    remove_legacy_split_dir,
    split_by_column,
    write_workbook,
)

INPUT_DIR = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/01_Raw/12_财务付款/0-汇总"
)
OUTPUT_FILE = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/"
    "01_Raw/12_财务付款/0-1 汇总/财务付款合并.xlsx"
)


def list_inputs() -> list[Path]:
    return sorted(
        (
            path
            for path in INPUT_DIR.glob("*.xlsx")
            if path.is_file() and not path.name.startswith("~$")
        ),
        key=lambda path: path.name.casefold(),
    )


def _payment_total(sheets: list[tuple[str, tuple, list[tuple]]]) -> float | None:
    total = 0.0
    found = False
    for _, header, rows in sheets:
        if "付款金额" not in header:
            continue
        index = header.index("付款金额")
        found = True
        for row in rows:
            value = row[index] if index < len(row) else None
            if isinstance(value, (int, float)):
                total += value
    return total if found else None


def main() -> None:
    started = time.perf_counter()
    files = list_inputs()
    if len(files) < 2:
        raise SystemExit(f"输入文件夹至少需要两个 .xlsx 文件：{INPUT_DIR}")

    loaded = [read_workbook(path) for path in files]
    base = loaded[0]
    base_names = [sheet[0] for sheet in base]
    for path, sheets in zip(files[1:], loaded[1:]):
        if [sheet[0] for sheet in sheets] != base_names:
            raise SystemExit(f"工作表不一致：{path.name}")
        for (title, header, _), (_, other_header, _) in zip(base, sheets):
            if header != other_header:
                raise SystemExit(f"表头不一致：{path.name} - {title}")

    merged: list[tuple[str, tuple, list[tuple]]] = []
    for index, (title, header, rows) in enumerate(base):
        combined = list(rows)
        for sheets in loaded[1:]:
            combined.extend(sheets[index][2])
        merged.append((title, header, combined))

    write_workbook(merged, OUTPUT_FILE)
    remove_legacy_split_dir()
    pieces = split_by_column(merged)
    elapsed = time.perf_counter() - started

    print(f"合并完成：{OUTPUT_FILE}")
    for path, sheets in zip(files, loaded):
        count = sum(len(sheet[2]) for sheet in sheets)
        print(f"  {path.name}：{count:,} 行")
    merged_count = sum(len(sheet[2]) for sheet in merged)
    print(f"合并数据行：{merged_count:,}")
    payment_total = _payment_total(merged)
    if payment_total is not None:
        print(f"付款金额合计：{payment_total:,.2f}")
    header_name = merged[0][1][SPLIT_COLUMN - 1] if merged and len(merged[0][1]) >= SPLIT_COLUMN else "C"
    print(f"按 C 列「{header_name}」拆分：")
    for label, count, path in sorted(pieces, key=lambda item: (-item[1], item[0])):
        print(f"  {path.parent.name}/{path.name}：{count:,} 行")
    print(f"用时：{elapsed:.1f} 秒")


if __name__ == "__main__":
    main()
