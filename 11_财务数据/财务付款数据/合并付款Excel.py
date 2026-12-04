#!/usr.bin/env python3
# -*- coding: utf-8 -*-
"""合并财务付款 Excel，并按 C 列拆分。版式使用 common.excel。"""
from __future__ import annotations

import re
import sys
import time
from pathlib import Path

from openpyxl import Workbook, load_workbook

CODE_ROOT = Path(__file__).resolve().parents[2]
if str(CODE_ROOT) not in sys.path:
    sys.path.insert(0, str(CODE_ROOT))

from common.excel import apply_common_excel_layout, set_columns_number_format

INPUT_DIR = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/01_Raw/12_财务付款/0-汇总"
)
OUTPUT_FILE = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/"
    "01_Raw/12_财务付款/0-1 汇总/财务付款合并.xlsx"
)
PAYMENT_ROOT = OUTPUT_FILE.parent.parent
LEGACY_SPLIT_DIR = OUTPUT_FILE.parent / "按C列拆分"
SPLIT_COLUMN = 3  # C 列

AMOUNT_HEADERS = (
    "应付金额",
    "预扣税额",
    "实付金额",
    "增值税额",
    "不含税额",
    "付款金额",
    "汇率",
    "汇率缺失",
)
PERCENT_HEADERS = ("税率",)

_INVALID_FILENAME = re.compile(r'[\\/:*?"<>|\n\r\t]')


def list_inputs() -> list[Path]:
    return sorted(
        (
            path
            for path in INPUT_DIR.glob("*.xlsx")
            if path.is_file() and not path.name.startswith("~$")
        ),
        key=lambda path: path.name.casefold(),
    )


def read_workbook(path: Path) -> list[tuple[str, tuple, list[tuple]]]:
    """只读单元格的值。返回 (表名, 表头, 数据行)。"""
    workbook = load_workbook(path, read_only=True, data_only=False)
    sheets: list[tuple[str, tuple, list[tuple]]] = []
    try:
        for worksheet in workbook.worksheets:
            rows = worksheet.iter_rows(values_only=True)
            header_row = next(rows, None)
            if header_row is None:
                sheets.append((worksheet.title, (), []))
                continue
            header = list(header_row)
            while header and header[-1] is None:
                header.pop()
            width = len(header)
            data: list[tuple] = []
            for raw in rows:
                values = list(raw[:width])
                if len(values) < width:
                    values.extend([None] * (width - len(values)))
                if all(value is None for value in values):
                    continue
                data.append(tuple(values))
            sheets.append((worksheet.title, tuple(header), data))
    finally:
        workbook.close()
    return sheets


def apply_layout(worksheet) -> None:
    header = [cell.value for cell in worksheet[1]]
    present = set(header)
    apply_common_excel_layout(
        worksheet,
        numeric_start_col=worksheet.max_column + 1,
        amount_headers=[name for name in AMOUNT_HEADERS if name in present],
        percent_headers=[name for name in PERCENT_HEADERS if name in present],
    )
    date_columns = [index for index, name in enumerate(header, start=1) if name == "日期"]
    if date_columns:
        set_columns_number_format(worksheet, col_indices=date_columns, number_format="yyyy-mm-dd")


def write_workbook(sheets: list[tuple[str, tuple, list[tuple]]], path: Path) -> None:
    workbook = Workbook()
    try:
        for index, (title, header, rows) in enumerate(sheets):
            worksheet = workbook.active if index == 0 else workbook.create_sheet()
            worksheet.title = title[:31]
            if header:
                worksheet.append(list(header))
            for row in rows:
                worksheet.append(list(row))
            if header:
                apply_layout(worksheet)
        path.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(path)
    finally:
        workbook.close()


def split_label(value: object) -> str:
    if value is None:
        return "未填写"
    text = str(value).strip()
    if not text:
        return "未填写"
    text = _INVALID_FILENAME.sub("_", text).rstrip(". ")
    return text[:80] or "未填写"


def split_workbook_path(label: str) -> Path:
    """0-1 汇总（C列内容）/C列内容.xlsx。"""
    return PAYMENT_ROOT / f"0-1 汇总（{label}）" / f"{label}.xlsx"


def _remove_legacy_split_dir() -> None:
    if not LEGACY_SPLIT_DIR.is_dir():
        return
    for old in LEGACY_SPLIT_DIR.glob("*.xlsx"):
        if not old.name.startswith("~$"):
            old.unlink()
    try:
        LEGACY_SPLIT_DIR.rmdir()
    except OSError:
        pass


def split_by_column(
    sheets: list[tuple[str, tuple, list[tuple]]],
) -> list[tuple[str, int, Path]]:
    """按 C 列的值各写一个工作簿，放到对应的「0-1 汇总（类别）」文件夹。"""
    _remove_legacy_split_dir()

    grouped: dict[str, list[list[tuple]]] = {}
    order: list[str] = []
    for sheet_index, (title, header, rows) in enumerate(sheets):
        if len(header) < SPLIT_COLUMN:
            raise ValueError(f"「{title}」没有 C 列，无法拆分。")
        column_index = SPLIT_COLUMN - 1
        for row in rows:
            label = split_label(row[column_index] if column_index < len(row) else None)
            if label not in grouped:
                grouped[label] = [[] for _ in sheets]
                order.append(label)
            grouped[label][sheet_index].append(row)

    written: list[tuple[str, int, Path]] = []
    for label in order:
        parts = grouped[label]
        payload = [
            (title, header, parts[index])
            for index, (title, header, _) in enumerate(sheets)
        ]
        path = split_workbook_path(label)
        write_workbook(payload, path)
        written.append((label, sum(len(rows) for rows in parts), path))
    return written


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
