#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立按 C 列拆分财务付款 Excel。"""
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
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/"
    "01_Raw/12_财务付款/0-1 汇总"
)
PAYMENT_ROOT = INPUT_DIR.parent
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
    date_columns = [
        index for index, name in enumerate(header, start=1) if name == "日期"
    ]
    if date_columns:
        set_columns_number_format(
            worksheet, col_indices=date_columns, number_format="yyyy-mm-dd"
        )


def write_workbook(
    sheets: list[tuple[str, tuple, list[tuple]]], path: Path
) -> None:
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


def split_by_column(
    sheets: list[tuple[str, tuple, list[tuple]]],
    output_root: Path = PAYMENT_ROOT,
    filename_prefix: str | None = None,
) -> list[tuple[str, int, Path]]:
    """按 C 列值分别写入工作簿；多个来源可用前缀避免文件名冲突。"""
    grouped: dict[str, list[list[tuple]]] = {}
    order: list[str] = []
    column_index = SPLIT_COLUMN - 1
    for sheet_index, (title, header, rows) in enumerate(sheets):
        if len(header) < SPLIT_COLUMN:
            raise ValueError(f"「{title}」没有 C 列，无法拆分。")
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
        filename = (
            f"{filename_prefix} - {label}.xlsx"
            if filename_prefix
            else f"{label}.xlsx"
        )
        path = output_root / f"0-1 汇总（{label}）" / filename
        write_workbook(payload, path)
        written.append((label, sum(len(rows) for rows in parts), path))
    return written


def remove_legacy_split_dir() -> None:
    legacy_dir = INPUT_DIR / "按C列拆分"
    if not legacy_dir.is_dir():
        return
    for old in legacy_dir.glob("*.xlsx"):
        if not old.name.startswith("~$"):
            old.unlink()
    try:
        legacy_dir.rmdir()
    except OSError:
        pass


def main() -> None:
    started = time.perf_counter()
    files = list_inputs()
    if not files:
        raise SystemExit(f"没有找到 .xlsx 文件：{INPUT_DIR}")

    multiple_files = len(files) > 1
    header_name = "C"
    for index, path in enumerate(files):
        sheets = read_workbook(path)
        if index == 0 and sheets and len(sheets[0][1]) >= SPLIT_COLUMN:
            header_name = sheets[0][1][SPLIT_COLUMN - 1]
        prefix = split_label(path.stem) if multiple_files else None
        pieces = split_by_column(sheets, filename_prefix=prefix)
        row_count = sum(len(rows) for _, _, rows in sheets)
        print(f"{path.name}：{row_count:,} 行")
        for label, count, output_path in sorted(
            pieces, key=lambda item: (-item[1], item[0])
        ):
            print(f"  {label}：{count:,} 行 → {output_path}")

    print(
        f"按 C 列「{header_name}」拆分完成，用时："
        f"{time.perf_counter() - started:.1f} 秒"
    )


if __name__ == "__main__":
    main()
