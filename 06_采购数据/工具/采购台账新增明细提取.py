#!/usr/bin//nv/py,hon3.,.
"""Extract detail rows present in std_sum but absent from the frozen ledger."""
from __future__ import annotations

import argparse
import re
from collections import Counter
from copy import copy
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.worksheet import Worksheet


DEFAULT_BASELINE = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/03_Sum/09_采购台账/采购部采购台账_固化汇总.xlsx"
)
DEFAULT_STD_SUM = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/03_Sum/09_采购台账/采购部采购台账_std_sum.xlsx"
)
DEFAULT_OUTPUT = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/03_Sum/09_采购台账/采购部采购台账_std_sum_新增.xlsx"
)
DETAIL_SHEET = "合并数据"
IGNORED_COMPARE_COLUMNS = {"序号", "材料归类"}
_MONTH_RE = re.compile(
    r"(?<!\d)((?:19|20)\d{2})\s*(?:年|[-/.])\s*(0?[1-9]|1[0-2])(?:\s*月)?"
)


def _normalize(value: object) -> object:
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        return value or None
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return value


def _project_key(row: tuple[object, ...], indexes: dict[str, int]) -> tuple[str, str] | None:
    code = _normalize(row[indexes["项目编码"]])
    if code is not None:
        return "code", str(code).upper()
    name = _normalize(row[indexes["项目名称"]])
    if name is None:
        return None
    normalized_name = re.sub(r"\s+", "", str(name)).casefold()
    return ("name", normalized_name) if normalized_name else None


def _month_key(row: tuple[object, ...], indexes: dict[str, int]) -> str | None:
    for column in ("年月", "标准日期", "签订日期"):
        if column not in indexes:
            continue
        value = row[indexes[column]]
        if isinstance(value, (datetime, date)):
            return f"{value.year:04d}-{value.month:02d}"
        if value is None:
            continue
        match = _MONTH_RE.search(str(value).strip())
        if match:
            return f"{int(match.group(1)):04d}-{int(match.group(2)):02d}"
    return None


def _amount_key(row: tuple[object, ...], indexes: dict[str, int]) -> Decimal | None:
    value = _normalize(row[indexes["含税金额"]])
    if value is None:
        return None
    try:
        amount = Decimal(str(value).replace(",", "").replace("，", ""))
    except InvalidOperation:
        return None
    if not amount.is_finite():
        return None
    return amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _row_key(
    row: tuple[object, ...],
    headers: tuple[str, ...],
    indexes: dict[str, int],
) -> tuple[object, ...] | None:
    project = _project_key(row, indexes)
    month = _month_key(row, indexes)
    amount = _amount_key(row, indexes)
    if project is not None and month is not None and amount is not None:
        return ("project_month_amount", *project, month, amount)

    detail_key = tuple(
        _normalize(row[index])
        for index, name in enumerate(headers)
        if name not in IGNORED_COMPARE_COLUMNS
    )
    if not any(value is not None for value in detail_key):
        return None
    return ("full_detail_fallback", *detail_key)


def _read_detail_keys(
    path: Path,
) -> tuple[tuple[str, ...], Counter[tuple[object, ...]], int]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if DETAIL_SHEET not in workbook.sheetnames:
            raise ValueError(f"{path} 缺少工作表「{DETAIL_SHEET}」")
        worksheet = workbook[DETAIL_SHEET]
        rows = worksheet.iter_rows(values_only=True)
        raw_headers = next(rows, None)
        if raw_headers is None:
            raise ValueError(f"{path}「{DETAIL_SHEET}」为空")
        headers = tuple(
            str(value).strip() if value is not None else "" for value in raw_headers
        )
        if len(set(headers)) != len(headers):
            raise ValueError(f"{path}「{DETAIL_SHEET}」存在重复列名")
        required = {"项目编码", "项目名称", "年月", "含税金额"}
        missing = required.difference(headers)
        if missing:
            raise ValueError(
                f"{path}「{DETAIL_SHEET}」缺少列: {', '.join(sorted(missing))}"
            )
        indexes = {name: index for index, name in enumerate(headers)}
        counts: Counter[tuple[object, ...]] = Counter()
        row_count = 0
        for row in rows:
            key = _row_key(row, headers, indexes)
            if key is None:
                continue
            counts[key] += 1
            row_count += 1
        return headers, counts, row_count
    finally:
        workbook.close()


def find_added_rows(
    baseline_path: Path, std_sum_path: Path
) -> tuple[list[int], int, int, int]:
    baseline_headers, remaining, baseline_count = _read_detail_keys(baseline_path)
    std_headers, _, std_count = _read_detail_keys(std_sum_path)
    if baseline_headers != std_headers:
        raise ValueError(
            f"两个文件「{DETAIL_SHEET}」列名或顺序不同，无法安全对比"
        )

    worksheet_book = load_workbook(std_sum_path, read_only=True, data_only=True)
    try:
        worksheet = worksheet_book[DETAIL_SHEET]
        indexes = {name: index for index, name in enumerate(std_headers)}
        added_rows: list[int] = []
        for row_number, row in enumerate(
            worksheet.iter_rows(min_row=2, values_only=True), start=2
        ):
            key = _row_key(row, std_headers, indexes)
            if key is None:
                continue
            if remaining[key] > 0:
                remaining[key] -= 1
            else:
                added_rows.append(row_number)
        baseline_only_count = sum(remaining.values())
        return added_rows, baseline_count, std_count, baseline_only_count
    finally:
        worksheet_book.close()


def _copy_row(
    source: Worksheet, destination: Worksheet, source_row: int, destination_row: int
) -> None:
    for column in range(1, source.max_column + 1):
        source_cell = source.cell(source_row, column)
        destination_cell = destination.cell(destination_row, column)
        if isinstance(destination_cell, MergedCell):
            continue
        destination_cell.value = source_cell.value
        destination_cell._style = copy(source_cell._style)
        destination_cell._hyperlink = (
            copy(source_cell.hyperlink) if source_cell.hyperlink else None
        )
        destination_cell.comment = copy(source_cell.comment) if source_cell.comment else None

    source_dimension = source.row_dimensions.get(source_row)
    if source_dimension is not None:
        destination_dimension = destination.row_dimensions[destination_row]
        for attribute in (
            "height",
            "hidden",
            "outlineLevel",
            "collapsed",
            "thickTop",
            "thickBot",
        ):
            setattr(
                destination_dimension,
                attribute,
                getattr(source_dimension, attribute),
            )
        destination_dimension._style = copy(source_dimension._style)


def write_added_rows(std_sum_path: Path, output_path: Path, added_rows: list[int]) -> None:
    workbook = load_workbook(std_sum_path)
    try:
        source = workbook[DETAIL_SHEET]
        output = workbook.copy_worksheet(source)
        output.title = "新增明细"

        # Keep the header and compact the selected source rows while preserving their styles.
        for source_row, destination_row in zip(added_rows, range(2, len(added_rows) + 2)):
            _copy_row(source, output, source_row, destination_row)

        final_row = len(added_rows) + 1
        if output.max_row > final_row:
            output.delete_rows(final_row + 1, output.max_row - final_row)

        for sheet in list(workbook.worksheets):
            if sheet is not output:
                workbook.remove(sheet)
        output.title = DETAIL_SHEET
        workbook.active = 0
        output.freeze_panes = source.freeze_panes
        output.sheet_view.showGridLines = source.sheet_view.showGridLines
        output.sheet_view.zoomScale = source.sheet_view.zoomScale
        output.auto_filter.ref = (
            f"A1:{get_column_letter(output.max_column)}{max(final_row, 1)}"
        )

        output_path.parent.mkdir(parents=True, exist_ok=True)
        temporary = output_path.with_suffix(output_path.suffix + ".tmp")
        workbook.save(temporary)
        temporary.replace(output_path)
    finally:
        workbook.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="按项目、年月和含税金额提取 std_sum 中新增的「合并数据」明细。"
    )
    parser.add_argument("--baseline", type=Path, default=DEFAULT_BASELINE, help="固化汇总文件")
    parser.add_argument("--std-sum", type=Path, default=DEFAULT_STD_SUM, help="std_sum 文件")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="新增明细输出文件")
    args = parser.parse_args(argv)

    baseline_path = args.baseline.expanduser().resolve()
    std_sum_path = args.std_sum.expanduser().resolve()
    output_path = args.output.expanduser().resolve()
    if not baseline_path.is_file():
        raise FileNotFoundError(f"固化汇总文件不存在: {baseline_path}")
    if not std_sum_path.is_file():
        raise FileNotFoundError(f"std_sum 文件不存在: {std_sum_path}")
    if output_path in {baseline_path, std_sum_path}:
        raise ValueError("输出路径不能覆盖输入文件")

    added_rows, baseline_count, std_count, baseline_only_count = find_added_rows(
        baseline_path, std_sum_path
    )
    write_added_rows(std_sum_path, output_path, added_rows)

    print(f"固化汇总明细: {baseline_count} 行")
    print(f"std_sum 明细: {std_count} 行")
    print(f"提取新增明细: {len(added_rows)} 行")
    print(f"固化汇总中未出现在 std_sum 的明细: {baseline_only_count} 行")
    print(f"输出文件: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
