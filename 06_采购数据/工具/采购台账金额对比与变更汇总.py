#!/usr/bin/env python3,,..
"""Compare project totals and collect the latest processed ledgers that changed."""
from __future__ import annotations

import argparse
import math
import re
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

_PKG_ROOT = Path(__file__).resolve().parents[1]
_CODE_ROOT = Path(__file__).resolve().parents[2]
for _root in (str(_PKG_ROOT), str(_CODE_ROOT)):
    if _root not in sys.path:
        sys.path.insert(0, _root)

from _采购路径 import RAW_SUM_DIR, RAW_SUM_FILE_NAME


DEFAULT_RAW_SUM = RAW_SUM_DIR / RAW_SUM_FILE_NAME
DEFAULT_STD_DIR = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/26年11月份各项目采购台账_std"
)
RAW_SUM_SHEET = "项目金额汇总"
DETAIL_SHEET = "合并数据"
REPORT_NAME = "采购台账金额差异分析.xlsx"
CENT = Decimal("0.01")
TOTAL_RE = re.compile(r"合计|总计|小计|grand\s*total", re.IGNORECASE)
MONTH_RE = re.compile(r"(?<!\d)((?:19|20)\d{2})\s*(?:年|[-/.])\s*(0?[1-9]|1[0-2])(?:\s*月)?(?!\d)")
DATE_RE = re.compile(
    r"(?<!\d)((?:19|20)\d{2})\s*(?:年|[-/.])\s*(0?[1-9]|1[0-2])"
    r"(?:\s*(?:月|[-/.])\s*(0?[1-9]|[12]\d|3[01])日?)?(?!\d)"
)
DetailMatchKey = tuple[str, Decimal, str]


@dataclass(frozen=True)
class RawProject:
    identity: tuple[str, str]
    code: str
    name: str
    amount: Decimal


@dataclass(frozen=True)
class RawDetailRecord:
    match_key: DetailMatchKey | None
    amount: Decimal
    data: dict[str, object]


@dataclass
class ProcessedFile:
    path: Path
    relative_name: str
    project_key: tuple[str, str] | None
    code: str
    name: str
    amount: Decimal
    frame: pd.DataFrame
    issue: str = ""
    repaired_amount_rows: int = 0


@dataclass
class ProjectGroup:
    code: str
    name: str
    amount: Decimal = Decimal("0")
    files: list[ProcessedFile] = field(default_factory=list)
    raw_project: RawProject | None = None
    match_method: str = ""


def _text(value: object) -> str:
    if _is_missing(value):
        return ""
    return str(value).strip()


def _is_missing(value: object) -> bool:
    if value is None or value is pd.NA or value is pd.NaT:
        return True
    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        return math.isnan(float(value))
    return False


def _code_key(value: object) -> str:
    return _text(value).upper()


def _name_key(value: object) -> str:
    return re.sub(r"\s+", "", _text(value)).casefold()


def _amount(value: object, *, context: str, allow_blank: bool = True) -> Decimal:
    if _is_missing(value) or (isinstance(value, str) and not value.strip()):
        if allow_blank:
            return Decimal("0")
        raise ValueError(f"{context}: 金额为空")
    if isinstance(value, bool):
        raise ValueError(f"{context}: 金额不是有效数字: {value!r}")

    text = str(value).replace(",", "").replace("，", "").strip()
    try:
        amount = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"{context}: 金额不是有效数字: {value!r}") from exc
    if not amount.is_finite():
        raise ValueError(f"{context}: 金额不是有限数值: {value!r}")
    return amount


def _rounded(value: Decimal) -> Decimal:
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def _month_key(value: object) -> str:
    if _is_missing(value):
        return ""
    if isinstance(value, (date, datetime)):
        return f"{value.year:04d}-{value.month:02d}"
    match = MONTH_RE.search(_text(value))
    if not match:
        return ""
    return f"{int(match.group(1)):04d}-{int(match.group(2)):02d}"


def _date_key(value: object) -> str:
    if _is_missing(value):
        return ""
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m-%d")
    match = DATE_RE.search(_text(value))
    if not match:
        return ""
    year, month, day = match.groups()
    if day:
        return f"{int(year):04d}-{int(month):02d}-{int(day):02d}"
    return f"{int(year):04d}-{int(month):02d}"


def _row_date(row: dict[str, object]) -> str:
    for column in ("标准日期", "签订日期", "年月"):
        key = _date_key(row.get(column))
        if key:
            return key
    return ""


def _detail_match_key(
    row: dict[str, object], *, context: str
) -> DetailMatchKey | None:
    item_name = _name_key(row.get("物品名称")) or _name_key(row.get("规格"))
    date_key = _row_date(row)
    amount_value = row.get("含税金额")
    if (
        not item_name
        or not date_key
        or _is_missing(amount_value)
        or (isinstance(amount_value, str) and not amount_value.strip())
    ):
        return None
    amount = _rounded(
        _amount(amount_value, context=f"{context}「含税金额」", allow_blank=False)
    )
    return date_key, amount, item_name


def _latest_month_total(files: list[ProcessedFile]) -> tuple[str, Decimal | None]:
    totals: dict[str, Decimal] = defaultdict(Decimal)
    for item in files:
        if "年月" not in item.frame.columns:
            continue
        for row_number, (_, row) in enumerate(item.frame.iterrows(), start=2):
            month = _month_key(row["年月"])
            if not month:
                continue
            totals[month] += _amount(
                row["含税金额"],
                context=f"{item.relative_name} 第{row_number}行「含税金额」",
            )
    if not totals:
        return "", None
    latest = max(totals)
    return latest, totals[latest]


def load_raw_projects(path: Path) -> tuple[dict[str, RawProject], dict[str, list[RawProject]]]:
    if not path.is_file():
        raise FileNotFoundError(f"原始汇总文件不存在: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if RAW_SUM_SHEET not in workbook.sheetnames:
            raise ValueError(f"{path} 缺少工作表「{RAW_SUM_SHEET}」")
        sheet = workbook[RAW_SUM_SHEET]
        rows = sheet.iter_rows(values_only=True)
        headers = [_text(value) for value in next(rows, ())]
        required = ("项目编码", "项目名称", "总采购金额")
        missing = [column for column in required if column not in headers]
        if missing:
            raise ValueError(f"{path}「{RAW_SUM_SHEET}」缺少列: {', '.join(missing)}")
        indexes = {column: headers.index(column) for column in required}
        collected: dict[tuple[str, str], tuple[str, str, Decimal]] = {}

        for row_number, row in enumerate(rows, start=2):
            code = _text(row[indexes["项目编码"]]) if indexes["项目编码"] < len(row) else ""
            name = _text(row[indexes["项目名称"]]) if indexes["项目名称"] < len(row) else ""
            if not code and not name:
                continue
            if TOTAL_RE.search(name):
                continue
            amount_value = (
                row[indexes["总采购金额"]]
                if indexes["总采购金额"] < len(row)
                else None
            )
            amount = _amount(
                amount_value,
                context=f"{path.name} 第{row_number}行「总采购金额」",
                allow_blank=False,
            )
            identity = ("code", _code_key(code)) if code else ("name", _name_key(name))
            if identity not in collected:
                collected[identity] = (code, name, amount)
            else:
                prior_code, prior_name, prior_amount = collected[identity]
                collected[identity] = (
                    prior_code or code,
                    prior_name or name,
                    prior_amount + amount,
                )
    finally:
        workbook.close()

    projects = {
        identity: RawProject(identity, values[0], values[1], values[2])
        for identity, values in collected.items()
    }
    by_code = {
        project.identity[1]: project
        for project in projects.values()
        if project.identity[0] == "code"
    }
    by_name: dict[str, list[RawProject]] = defaultdict(list)
    for project in projects.values():
        key = _name_key(project.name)
        if key:
            by_name[key].append(project)
    return by_code, by_name


def load_raw_detail_records(path: Path) -> dict[tuple[str, str], list[RawDetailRecord]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if DETAIL_SHEET not in workbook.sheetnames:
            raise ValueError(f"{path} 缺少工作表「{DETAIL_SHEET}」")
        sheet = workbook[DETAIL_SHEET]
        rows = sheet.iter_rows(values_only=True)
        headers = [_text(value) for value in next(rows, ())]
        required = ("项目编码", "项目名称", "物品名称", "含税金额")
        missing = [column for column in required if column not in headers]
        if missing:
            raise ValueError(f"{path}「{DETAIL_SHEET}」缺少列: {', '.join(missing)}")
        date_columns = ("标准日期", "签订日期", "年月")
        if not any(column in headers for column in date_columns):
            raise ValueError(f"{path}「{DETAIL_SHEET}」缺少可用于匹配的日期列")

        records: dict[tuple[str, str], list[RawDetailRecord]] = defaultdict(list)
        indexes = {column: headers.index(column) for column in headers}
        for row_number, values in enumerate(rows, start=2):
            row: dict[str, object] = {
                header: values[index]
                for header, index in indexes.items()
                if index < len(values)
            }
            code = _text(row.get("项目编码"))
            name = _text(row.get("项目名称"))
            identity = ("code", _code_key(code)) if code else ("name", _name_key(name))
            if not identity[1]:
                continue

            amount_value = row.get("含税金额")
            amount = Decimal("0")
            if isinstance(amount_value, str) and amount_value.strip().startswith("#"):
                if "不含税金额" not in row or "7%增值税" not in row:
                    raise ValueError(
                        f"{path.name} 第{row_number}行含税金额为错误值且无可回补列"
                    )
                net = _amount(
                    row["不含税金额"],
                    context=f"{path.name} 第{row_number}行「不含税金额」",
                    allow_blank=False,
                )
                tax = _amount(
                    row["7%增值税"],
                    context=f"{path.name} 第{row_number}行「7%增值税」",
                    allow_blank=False,
                )
                amount = net + tax
                row["含税金额"] = float(amount)
            else:
                amount = _amount(
                    amount_value,
                    context=f"{path.name} 第{row_number}行「含税金额」",
                )

            match_key = _detail_match_key(row, context=f"{path.name} 第{row_number}行")
            row["来源文件"] = "原始汇总"
            records[identity].append(RawDetailRecord(match_key, amount, row))
    finally:
        workbook.close()
    return dict(records)


def _find_raw_project(
    code: str,
    name: str,
    by_code: dict[str, RawProject],
    by_name: dict[str, list[RawProject]],
) -> tuple[RawProject | None, str]:
    code_key = _code_key(code)
    if code_key and code_key in by_code:
        return by_code[code_key], "项目编码"

    name_matches = by_name.get(_name_key(name), [])
    if len(name_matches) == 1:
        return name_matches[0], "项目名称"
    if len(name_matches) > 1:
        return None, "项目名称对应多个原始项目，需人工复核"
    return None, ""


def read_processed_file(path: Path, root: Path) -> ProcessedFile:
    try:
        frame = pd.read_excel(path, sheet_name=DETAIL_SHEET, dtype=object)
    except ValueError as exc:
        raise ValueError(f"{path} 缺少工作表「{DETAIL_SHEET}」") from exc

    required = ("项目编码", "项目名称", "含税金额")
    missing = [column for column in required if column not in frame.columns]
    if missing:
        raise ValueError(f"{path} 缺少列: {', '.join(missing)}")

    projects: dict[tuple[str, str], tuple[str, str, Decimal]] = {}
    amount = Decimal("0")
    missing_identity = False
    repaired_amount_rows = 0
    for row_number, (frame_index, row) in enumerate(frame.iterrows(), start=2):
        code = _text(row["项目编码"])
        name = _text(row["项目名称"])
        amount_context = f"{path.name} 第{row_number}行"
        try:
            row_amount = _amount(
                row["含税金额"],
                context=f"{amount_context}「含税金额」",
            )
        except ValueError:
            error_value = _text(row["含税金额"])
            if (
                not error_value.startswith("#")
                or "不含税金额" not in frame.columns
                or "7%增值税" not in frame.columns
            ):
                raise
            net = _amount(
                row["不含税金额"],
                context=f"{amount_context}「不含税金额」",
                allow_blank=False,
            )
            tax = _amount(
                row["7%增值税"],
                context=f"{amount_context}「7%增值税」",
                allow_blank=False,
            )
            row_amount = net + tax
            frame.at[frame_index, "含税金额"] = float(row_amount)
            repaired_amount_rows += 1
        amount += row_amount
        if not code and not name:
            missing_identity = True
            continue
        key = ("code", _code_key(code)) if code else ("name", _name_key(name))
        if key not in projects:
            projects[key] = (code, name, Decimal("0"))
        prior_code, prior_name, prior_amount = projects[key]
        projects[key] = (prior_code or code, prior_name or name, prior_amount + row_amount)

    issue = ""
    project_key: tuple[str, str] | None = None
    code = name = ""
    if missing_identity:
        issue = "存在未填写项目编码和项目名称的明细行"
    elif len(projects) == 1:
        project_key, (code, name, _) = next(iter(projects.items()))
    elif len(projects) > 1:
        issue = "一个文件包含多个项目"
    else:
        issue = "文件没有可识别的项目明细"

    frame.insert(0, "来源文件", str(path.relative_to(root)))
    return ProcessedFile(
        path=path,
        relative_name=str(path.relative_to(root)),
        project_key=project_key,
        code=code,
        name=name,
        amount=amount,
        frame=frame,
        issue=issue,
        repaired_amount_rows=repaired_amount_rows,
    )


def _row_for_group(
    group: ProjectGroup,
    raw_project: RawProject | None,
    status: str,
    delete_status: str,
) -> dict[str, object]:
    raw_amount = raw_project.amount if raw_project else None
    current_amount = group.amount
    difference = current_amount - raw_amount if raw_amount is not None else current_amount
    latest_month, latest_amount = _latest_month_total(group.files)
    latest_match = ""
    note = ""
    if status == "金额不同":
        if latest_amount is None:
            latest_match = "无法判断（缺少有效年月）"
        elif _rounded(difference) == _rounded(latest_amount):
            latest_match = "是"
            note = f"差额与最新月份（{latest_month}）含税金额合计一致"
        else:
            latest_match = "否"
    return {
        "项目编码": group.code or (raw_project.code if raw_project else ""),
        "项目名称": group.name or (raw_project.name if raw_project else ""),
        "原始汇总金额": float(_rounded(raw_amount)) if raw_amount is not None else None,
        "本次含税金额合计": float(_rounded(current_amount)),
        "金额差异": float(_rounded(difference)) if raw_amount is not None else None,
        "最新月份": latest_month,
        "最新月份含税金额": float(_rounded(latest_amount)) if latest_amount is not None else None,
        "差额等于最新月份金额": latest_match,
        "备注": note,
        "对比结果": status,
        "匹配依据": group.match_method,
        "文件数": len(group.files),
        "剔除原始匹配明细数": 0,
        "保留差异明细数": 0,
        "本次独有明细数": 0,
        "原始独有明细数": 0,
        "差异明细金额合计": 0.0,
        "明细金额与汇总差异一致": "",
        "含税错误回补行数": sum(item.repaired_amount_rows for item in group.files),
        "来源文件": "；".join(item.relative_name for item in group.files),
        "处理结果": delete_status,
    }


def _new_detail_rows(
    group: ProjectGroup,
    status: str,
    raw_detail_records: dict[tuple[str, str], list[RawDetailRecord]],
    summary_row: dict[str, object],
) -> tuple[list[dict[str, object]], int, int, int, Decimal]:
    raw_records = (
        raw_detail_records.get(group.raw_project.identity, [])
        if group.raw_project
        else []
    )
    remaining = Counter(
        record.match_key for record in raw_records if record.match_key is not None
    )
    matched_rows: Counter[DetailMatchKey] = Counter()
    matched_count = 0
    current_only_count = 0
    details: list[dict[str, object]] = []

    for item in group.files:
        for row_number, (_, row) in enumerate(item.frame.iterrows(), start=2):
            detail = {str(key): value for key, value in row.items()}
            match_key = _detail_match_key(
                detail, context=f"{item.relative_name} 第{row_number}行"
            )
            if match_key is not None and remaining[match_key] > 0:
                remaining[match_key] -= 1
                matched_rows[match_key] += 1
                matched_count += 1
                continue

            current_only_count += 1
            amount = _amount(
                detail.get("含税金额"),
                context=f"{item.relative_name} 第{row_number}行「含税金额」",
            )
            detail["对比结果"] = status
            detail["差异来源"] = "本次有、原始无或关键字段不同"
            detail["差异金额"] = float(amount)
            detail["差额等于最新月份金额"] = str(
                summary_row["差额等于最新月份金额"]
            )
            detail["项目金额分析备注"] = str(summary_row["备注"])
            details.append(detail)

    raw_only_count = 0
    for record in raw_records:
        match_key = record.match_key
        if match_key is not None and matched_rows[match_key] > 0:
            matched_rows[match_key] -= 1
            continue

        raw_only_count += 1
        detail = dict(record.data)
        detail["对比结果"] = status
        detail["差异来源"] = "原始有、本次无或关键字段不同"
        detail["差异金额"] = float(-record.amount)
        detail["差额等于最新月份金额"] = str(
            summary_row["差额等于最新月份金额"]
        )
        detail["项目金额分析备注"] = str(summary_row["备注"])
        details.append(detail)

    detail_difference = sum(
        (
            _amount(row["差异金额"], context="差异明细「差异金额」")
            for row in details
        ),
        Decimal("0"),
    )
    return details, matched_count, current_only_count, raw_only_count, detail_difference


def build_comparison(
    raw_by_code: dict[str, RawProject],
    raw_by_name: dict[str, list[RawProject]],
    processed_files: list[ProcessedFile],
    raw_detail_records: dict[tuple[str, str], list[RawDetailRecord]],
) -> tuple[list[dict[str, object]], list[dict[str, object]], list[tuple[dict[str, object], list[Path]]]]:
    grouped: dict[tuple[str, str], ProjectGroup] = {}
    manual_files: list[ProcessedFile] = []
    matched_raw_ids: set[tuple[str, str]] = set()

    for item in processed_files:
        if item.issue or item.project_key is None:
            manual_files.append(item)
            continue
        raw_project, match_method = _find_raw_project(
            item.code, item.name, raw_by_code, raw_by_name
        )
        if match_method.endswith("需人工复核"):
            item.issue = match_method
            manual_files.append(item)
            continue

        if raw_project:
            key = ("raw", f"{raw_project.identity[0]}:{raw_project.identity[1]}")
            matched_raw_ids.add(raw_project.identity)
        else:
            key = ("new", f"{item.project_key[0]}:{item.project_key[1]}")
        if key not in grouped:
            grouped[key] = ProjectGroup(
                code=item.code,
                name=item.name,
                raw_project=raw_project,
                match_method=match_method or "无原始匹配",
            )
        group = grouped[key]
        group.code = group.code or item.code
        group.name = group.name or item.name
        group.amount += item.amount
        group.files.append(item)

    comparison: list[dict[str, object]] = []
    delete_groups: list[tuple[dict[str, object], list[Path]]] = []
    changed_details: list[dict[str, object]] = []

    for group in grouped.values():
        raw_project = group.raw_project
        if raw_project is None:
            status = "原始汇总中无此项目"
            delete_status = "保留"
            detail_status = status
        elif _rounded(group.amount) == _rounded(raw_project.amount):
            status = "金额相同"
            delete_status = "待确认删除"
            row = _row_for_group(group, raw_project, status, delete_status)
            comparison.append(row)
            delete_groups.append((row, [item.path for item in group.files]))
            continue
        else:
            status = "金额不同"
            delete_status = "保留"
            detail_status = status

        summary_row = _row_for_group(group, raw_project, status, delete_status)
        (
            new_details,
            matched_count,
            current_only_count,
            raw_only_count,
            detail_difference,
        ) = _new_detail_rows(
            group, detail_status, raw_detail_records, summary_row
        )
        summary_row["剔除原始匹配明细数"] = matched_count
        summary_row["保留差异明细数"] = len(new_details)
        summary_row["本次独有明细数"] = current_only_count
        summary_row["原始独有明细数"] = raw_only_count
        summary_row["差异明细金额合计"] = float(_rounded(detail_difference))
        if raw_project:
            expected_difference = group.amount - raw_project.amount
            summary_row["明细金额与汇总差异一致"] = (
                "是"
                if _rounded(detail_difference) == _rounded(expected_difference)
                else "否"
            )
        else:
            summary_row["明细金额与汇总差异一致"] = "无原始金额基准"
        comparison.append(summary_row)
        changed_details.extend(new_details)

    for item in manual_files:
        comparison.append(
            {
                "项目编码": item.code,
                "项目名称": item.name,
                "原始汇总金额": None,
                "本次含税金额合计": float(_rounded(item.amount)),
                "金额差异": None,
                "最新月份": "",
                "最新月份含税金额": None,
                "差额等于最新月份金额": "无法判断",
                "备注": "",
                "对比结果": item.issue,
                "匹配依据": "",
                "文件数": 1,
                "剔除原始匹配明细数": 0,
                "保留差异明细数": len(item.frame),
                "本次独有明细数": len(item.frame),
                "原始独有明细数": 0,
                "差异明细金额合计": float(_rounded(item.amount)),
                "明细金额与汇总差异一致": "无法判断",
                "含税错误回补行数": item.repaired_amount_rows,
                "来源文件": item.relative_name,
                "处理结果": "保留，需人工复核",
            }
        )
        for _, row in item.frame.iterrows():
            detail = {str(key): value for key, value in row.items()}
            detail["对比结果"] = item.issue
            detail["差异来源"] = "需人工复核"
            detail["差异金额"] = float(
                _amount(
                    detail.get("含税金额"),
                    context=f"{item.relative_name}「含税金额」",
                )
            )
            detail["差额等于最新月份金额"] = "无法判断"
            detail["项目金额分析备注"] = ""
            changed_details.append(detail)

    all_raw_projects = {project.identity: project for project in raw_by_code.values()}
    for projects in raw_by_name.values():
        all_raw_projects.update((project.identity, project) for project in projects)
    for raw_project in all_raw_projects.values():
        if raw_project.identity in matched_raw_ids:
            continue
        comparison.append(
            {
                "项目编码": raw_project.code,
                "项目名称": raw_project.name,
                "原始汇总金额": float(_rounded(raw_project.amount)),
                "本次含税金额合计": None,
                "金额差异": None,
                "最新月份": "",
                "最新月份含税金额": None,
                "差额等于最新月份金额": "",
                "备注": "",
                "对比结果": "本次目录中无对应文件",
                "匹配依据": "",
                "文件数": 0,
                "剔除原始匹配明细数": 0,
                "保留差异明细数": 0,
                "本次独有明细数": 0,
                "原始独有明细数": 0,
                "差异明细金额合计": 0.0,
                "明细金额与汇总差异一致": "",
                "来源文件": "",
                "处理结果": "无文件",
            }
        )

    return comparison, changed_details, delete_groups


def write_report(
    path: Path,
    comparison: list[dict[str, object]],
    details: list[dict[str, object]],
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    comparison_columns = [
        "项目编码", "项目名称", "原始汇总金额", "本次含税金额合计", "金额差异",
        "最新月份", "最新月份含税金额", "差额等于最新月份金额", "备注",
        "对比结果", "匹配依据", "文件数", "剔除原始匹配明细数",
        "保留差异明细数", "本次独有明细数", "原始独有明细数",
        "差异明细金额合计", "明细金额与汇总差异一致",
        "来源文件", "处理结果",
        "含税错误回补行数",
    ]
    comparison_df = pd.DataFrame(comparison, columns=comparison_columns)
    details_df = pd.DataFrame(details)
    if details_df.empty:
        details_df = pd.DataFrame(columns=["来源文件", "对比结果"])
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        comparison_df.to_excel(writer, sheet_name="项目金额对比", index=False)
        details_df.to_excel(writer, sheet_name="差异项目明细", index=False)
        amount_column = next(
            (
                index
                for index, column in enumerate(details_df.columns, start=1)
                if column == "差异金额"
            ),
            None,
        )
        if amount_column is not None:
            worksheet = writer.sheets["差异项目明细"]
            for row_number in range(2, len(details_df) + 2):
                worksheet.cell(row_number, amount_column).number_format = (
                    '#,##0.00############;[Red]-#,##0.00############'
                )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="比较采购项目含税金额；默认仅生成报告，使用 --apply 才删除金额相同的文件"
    )
    parser.add_argument("--raw-sum", type=Path, default=DEFAULT_RAW_SUM, help="原始汇总工作簿")
    parser.add_argument("--std-dir", type=Path, default=DEFAULT_STD_DIR, help="本次标准化文件目录")
    parser.add_argument("--report", type=Path, default=None, help="分析汇总工作簿输出路径")
    parser.add_argument("--apply", action="store_true", help="确认后删除含税金额与原始汇总相同的文件")
    args = parser.parse_args(argv)

    raw_sum_path = args.raw_sum.expanduser().resolve()
    std_dir = args.std_dir.expanduser().resolve()
    report_path = (
        args.report.expanduser().resolve()
        if args.report
        else std_dir / REPORT_NAME
    )
    if not std_dir.is_dir():
        raise FileNotFoundError(f"标准化目录不存在: {std_dir}")

    files = sorted(
        path
        for path in std_dir.rglob("*")
        if path.is_file()
        and path.name.endswith("_processed.xlsx")
        and not path.name.startswith("~$")
    )
    if not files:
        raise FileNotFoundError(f"目录中没有 *_processed.xlsx 文件: {std_dir}")
    if report_path in files:
        raise ValueError("分析报告输出路径不能覆盖待比较的 processed 工作簿")

    raw_by_code, raw_by_name = load_raw_projects(raw_sum_path)
    raw_detail_records = load_raw_detail_records(raw_sum_path)
    processed_files = [read_processed_file(path, std_dir) for path in files]
    comparison, details, delete_groups = build_comparison(
        raw_by_code, raw_by_name, processed_files, raw_detail_records
    )

    for row, _ in delete_groups:
        row["处理结果"] = "待删除" if args.apply else "预览，未删除"
    write_report(report_path, comparison, details)

    deleted = failed = 0
    if args.apply:
        for row, candidates in delete_groups:
            errors = []
            removed = 0
            for path in candidates:
                try:
                    path.unlink()
                    removed += 1
                except OSError as exc:
                    errors.append(f"{path}: {exc}")
                    print(f"删除失败: {path}: {exc}")
            deleted += removed
            if errors:
                failed += len(errors)
                row["处理结果"] = f"删除失败 {len(errors)} 个；已删除 {removed} 个"
            else:
                row["处理结果"] = f"已删除 {removed} 个文件"
        write_report(report_path, comparison, details)

    status_counts: dict[str, int] = defaultdict(int)
    for row in comparison:
        status_counts[str(row["对比结果"])] += 1
    print(f"原始汇总: {raw_sum_path}")
    print(f"本次目录: {std_dir}")
    print(f"分析报告: {report_path}")
    print(f"扫描文件: {len(files)}")
    print("对比结果: " + "，".join(f"{key} {value} 项" for key, value in status_counts.items()))
    if args.apply:
        print(f"已删除金额相同文件: {deleted}；删除失败: {failed}")
    else:
        candidates = sum(len(paths) for _, paths in delete_groups)
        print(f"金额相同、可删除文件: {candidates}（预览模式，未删除）")
    print(f"差异/新增/需复核明细行: {len(details)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
