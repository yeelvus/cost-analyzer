#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把「材料采购台账固化」目录里的台账原样合并成 std_sum。

旧流水线 04b 的 list_std_excels 会跳过文件名以「采购部采购台账_」开头的表，
固化目录里的主表和钢筋/模板木方/砖/桩分表都是这个前缀，不能走 04a/04b。

本工具只做合并和三张汇总，不改物品名称，不重写材料归类，不做汇率换算，不去重。
含税金额沿用各表已有的泰铢口径。

输出四张表，顺序与 04b 相同：
  合并数据、项目汇总、项目金额汇总、采购总金额
「项目汇总」保留钢筋、砂浆水泥、砖、模板、碎石五类数量和金额。
原先落入「其他」的行，按优化后的材料归类拆成金额列。
用户口中的「采购金额」对应表名「采购总金额」。
"""
from __future__ import annotations

import argparse
import importlib.util
import re
import sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font

_PKG_ROOT = Path(__file__).resolve().parents[1]
_CODE_ROOT = Path(__file__).resolve().parents[2]
for _p in (str(_PKG_ROOT), str(_CODE_ROOT)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

DEFAULT_INPUT = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/01_Raw/09_材料采购台账固化"
)
DEFAULT_OUTPUT = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/03_Sum/09_采购台账/采购部采购台账_std_sum.xlsx"
)
SHEET_ORDER = ["合并数据", "项目汇总", "项目金额汇总", "采购总金额"]
_YM_RE = re.compile(r"^((?:19|20)\d{2})[-./年](0?[1-9]|1[0-2])月?$")

# 五类数量列仍走 05 的口径。原先的「其他」按这个顺序拆金额。
# 桩是分表上的材料归类，不在主表 13 类里，但金额原先全在「其他」。
OTHER_CATEGORIES = [
    "桩",
    "钢材及钢制品",
    "水泥、混凝土及水泥制品",
    "砂石地材",
    "砌筑与砂浆",
    "电气",
    "给排水及管道管件",
    "防水、保温及涂料",
    "门窗、幕墙及装饰",
    "临建、模板及安全防护",
    "机械设备及电梯",
    "专业分包、检测与费用",
    "进口打包批次",
    "其他",
]
QTY_CLASSES = [
    ("钢筋", "钢筋_kg", "钢筋_金额"),
    ("砂浆水泥", "砂浆水泥_kg", "砂浆水泥_金额"),
    ("砖", "砖_m3", "砖_金额"),
    ("模板", "模板_m2", "模板_金额"),
    ("碎石", "碎石_t", "碎石_金额"),
]


def _load_step4b():
    path = _PKG_ROOT / "流水线" / "04b_std_sum汇总.py"
    spec = importlib.util.spec_from_file_location("proc_step4b_frozen", path)
    if spec is None or spec.loader is None:
        raise ImportError(f"无法加载: {path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _is_blank(value: object) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == "" or value.strip().lower() == "nan"
    try:
        return bool(pd.isna(value))
    except Exception:
        return False


def _as_cell(value: object) -> object:
    """把 pandas/numpy 空值和标量收成 openpyxl 能写的值。不改动原有文本。"""
    if _is_blank(value):
        return ""
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if isinstance(value, (datetime, date)):
        return value
    if type(value).__module__ == "numpy" and hasattr(value, "item"):
        return value.item()
    return value


def _text_key(value: object) -> str:
    if _is_blank(value):
        return ""
    return str(value).strip()


def _year_month(value: object) -> object:
    """年月写成 YYYY-MM，供「采购总金额」按月透视。已经是该格式的原样保留。"""
    if _is_blank(value):
        return ""
    if isinstance(value, (datetime, date, pd.Timestamp)):
        return f"{value.year:04d}-{value.month:02d}"
    text = str(value).strip()
    matched = _YM_RE.match(text)
    if matched:
        return f"{int(matched.group(1)):04d}-{int(matched.group(2)):02d}"
    return text


def list_source_excels(folder: Path) -> list[Path]:
    files = []
    for path in folder.glob("*.xlsx"):
        name = path.name
        if name.startswith("~$") or name.startswith("."):
            continue
        files.append(path)
    return sorted(files)


def read_ledger(path: Path) -> tuple[pd.DataFrame, str]:
    with pd.ExcelFile(path) as book:
        if "合并数据" in book.sheet_names:
            sheet = "合并数据"
        else:
            sheet = book.sheet_names[0]
            print(f"  ⚠️ {path.name} 没有「合并数据」，改读第一张表「{sheet}」")
        frame = pd.read_excel(book, sheet_name=sheet, dtype=object)
    return frame, sheet


def _row_is_empty(row: pd.Series) -> bool:
    """物品名称、含税金额、序号都空才丢弃。有金额但没写名称的行保留。"""
    return all(_is_blank(row.get(col, "")) for col in ("物品名称", "含税金额", "序号"))


def _load_step5():
    path = _PKG_ROOT / "流水线" / "05_分类汇总刷新.py"
    spec = importlib.util.spec_from_file_location("proc_step5_frozen", path)
    if spec is None or spec.loader is None:
        raise ImportError(f"无法加载: {path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _other_category_labels(seen: list[str]) -> list[str]:
    """固定顺序在前，台账里多出来的归类插在「其他」之前。"""
    head = [name for name in OTHER_CATEGORIES if name != "其他"]
    extra = [name for name in seen if name not in OTHER_CATEGORIES]
    return head + extra + ["其他"]


def _read_merged_frame(workbook) -> pd.DataFrame:
    sheet = workbook["合并数据"]
    rows = list(sheet.iter_rows(values_only=True))
    headers = [str(cell).strip() if cell is not None else "" for cell in rows[0]]
    return pd.DataFrame(rows[1:], columns=headers)


def build_project_summary(step5, detail_src: pd.DataFrame) -> pd.DataFrame:
    """五类数量列沿用 05。分类结果为「其他」的行按材料归类汇总金额。"""
    try:
        unit_conv = step5._load_unit_conv()
    except Exception:
        unit_conv = None

    records = []
    seen_labels: list[str] = []
    for _, row in detail_src.iterrows():
        name = step5._s(row.get("物品名称", ""))
        category = step5._s(row.get("材料归类", ""))
        kind = step5.classify_row(name, category)
        amount = step5._to_num(row.get("含税金额", 0))
        quantity = 0.0
        label = ""
        if kind == "其他":
            label = category or "其他"
            if label not in seen_labels:
                seen_labels.append(label)
        else:
            quantity, _unit = step5.resolve_qty_for_class(kind, row, unit_conv)
        records.append(
            {
                "项目编码": step5._s(row.get("项目编码", "")),
                "项目名称": step5._s(row.get("项目名称", "")),
                "分类": kind,
                "材料归类": label,
                "汇总数量": quantity,
                "含税金额": amount,
            }
        )

    detail = pd.DataFrame(records)
    labels = _other_category_labels(seen_labels)
    projects = (
        detail.groupby(["项目编码", "项目名称"], as_index=False)
        .agg(明细行数=("含税金额", "count"), 合计金额=("含税金额", "sum"))
    )
    wide = projects.copy()
    for kind, qty_col, amt_col in QTY_CLASSES:
        part = detail[detail["分类"] == kind]
        grouped = part.groupby(["项目编码", "项目名称"], as_index=False).agg(
            **{qty_col: ("汇总数量", "sum"), amt_col: ("含税金额", "sum")}
        )
        wide = wide.merge(grouped, on=["项目编码", "项目名称"], how="left")

    amount_cols = []
    for label in labels:
        col = f"{label}_金额"
        amount_cols.append(col)
        part = detail[(detail["分类"] == "其他") & (detail["材料归类"] == label)]
        grouped = part.groupby(["项目编码", "项目名称"], as_index=False).agg(
            **{col: ("含税金额", "sum")}
        )
        wide = wide.merge(grouped, on=["项目编码", "项目名称"], how="left")

    qty_cols = [item[1] for item in QTY_CLASSES]
    class_amt_cols = [item[2] for item in QTY_CLASSES]
    for col in qty_cols + class_amt_cols + amount_cols:
        if col not in wide.columns:
            wide[col] = 0.0
        wide[col] = pd.to_numeric(wide[col], errors="coerce").fillna(0.0)
    for col in qty_cols:
        wide[col] = wide[col].round(0)

    wide["其他合计"] = wide[amount_cols].sum(axis=1)
    wide["分类金额合计"] = wide[class_amt_cols].sum(axis=1) + wide["其他合计"]
    wide["金额差异"] = (wide["合计金额"] - wide["分类金额合计"]).round(2)
    wide = wide.sort_values(["合计金额", "项目编码"], ascending=[False, True]).reset_index(drop=True)

    ordered = ["项目编码", "项目名称"]
    for _kind, qty_col, amt_col in QTY_CLASSES:
        ordered += [qty_col, amt_col]
    ordered += amount_cols
    ordered += ["其他合计", "合计金额", "分类金额合计", "金额差异", "明细行数"]
    return wide[ordered]


def write_project_summary(workbook, step5) -> bool:
    """用拆开的材料归类覆盖「项目汇总」。"""
    if "合并数据" not in workbook.sheetnames:
        print("  无「合并数据」，未写项目汇总")
        return False
    detail_src = _read_merged_frame(workbook)
    if detail_src.empty:
        print("  合并数据为空，未写项目汇总")
        return False

    wide = build_project_summary(step5, detail_src)
    if wide.empty:
        print("  项目汇总无有效数据")
        return False

    if "项目汇总" in workbook.sheetnames:
        del workbook["项目汇总"]

    wide = wide.reset_index(drop=True)
    wide.insert(0, "序号", range(1, len(wide) + 1))
    sheet = workbook.create_sheet("项目汇总")
    sheet.append(list(wide.columns))
    for row in wide.itertuples(index=False, name=None):
        sheet.append(list(row))

    total_row = []
    for col in wide.columns:
        if col == "序号":
            total_row.append("")
        elif col == "项目编码":
            total_row.append("")
        elif col == "项目名称":
            total_row.append("【全部项目合计】")
        elif col == "明细行数":
            total_row.append(int(wide[col].sum()))
        elif col.endswith("_kg") or col.endswith("_m3") or col.endswith("_m2") or col.endswith("_t"):
            total_row.append(round(float(wide[col].sum()), 0))
        else:
            total_row.append(float(wide[col].sum()))
    sheet.append(total_row)
    for cell in sheet[sheet.max_row]:
        cell.font = Font(bold=True)

    qty_headers = {item[1] for item in QTY_CLASSES} | {"明细行数"}
    amount_headers = {item[2] for item in QTY_CLASSES} | {
        col for col in wide.columns if col.endswith("_金额")
    } | {"其他合计", "合计金额", "分类金额合计", "金额差异"}
    step5._style_sheet(sheet, qty_headers=qty_headers, amount_headers=amount_headers)
    seq_idx = list(wide.columns).index("序号") + 1
    for row_idx in range(2, (sheet.max_row or 1) + 1):
        cell = sheet.cell(row_idx, seq_idx)
        if cell.value not in ("", None):
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for index, name in enumerate(SHEET_ORDER):
        if name in workbook.sheetnames:
            workbook.move_sheet(name, offset=index - workbook.sheetnames.index(name))

    print("  项目汇总：五类数量列保持原口径，原「其他」按材料归类拆开")
    amount_cols = [col for col in wide.columns if col.endswith("_金额") and col not in {item[2] for item in QTY_CLASSES}]
    for col in amount_cols:
        print(f"    {col[:-3]}  {float(wide[col].sum()):,.2f}")
    print(f"    其他合计  {float(wide['其他合计'].sum()):,.2f}")
    return True


def build_workbook(step4b, sources: list[Path]):
    columns = list(step4b.COMPARE_OUTPUT_COLUMNS)
    workbook, sheet = step4b._new_merge_workbook(columns)
    project_totals: dict[tuple[str, str], float] = defaultdict(float)
    next_row = 2
    written = 0
    blank_tax = 0
    tax_total = 0.0

    print(f"源文件 {len(sources)} 个，按文件名顺序合并，文件内行序不变。")
    for index, path in enumerate(sources, start=1):
        frame, _sheet = read_ledger(path)
        for col in columns:
            if col not in frame.columns:
                frame[col] = ""

        kept = 0
        skipped = 0
        file_tax = 0.0
        file_blank_tax = 0
        for _, row in frame.iterrows():
            if _row_is_empty(row):
                skipped += 1
                continue
            data = {col: _as_cell(row[col]) for col in columns}
            data["序号"] = written + 1
            data["年月"] = _year_month(row.get("年月", ""))
            step4b._append_data_row(sheet, next_row, columns, data)

            amount = step4b.coerce_amount(row.get("含税金额"))
            if amount is None:
                file_blank_tax += 1
            else:
                project_totals[(_text_key(row.get("项目编码")), _text_key(row.get("项目名称")))] += float(amount)
                file_tax += float(amount)
            kept += 1
            written += 1
            next_row += 1

        blank_tax += file_blank_tax
        tax_total += file_tax
        print(
            f"[{index}/{len(sources)}] {path.name}  "
            f"读入 {len(frame)}  写入 {kept}  跳过空行 {skipped}  "
            f"含税 {file_tax:,.2f}  含税空白 {file_blank_tax}"
        )

    print(f"合并数据 {written} 行，含税合计 {tax_total:,.2f}，含税空白 {blank_tax} 行不进项目金额汇总。")
    finalized = step4b._finalize_workbook(workbook, columns, project_totals, next_row - 1)
    return finalized, written, tax_total, blank_tax


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="汇总固化目录下的采购台账，输出与 std_sum 相同的四张表。"
    )
    parser.add_argument("--input", default=str(DEFAULT_INPUT), help="固化台账目录")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT), help="输出 xlsx 路径")
    args = parser.parse_args(argv)

    source_dir = Path(args.input).expanduser()
    output_path = Path(args.output).expanduser()
    if not source_dir.is_dir():
        print(f"源目录不存在: {source_dir}")
        return 2

    sources = list_source_excels(source_dir)
    if not sources:
        print(f"源目录没有 xlsx: {source_dir}")
        return 2

    print("固化台账汇总（原样合并，不改材料归类）")
    print(f"- 输入: {source_dir}")
    print(f"- 输出: {output_path}")

    step4b = _load_step4b()
    step5 = _load_step5()
    workbook, written, tax_total, _blank_tax = build_workbook(step4b, sources)
    if workbook is None or written == 0:
        print("没有可写入的数据，未覆盖输出文件。")
        return 1

    if not write_project_summary(workbook, step5):
        print("项目汇总写入失败，未覆盖输出文件。")
        return 1

    step4b.apply_unified_workbook_format(workbook)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary = output_path.with_suffix(output_path.suffix + ".tmp")
    workbook.save(temporary)
    temporary.replace(output_path)

    print(f"已输出: {output_path}")
    print(f"  sheets: {workbook.sheetnames}")
    if workbook.sheetnames != SHEET_ORDER:
        print(f"  ⚠️ 表顺序与预期不同: {SHEET_ORDER}")
        return 1
    print(f"  合并 {written} 行，项目金额汇总口径含税 {tax_total:,.2f}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
