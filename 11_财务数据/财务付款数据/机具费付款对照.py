#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 2024年起、能对上机具台账的付款行，写入空白的「分包付款」列。

付款月份可以晚于台账使用月份。对照口径是同一项目下：
  摘要里的使用月份与台账「年月」一致，金额落在该月成本或本次费用合计附近；
  或者单笔金额与某一台账月份、某一明细行一致，且付款日不早于使用月。
燃油、维修、采购、脚手架、板房宿舍、混凝土材料、预付款不写入。
已有分包付款（混凝土、分包、钢筋、差旅）不覆盖。
"""
from __future__ import annotations

import argparse
import re
from collections import defaultdict
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.comments import Comment

PAY_PATH = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/01_Raw/12_财务付款/1-拆分/"
    "财务付款-不含税务费用，人工费用、机票.xlsx"
)
EQ_PATH = Path("/Users/wyattsun/Desktop/邯郸中材/01成本统计/03_Sum/10_机具费/机具费_汇总.xlsx")
PAY_SHEET = "补充预扣税数据"
CUTOFF = pd.Timestamp("2024-01-01")
LABEL = "机具费"

RENT = re.compile(
    r"租赁|机具|机械|挖机|挖土|挖掘机|吊车|汽车吊|塔吊|塔机|泵车|压路|自卸|拉土|"
    r"升降|发电机|叉车|平板车|铲车|装载机|推土|洒水车|地泵|天泵|履带吊|台班|"
    r"JCB|曲臂|钩机|翻斗|渣土车|10轮|设备租"
)
BAD = re.compile(
    r"燃油|加油|汽油|柴油|用油|维修|保养|配件|零件|押金|过路|轮胎|离合|保险|"
    r"调试|超市|脚手架|板房|宿舍|办公室|行政车|厕所|房租|土地租赁|地租|"
    r"预付款|安装费|材料|采购|混凝土|分包进度|扣除材料|打印机|补胎|钢板|钢模|五金|集装箱"
)
YM_FULL = re.compile(r"(20\d{2})\s*[年./-]?\s*(0?[1-9]|1[0-2])\s*月")
YM_BARE = re.compile(r"(?<!\d)(0?[1-9]|1[0-2])\s*月份?")
RANGE = re.compile(
    r"(20\d{2})?[./年]?(0?[1-9]|1[0-2])[./月](\d{1,2})?\s*[-~到至]+\s*"
    r"(20\d{2})?[./年]?(0?[1-9]|1[0-2])[./月](\d{1,2})?"
)


def close(amount: float, target: float, ratio: float = 0.02, abs_tol: float = 2.0) -> bool:
    if abs(target) < 1:
        return False
    diff = abs(amount - target)
    return diff <= abs_tol or diff / abs(target) <= ratio


def infer_year(month: int, pay_date: pd.Timestamp) -> int:
    return int(pay_date.year if month <= pay_date.month else pay_date.year - 1)


def parse_months(text: str, pay_date: pd.Timestamp) -> list[str]:
    found: list[str] = []
    for year, month in YM_FULL.findall(text):
        found.append(f"{int(year):04d}-{int(month):02d}")
    for year1, month1, _day1, year2, month2, _day2 in RANGE.findall(text):
        start_m, end_m = int(month1), int(month2)
        if year1 and year2:
            start_y, end_y = int(year1), int(year2)
        elif year1:
            start_y = int(year1)
            end_y = start_y if end_m >= start_m else start_y + 1
        else:
            end_y = infer_year(end_m, pay_date)
            start_y = end_y if start_m <= end_m else end_y - 1
        year, month = start_y, start_m
        guard = 0
        while (year < end_y or (year == end_y and month <= end_m)) and guard < 4:
            found.append(f"{year:04d}-{month:02d}")
            month += 1
            if month == 13:
                month = 1
                year += 1
            guard += 1
    if not found:
        for month in YM_BARE.findall(text):
            month_i = int(month)
            found.append(f"{infer_year(month_i, pay_date):04d}-{month_i:02d}")
    unique: list[str] = []
    for item in found:
        if item not in unique:
            unique.append(item)
    return unique


def is_equipment_rent(text: str) -> bool:
    cleaned = str(text or "").replace("租赁采购", "租赁")
    if BAD.search(cleaned):
        return False
    return bool(RENT.search(cleaned))


def load_frames() -> tuple[pd.DataFrame, pd.DataFrame]:
    pay = pd.read_excel(PAY_PATH, sheet_name=PAY_SHEET)
    equipment = pd.read_excel(EQ_PATH, sheet_name="汇总")
    pay["日期"] = pd.to_datetime(pay["日期"], errors="coerce")
    pay["付款金额"] = pd.to_numeric(pay["付款金额"], errors="coerce").fillna(0.0)
    pay["项目编码"] = pay["项目编码"].fillna("").astype(str)
    pay["excel_row"] = pay.index + 2
    equipment["成本金额"] = pd.to_numeric(equipment["成本金额"], errors="coerce").fillna(0.0)
    equipment["本次费用合计"] = pd.to_numeric(equipment["本次费用合计"], errors="coerce").fillna(0.0)
    equipment["项目编码"] = equipment["项目编码"].astype(str)
    equipment["年月"] = equipment["年月"].astype(str)
    return pay, equipment


def ledger_maps(equipment: pd.DataFrame):
    months: dict[str, dict[str, dict[str, float]]] = {}
    lines: dict[str, list[tuple[str, float, float]]] = defaultdict(list)
    names = equipment.groupby("项目编码")["项目名称"].first().to_dict()
    for code, group in equipment.groupby("项目编码"):
        bucket: dict[str, dict[str, float]] = {}
        for year_month, part in group.groupby("年月"):
            bucket[year_month] = {
                "成本": float(part["成本金额"].sum()),
                "付款": float(part["本次费用合计"].sum()),
            }
            for _, row in part.iterrows():
                lines[code].append((year_month, float(row["成本金额"]), float(row["本次费用合计"])))
        months[code] = bucket
    return months, lines, names


def _within_lag(pay_date: pd.Timestamp, year_month: str) -> bool:
    year, month = map(int, year_month.split("-"))
    start = pd.Timestamp(year=year, month=month, day=1)
    if pay_date < start - pd.Timedelta(days=3):
        return False
    return pay_date <= start + pd.DateOffset(months=14)


def _month_already_used(notes: list[str], year_month: str) -> bool:
    token = f"台账 {year_month}"
    return any(token in note or year_month in note for note in notes)


def match_payments(pay: pd.DataFrame, equipment: pd.DataFrame) -> dict[int, str]:
    """excel 行号 -> 批注。含已标机具费，避免同一台账月份被再配一次。"""
    months, lines, _names = ledger_maps(equipment)
    work = pay[(pay["日期"] >= CUTOFF) & (pay["项目编码"].isin(months))].copy()
    work["摘要S"] = work["摘要"].fillna("").astype(str)
    work["lab"] = work["分包付款"].fillna("").astype(str).str.strip()
    work = work[work["摘要S"].map(is_equipment_rent) & work["lab"].isin(["", LABEL])]
    protected = set(work.loc[work["lab"] == LABEL, "excel_row"].astype(int))

    matched: dict[int, str] = {}
    for code, group in work.groupby("项目编码"):
        month_map = months[code]
        by_month: dict[str, list[tuple]] = defaultdict(list)
        no_month: list[tuple] = []
        for _, row in group.iterrows():
            mentioned = [item for item in parse_months(row["摘要S"], row["日期"]) if item in month_map]
            record = (
                float(row["付款金额"]),
                int(row["excel_row"]),
                row["日期"],
                mentioned,
                str(row["lab"]),
            )
            if len(mentioned) == 1:
                by_month[mentioned[0]].append(record)
            elif len(mentioned) >= 2:
                span_cost = sum(month_map[item]["成本"] for item in mentioned)
                span_fee = sum(month_map[item]["付款"] for item in mentioned)
                if close(record[0], span_cost, 0.08) or close(record[0], span_fee, 0.08):
                    matched[record[1]] = (
                        f"跨月 {','.join(mentioned)}，台账成本 {span_cost:,.0f}"
                    )
                else:
                    no_month.append(record)
            else:
                no_month.append(record)

        for year_month, records in by_month.items():
            cost = month_map[year_month]["成本"]
            fee = month_map[year_month]["付款"]
            cap = max(cost, fee)
            total = sum(item[0] for item in records)
            chosen = records
            if total > cap * 1.03 and not (close(total, cost, 0.03) or close(total, fee, 0.03)):
                chosen = []
                filled = 0.0
                # 已标的机具费先占额度，空白行只用剩余部分
                ordered = sorted(records, key=lambda item: (item[4] != LABEL, -item[0]))
                for record in ordered:
                    if record[0] <= 0:
                        continue
                    if filled + record[0] <= cap * 1.02 + 2 or record[4] == LABEL:
                        chosen.append(record)
                        filled += record[0]
            for amount, excel_row, _date, _mentioned, _lab in chosen:
                if amount <= 0:
                    continue
                matched[excel_row] = f"台账 {year_month}，月成本 {cost:,.0f}"

        used_notes = list(matched.values())
        used_line_keys: set[tuple[str, int]] = set()
        for amount, excel_row, pay_date, _mentioned, _lab in sorted(no_month, key=lambda item: -item[0]):
            if excel_row in matched or amount < 500:
                continue
            best: tuple[int, str, str, float] | None = None
            for year_month, cost, fee in lines[code]:
                if not _within_lag(pay_date, year_month):
                    continue
                for label, value in (("明细成本", cost), ("明细付款", fee)):
                    key = (year_month, round(value))
                    if key in used_line_keys:
                        continue
                    if close(amount, value, 0.008, 2):
                        year, month = map(int, year_month.split("-"))
                        distance = (pay_date - pd.Timestamp(year=year, month=month, day=1)).days
                        if best is None or distance < best[0]:
                            best = (distance, year_month, label, value)
            if best is None:
                for year_month, values in month_map.items():
                    if _month_already_used(used_notes, year_month):
                        continue
                    if not _within_lag(pay_date, year_month):
                        continue
                    for label, value in (("月成本", values["成本"]), ("月付款", values["付款"])):
                        if close(amount, value, 0.008, 2):
                            year, month = map(int, year_month.split("-"))
                            distance = (pay_date - pd.Timestamp(year=year, month=month, day=1)).days
                            if best is None or distance < best[0]:
                                best = (distance, year_month, label, value)
            if best:
                matched[excel_row] = f"金额对应台账 {best[1]} {best[2]} {best[3]:,.0f}"
                used_notes.append(matched[excel_row])
                used_line_keys.add((best[1], round(best[3])))

    _trim_to_project(pay, months, matched, protected)
    return matched


def _trim_to_project(pay: pd.DataFrame, months, matched: dict[int, str], protected: set[int]) -> None:
    """项目匹配付款超过台账成本 5% 时，先拿掉还没写入的非精确行。"""
    amount_of = dict(zip(pay["excel_row"].astype(int), pay["付款金额"].astype(float)))
    code_of = dict(zip(pay["excel_row"].astype(int), pay["项目编码"].astype(str)))
    by_code: dict[str, list[int]] = defaultdict(list)
    for excel_row in matched:
        by_code[code_of[excel_row]].append(excel_row)
    for code, rows in by_code.items():
        cost = sum(item["成本"] for item in months[code].values())
        if cost <= 0:
            continue
        total = sum(amount_of[row] for row in rows)
        if total <= cost * 1.05:
            continue
        loose = sorted(
            (
                row
                for row in rows
                if row not in protected and "金额对应" not in matched[row]
            ),
            key=lambda row: amount_of[row],
            reverse=True,
        )
        for row in loose:
            if total <= cost * 1.05:
                break
            total -= amount_of[row]
            del matched[row]


def summarize(pay: pd.DataFrame, equipment: pd.DataFrame, matched: dict[int, str]) -> None:
    months, _lines, names = ledger_maps(equipment)
    amount_of = dict(zip(pay["excel_row"].astype(int), pay["付款金额"].astype(float)))
    code_of = dict(zip(pay["excel_row"].astype(int), pay["项目编码"].astype(str)))
    labels = pay.set_index("excel_row")["分包付款"].fillna("").astype(str).str.strip()
    new_rows = [row for row in matched if labels.get(row, "") == ""]
    print(
        f"2024年起匹配 {len(matched)} 行，付款金额 {sum(amount_of[row] for row in matched):,.2f}；"
        f"其中新写入空白列 {len(new_rows)} 行，{sum(amount_of[row] for row in new_rows):,.2f}"
    )
    ledger_total = sum(item["成本"] for bucket in months.values() for item in bucket.values())
    print(f"机具台账成本 {ledger_total:,.2f}")
    print(f"{'项目':<16}{'台账成本':>14}{'匹配付款':>14}{'比例':>8}{'行':>6}")
    rows = []
    for code, bucket in months.items():
        cost = sum(item["成本"] for item in bucket.values())
        hit_rows = [row for row in matched if code_of.get(row) == code]
        paid = sum(amount_of[row] for row in hit_rows)
        rows.append((cost, names.get(code, code), paid, len(hit_rows)))
    for cost, name, paid, count in sorted(rows, reverse=True):
        ratio = paid / cost if cost else 0
        print(f"{name:<16}{cost:14,.0f}{paid:14,.0f}{ratio:8.0%}{count:6}")


def write_labels(matched: dict[int, str]) -> int:
    workbook = load_workbook(PAY_PATH)
    sheet = workbook[PAY_SHEET]
    headers = [cell.value for cell in sheet[1]]
    column = headers.index("分包付款") + 1
    written = 0
    for excel_row, note in matched.items():
        cell = sheet.cell(excel_row, column)
        current = "" if cell.value is None else str(cell.value).strip()
        if current:
            continue
        cell.value = LABEL
        cell.comment = Comment(note, "机具对照")
        written += 1
    temporary = PAY_PATH.with_suffix(".xlsx.tmp")
    workbook.save(temporary)
    temporary.replace(PAY_PATH)
    return written


def main() -> int:
    parser = argparse.ArgumentParser(description="对照机具台账，在空白分包付款列写入机具费")
    parser.add_argument("--write", action="store_true", help="写回财务付款工作簿")
    args = parser.parse_args()
    pay, equipment = load_frames()
    matched = match_payments(pay, equipment)
    summarize(pay, equipment, matched)
    if not args.write:
        print("未写回。确认后加 --write")
        return 0
    written = write_labels(matched)
    print(f"已写入空白分包付款 {written} 行：{LABEL}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
