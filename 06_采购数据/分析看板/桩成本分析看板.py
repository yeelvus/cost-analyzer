#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
from datetime import datetime
from html import escape
import importlib.util
import json
import math
import re
import shutil
import sys
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd


SCRIPT_DIR = Path(__file__).resolve().parent
_PROJECT_INFO_UTIL = SCRIPT_DIR.parents[2] / "0_项目基本信息" / "excel_formatting_utils.py"

apply_common_excel_layout = None
try:
    if _PROJECT_INFO_UTIL.is_file():
        _spec = importlib.util.spec_from_file_location("excel_formatting_utils", str(_PROJECT_INFO_UTIL))
        if _spec and _spec.loader:
            _mod = importlib.util.module_from_spec(_spec)
            _spec.loader.exec_module(_mod)
            apply_common_excel_layout = getattr(_mod, "apply_common_excel_layout", None)
except Exception:
    apply_common_excel_layout = None

_PKG = SCRIPT_DIR.parent
_CODE = _PKG.parent
for _p in (str(_PKG), str(_CODE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

try:
    from _采购路径 import ANALYSIS_DIR, SUM_DIR

    SUMMARY_INPUT_ROOTS = [SUM_DIR]
    ANALYSIS_OUTPUT_ROOT = ANALYSIS_DIR
except Exception:
    _PROJECT_ROOT = Path.home() / "Desktop" / "邯郸中材" / "01成本统计"
    SUMMARY_INPUT_ROOTS = [_PROJECT_ROOT / "03_Sum" / "09_采购台账"]
    ANALYSIS_OUTPUT_ROOT = _PROJECT_ROOT / "04_html" / "采购数据分析"

DEFAULT_INPUT_FILE = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/03_Sum/09_采购台账/"
    "采购部采购台账_固化汇总.xlsx"
)
INPUT_GLOB = "*std_sum*.xlsx"
DEFAULT_SHEET_NAME = "合并数据"
OUTPUT_SUFFIX = "_桩成本分析看板"

PILE_KEYWORD = "桩"
PILE_COST_PREFIX = "（打桩费）"
DRIVING_KEYWORDS = ("打桩", "施工")
SERVICE_EXCLUDE_KEYWORDS = ("运费", "引孔", "设备", "进场", "费用", "检测", "应变", "维修", "接桩", "截桩", "破桩")

# 兼容 400x400x13m / 400mm×400mm×13m / 400*400*12米 等多种写法
SPEC_PATTERN = re.compile(
    r"(?P<width>\d+(?:\.\d+)?)\s*(?:mm|毫米)?\s*[xX×*＊]\s*"
    r"(?P<height>\d+(?:\.\d+)?)\s*(?:mm|毫米)?\s*[xX×*＊]\s*"
    r"(?P<length>\d+(?:\.\d+)?)\s*(?:m|米)",
    re.IGNORECASE,
)


def parse_args():
    parser = argparse.ArgumentParser(description="生成桩材与打桩费成本分析交互式 HTML 看板与 Excel")
    parser.add_argument("input_file", nargs="?", default="", help=f"输入 Excel；默认 {DEFAULT_INPUT_FILE}")
    parser.add_argument("--sheet-name", default=DEFAULT_SHEET_NAME, help="工作表名，默认 合并数据")
    parser.add_argument("--output-file", default="", help="自定义输出 HTML 路径")
    return parser.parse_args()


def build_output_path(input_file: Path, custom_output: str) -> tuple[Path, Path]:
    if custom_output:
        html_p = Path(custom_output).expanduser().resolve()
        return html_p, html_p.with_suffix(".xlsx")
    html_dir = ANALYSIS_OUTPUT_ROOT / "HTML"
    excel_dir = ANALYSIS_OUTPUT_ROOT / "Excel"
    html_dir.mkdir(parents=True, exist_ok=True)
    excel_dir.mkdir(parents=True, exist_ok=True)
    return html_dir / f"{input_file.stem}{OUTPUT_SUFFIX}.html", excel_dir / f"{input_file.stem}{OUTPUT_SUFFIX}.xlsx"


def find_latest_summary_file() -> Path | None:
    if DEFAULT_INPUT_FILE.is_file():
        return DEFAULT_INPUT_FILE
    for root in SUMMARY_INPUT_ROOTS:
        if root.is_dir():
            cands = [p for p in root.glob(INPUT_GLOB) if p.is_file()]
            if cands:
                return max(cands, key=lambda p: p.stat().st_mtime)
    return None


def is_blank(val: object) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and math.isnan(val):
        return True
    return str(val).strip().lower() in {"", "nan", "none", "null"}


def parse_year_month_text(val: object) -> str | None:
    if is_blank(val):
        return None
    txt = str(val).strip()
    # 优先匹配 10/11/12 两位数月份，避免被单数字 1 截断
    m = re.search(r"((?:19|20)\d{2})\D{0,2}(1[0-2]|0?[1-9])(?!\d)", txt)
    if m:
        return f"{int(m.group(1))}-{int(m.group(2)):02d}"
    m2 = re.fullmatch(r"((?:19|20)\d{2})(1[0-2]|0[1-9])", re.sub(r"\D", "", txt))
    if m2:
        return f"{int(m2.group(1))}-{int(m2.group(2)):02d}"
    return None


def format_dimension(value: float) -> str:
    r = round(value)
    if math.isclose(value, r, abs_tol=1e-9):
        return str(int(r))
    return f"{value:.3f}".rstrip("0").rstrip(".")


def classify_item(item_name: object) -> str | None:
    if is_blank(item_name):
        return None
    txt = str(item_name).strip()
    if not txt or PILE_KEYWORD not in txt:
        return None
    if txt.startswith(PILE_COST_PREFIX) or any(k in txt for k in DRIVING_KEYWORDS):
        return "打桩费"
    if any(k in txt for k in SERVICE_EXCLUDE_KEYWORDS) or "费" in txt:
        return None
    return "桩材"


def parse_spec(spec_text: object) -> dict[str, Any] | None:
    if is_blank(spec_text):
        return None
    m = SPEC_PATTERN.search(str(spec_text).strip())
    if not m:
        return None
    w, h, l = float(m.group("width")), float(m.group("height")), float(m.group("length"))
    if w <= 0 or h <= 0 or l <= 0:
        return None
    canon = f"{format_dimension(w)}x{format_dimension(h)}x{format_dimension(l)}m"
    sec = f"{format_dimension(w)}x{format_dimension(h)}"
    return {"宽mm": w, "高mm": h, "长度m": l, "标准规格": canon, "截面规格": sec}


def weighted_average(frame: pd.DataFrame, value_col: str, weight_col: str) -> float | None:
    if frame.empty:
        return None
    valid = frame[[value_col, weight_col]].dropna()
    valid = valid[valid[weight_col] > 0]
    if valid.empty:
        return None
    tot_w = float(valid[weight_col].sum())
    return float((valid[value_col] * valid[weight_col]).sum() / tot_w) if tot_w > 0 else None


def load_source_data(input_file: Path, sheet_name: str) -> pd.DataFrame:
    df = pd.read_excel(input_file, sheet_name=sheet_name)
    df.columns = [str(c).strip() for c in df.columns]
    if "标准项目名称" not in df.columns and "项目名称" in df.columns:
        df["标准项目名称"] = df["项目名称"]
    if "标准单位" not in df.columns and "单位" in df.columns:
        df["标准单位"] = df["单位"]
    if "项目编码" not in df.columns:
        df["项目编码"] = ""
    if "货币种类" not in df.columns:
        df["货币种类"] = "泰铢"
    required = ["标准项目名称", "物品名称", "规格", "标准单位", "数量", "单价", "不含税金额", "供货商名称"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"缺少必要列: {', '.join(missing)}")
    return df


def prepare_analysis_data(df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, int], str]:
    mask = df["物品名称"].astype(str).str.contains(PILE_KEYWORD, na=False)
    if "材料归类" in df.columns:
        mask = mask | df["材料归类"].astype(str).str.contains(PILE_KEYWORD, na=False)
    pile_df = df[mask].copy()
    pile_df["分类"] = pile_df["物品名称"].apply(classify_item)
    pile_df["标准单位"] = pile_df["标准单位"].astype(str).str.strip()
    pile_df["标准项目名称"] = pile_df["标准项目名称"].fillna("未命名项目").astype(str).str.strip()
    pile_df["项目编码"] = pile_df["项目编码"].fillna("").astype(str).str.strip()
    pile_df["供货商名称"] = pile_df["供货商名称"].fillna("-").astype(str).str.strip()
    pile_df["数量"] = pd.to_numeric(pile_df["数量"], errors="coerce")
    pile_df["单价"] = pd.to_numeric(pile_df["单价"], errors="coerce")
    pile_df["不含税金额"] = pd.to_numeric(pile_df["不含税金额"], errors="coerce")

    # 解析年月（优先 年月，其次 标准日期）
    if "年月" in pile_df.columns:
        pile_df["年-月"] = pile_df["年月"].apply(parse_year_month_text)
    else:
        pile_df["年-月"] = None
    if "标准日期" in pile_df.columns:
        miss_ym = pile_df["年-月"].isna()
        pile_df.loc[miss_ym, "年-月"] = pile_df.loc[miss_ym, "标准日期"].apply(parse_year_month_text)

    parsed = pile_df["规格"].apply(parse_spec)
    pile_df["宽mm"] = parsed.apply(lambda v: v["宽mm"] if v else None)
    pile_df["高mm"] = parsed.apply(lambda v: v["高mm"] if v else None)
    pile_df["长度m"] = parsed.apply(lambda v: v["长度m"] if v else None)
    pile_df["标准规格"] = parsed.apply(lambda v: v["标准规格"] if v else None)
    pile_df["截面规格"] = parsed.apply(lambda v: v["截面规格"] if v else None)

    stats = {
        "桩相关总行数": int(len(pile_df)),
        "标准单位为根": int((pile_df["标准单位"] == "根").sum()),
        "分类成功": int(pile_df["分类"].notna().sum()),
        "规格可解析": int(pile_df["长度m"].notna().sum()),
    }

    analysis_df = pile_df[
        pile_df["分类"].notna()
        & (pile_df["标准单位"] == "根")
        & pile_df["长度m"].notna()
        & pile_df["单价"].notna() & (pile_df["单价"] > 0)
        & pile_df["数量"].notna() & (pile_df["数量"] > 0)
    ].copy()

    analysis_df["规格"] = analysis_df["标准规格"]
    analysis_df["每米成本"] = analysis_df["单价"] / analysis_df["长度m"]
    analysis_df["不含税金额"] = analysis_df["不含税金额"].fillna(analysis_df["单价"] * analysis_df["数量"])
    analysis_df["总米数"] = analysis_df["数量"] * analysis_df["长度m"]

    curr_counts = analysis_df["货币种类"].fillna("泰铢").astype(str).value_counts()
    main_curr = str(curr_counts.index[0]) if len(curr_counts) else "泰铢"
    currency_label = "THB" if ("泰" in main_curr or "THB" in main_curr.upper()) else "RMB"

    stats["最终分析行数"] = int(len(analysis_df))
    stats["桩材分析行数"] = int((analysis_df["分类"] == "桩材").sum())
    stats["打桩费分析行数"] = int((analysis_df["分类"] == "打桩费").sum())
    stats["截面规格数"] = int(analysis_df["截面规格"].nunique())
    return analysis_df, stats, currency_label


def summarize_by_spec(df: pd.DataFrame, category: str) -> pd.DataFrame:
    sub = df[df["分类"] == category]
    if sub.empty:
        return pd.DataFrame(columns=[
            "规格", "截面规格", "分类", "样本数", "项目数", "供应商数", "总根数", "总米数", "总金额",
            "加权平均单价", "最低单价", "最高单价", "加权平均每米成本", "最低每米成本", "最高每米成本", "宽mm", "高mm", "长度m"
        ])
    rows = []
    for spec, g in sub.groupby("规格", sort=False):
        tot_m = float(g["总米数"].sum())
        tot_a = float(g["不含税金额"].sum())
        rows.append({
            "规格": spec,
            "截面规格": str(g["截面规格"].iloc[0]),
            "分类": category,
            "样本数": int(len(g)),
            "项目数": int(g["标准项目名称"].nunique()),
            "供应商数": int(g["供货商名称"].nunique()),
            "总根数": float(g["数量"].sum()),
            "总米数": tot_m,
            "总金额": tot_a,
            "加权平均单价": weighted_average(g, "单价", "数量"),
            "最低单价": float(g["单价"].min()),
            "最高单价": float(g["单价"].max()),
            "加权平均每米成本": (tot_a / tot_m) if tot_m > 0 else weighted_average(g, "每米成本", "数量"),
            "最低每米成本": float(g["每米成本"].min()),
            "最高每米成本": float(g["每米成本"].max()),
            "宽mm": float(g["宽mm"].iloc[0]),
            "高mm": float(g["高mm"].iloc[0]),
            "长度m": float(g["长度m"].iloc[0]),
        })
    return pd.DataFrame(rows).sort_values(by=["宽mm", "高mm", "长度m", "规格"]).reset_index(drop=True)


def summarize_by_section(df: pd.DataFrame, category: str) -> pd.DataFrame:
    sub = df[df["分类"] == category]
    if sub.empty:
        return pd.DataFrame(columns=[
            "截面规格", "分类", "样本数", "规格数", "项目数", "供应商数", "总根数", "总米数", "总金额",
            "加权平均长度m", "最短长度m", "最长长度m", "加权平均单价", "最低单价", "最高单价", "汇总每米成本", "宽mm", "高mm"
        ])
    rows = []
    for sec, g in sub.groupby("截面规格", sort=False):
        tot_m = float(g["总米数"].sum())
        tot_a = float(g["不含税金额"].sum())
        rows.append({
            "截面规格": sec,
            "分类": category,
            "样本数": int(len(g)),
            "规格数": int(g["规格"].nunique()),
            "项目数": int(g["标准项目名称"].nunique()),
            "供应商数": int(g["供货商名称"].nunique()),
            "总根数": float(g["数量"].sum()),
            "总米数": tot_m,
            "总金额": tot_a,
            "加权平均长度m": weighted_average(g, "长度m", "数量"),
            "最短长度m": float(g["长度m"].min()),
            "最长长度m": float(g["长度m"].max()),
            "加权平均单价": weighted_average(g, "单价", "数量"),
            "最低单价": float(g["单价"].min()),
            "最高单价": float(g["单价"].max()),
            "汇总每米成本": (tot_a / tot_m) if tot_m > 0 else None,
            "宽mm": float(g["宽mm"].iloc[0]),
            "高mm": float(g["高mm"].iloc[0]),
        })
    return pd.DataFrame(rows).sort_values(by=["宽mm", "高mm", "截面规格"]).reset_index(drop=True)


def summarize_by_project(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for pname, g in df.groupby("标准项目名称", sort=True):
        gp = g[g["分类"] == "桩材"]
        gd = g[g["分类"] == "打桩费"]
        p_m = float(gp["总米数"].sum())
        d_m = float(gd["总米数"].sum())
        p_amt = float(gp["不含税金额"].sum())
        d_amt = float(gd["不含税金额"].sum())
        p_pm = (p_amt / p_m) if p_m > 0 else np.nan
        d_pm = (d_amt / d_m) if d_m > 0 else np.nan
        comb_pm = (p_pm if pd.notna(p_pm) else 0.0) + (d_pm if pd.notna(d_pm) else 0.0)
        if pd.isna(p_pm) and pd.isna(d_pm):
            comb_pm = np.nan
        codes = g["项目编码"].replace("", np.nan).dropna()
        yms = g["年-月"].dropna()
        rows.append({
            "项目编码": str(codes.iloc[0]) if len(codes) else "",
            "项目名称": str(pname),
            "样本数": int(len(g)),
            "桩材总根数": float(gp["数量"].sum()),
            "桩材总米数": p_m,
            "桩材每米成本": p_pm,
            "打桩费总根数": float(gd["数量"].sum()),
            "打桩费每米成本": d_pm,
            "综合每米成本": comb_pm,
            "总不含税金额_万": (p_amt + d_amt) / 10000.0,
            "主要截面": ", ".join(g["截面规格"].value_counts().head(3).index.tolist()),
            "最新月份": str(yms.max()) if len(yms) else "-",
        })
    return pd.DataFrame(rows).sort_values("总不含税金额_万", ascending=False).reset_index(drop=True)


def summarize_monthly(df: pd.DataFrame) -> pd.DataFrame:
    valid = df[df["年-月"].notna()]
    rows = []
    for ym, g in valid.groupby("年-月", sort=True):
        gp = g[g["分类"] == "桩材"]
        gd = g[g["分类"] == "打桩费"]
        p_m = float(gp["总米数"].sum())
        d_m = float(gd["总米数"].sum())
        p_pm = (float(gp["不含税金额"].sum()) / p_m) if p_m > 0 else np.nan
        d_pm = (float(gd["不含税金额"].sum()) / d_m) if d_m > 0 else np.nan
        comb = (p_pm + d_pm) if (pd.notna(p_pm) and pd.notna(d_pm)) else np.nan
        rows.append({
            "年-月": str(ym),
            "样本数": int(len(g)),
            "桩材总米数": round(p_m, 1),
            "桩材每米成本": round(p_pm, 2) if pd.notna(p_pm) else None,
            "打桩费每米成本": round(d_pm, 2) if pd.notna(d_pm) else None,
            "综合每米成本": round(comb, 2) if pd.notna(comb) else None,
            "总金额_万": round(float(g["不含税金额"].sum()) / 10000.0, 2),
        })
    return pd.DataFrame(rows)


def _r(v, d=2):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    return round(float(v), d)


def build_payload(
    analysis_df: pd.DataFrame,
    stats: dict[str, int],
    pile_spec: pd.DataFrame,
    driving_spec: pd.DataFrame,
    pile_sec: pd.DataFrame,
    driving_sec: pd.DataFrame,
    proj_df: pd.DataFrame,
    monthly_df: pd.DataFrame,
    currency: str,
    input_name: str,
) -> dict[str, Any]:
    gp = analysis_df[analysis_df["分类"] == "桩材"]
    gd = analysis_df[analysis_df["分类"] == "打桩费"]
    g_pile_pm = (float(gp["不含税金额"].sum()) / float(gp["总米数"].sum())) if float(gp["总米数"].sum()) > 0 else 0.0
    g_drv_pm = (float(gd["不含税金额"].sum()) / float(gd["总米数"].sum())) if float(gd["总米数"].sum()) > 0 else 0.0
    g_comb_pm = g_pile_pm + g_drv_pm
    tot_amt_w = float(analysis_df["不含税金额"].sum()) / 10000.0
    yms = analysis_df["年-月"].dropna()

    # 截面合并对比
    sec_m = pile_sec[["截面规格", "汇总每米成本", "总米数", "总根数", "加权平均长度m", "项目数", "样本数"]].merge(
        driving_sec[["截面规格", "汇总每米成本", "总米数", "总根数", "样本数"]],
        on="截面规格", how="outer", suffixes=("_桩材", "_打桩费")
    )
    sections_list = []
    for _, r in sec_m.iterrows():
        p_pm = _r(r["汇总每米成本_桩材"])
        d_pm = _r(r["汇总每米成本_打桩费"])
        sections_list.append({
            "sec": str(r["截面规格"]),
            "pile_pm": p_pm,
            "drv_pm": d_pm,
            "comb_pm": round((p_pm or 0) + (d_pm or 0), 2) if (p_pm is not None and d_pm is not None) else None,
            "pile_m": _r(r["总米数_桩材"], 1) or 0,
            "pile_roots": _r(r["总根数_桩材"], 0) or 0,
            "avg_len": _r(r["加权平均长度m"], 1),
            "projects": int(r["项目数"]) if pd.notna(r["项目数"]) else 0,
            "p_n": int(r["样本数_桩材"]) if pd.notna(r["样本数_桩材"]) else 0,
            "d_n": int(r["样本数_打桩费"]) if pd.notna(r["样本数_打桩费"]) else 0,
        })
    sections_list.sort(key=lambda x: tuple(float(p) for p in x["sec"].split("x")) if "x" in x["sec"] else (9999, 9999))

    # 规格合并对比
    spec_m = pile_spec[["规格", "截面规格", "长度m", "加权平均单价", "最低单价", "最高单价", "加权平均每米成本", "总根数", "项目数", "样本数"]].merge(
        driving_spec[["规格", "加权平均单价", "最低单价", "最高单价", "加权平均每米成本", "总根数", "样本数"]],
        on="规格", how="outer", suffixes=("_桩材", "_打桩费")
    )
    specs_list = []
    for _, r in spec_m.iterrows():
        p_pm = _r(r["加权平均每米成本_桩材"])
        d_pm = _r(r["加权平均每米成本_打桩费"])
        specs_list.append({
            "spec": str(r["规格"]),
            "sec": str(r["截面规格"]) if pd.notna(r["截面规格"]) else "",
            "pile_avg": _r(r["加权平均单价_桩材"]),
            "pile_min": _r(r["最低单价_桩材"]),
            "pile_max": _r(r["最高单价_桩材"]),
            "pile_pm": p_pm,
            "drv_avg": _r(r["加权平均单价_打桩费"]),
            "drv_min": _r(r["最低单价_打桩费"]),
            "drv_max": _r(r["最高单价_打桩费"]),
            "drv_pm": d_pm,
            "comb_pm": round((p_pm or 0) + (d_pm or 0), 2) if (p_pm is not None and d_pm is not None) else None,
            "pile_roots": _r(r["总根数_桩材"], 0) or 0,
            "drv_roots": _r(r["总根数_打桩费"], 0) or 0,
            "projects": int(r["项目数"]) if pd.notna(r["项目数"]) else 0,
        })

    # 各项目数据 + 单项目月度走势 + 单项目明细
    projects_list = []
    for _, r in proj_df.iterrows():
        projects_list.append({
            "code": str(r["项目编码"]),
            "name": str(r["项目名称"]),
            "n": int(r["样本数"]),
            "pile_roots": _r(r["桩材总根数"], 0) or 0,
            "pile_m": _r(r["桩材总米数"], 1) or 0,
            "pile_pm": _r(r["桩材每米成本"]),
            "drv_roots": _r(r["打桩费总根数"], 0) or 0,
            "drv_pm": _r(r["打桩费每米成本"]),
            "comb_pm": _r(r["综合每米成本"]),
            "amt_w": _r(r["总不含税金额_万"], 1) or 0,
            "sections": str(r["主要截面"]),
            "latest_ym": str(r["最新月份"]),
        })

    proj_monthly_map: dict[str, list[dict[str, Any]]] = {}
    proj_records_map: dict[str, list[dict[str, Any]]] = {}
    proj_specs_map: dict[str, list[dict[str, Any]]] = {}

    for pname, g in analysis_df.groupby("标准项目名称", sort=False):
        pm = summarize_monthly(g)
        proj_monthly_map[str(pname)] = [
            {
                "ym": str(r["年-月"]),
                "pile_pm": _r(r["桩材每米成本"]),
                "drv_pm": _r(r["打桩费每米成本"]),
                "comb_pm": _r(r["综合每米成本"]),
                "pile_m": _r(r["桩材总米数"], 1) or 0,
            }
            for _, r in pm.iterrows()
        ]
        sp_rows = []
        for (cat, spec), sg in g.groupby(["分类", "规格"], sort=True):
            tm = float(sg["总米数"].sum())
            ta = float(sg["不含税金额"].sum())
            sp_rows.append({
                "cat": str(cat), "spec": str(spec), "sec": str(sg["截面规格"].iloc[0]),
                "roots": _r(sg["数量"].sum(), 0), "meters": _r(tm, 1),
                "unit_avg": _r(weighted_average(sg, "单价", "数量")),
                "pm": _r(ta / tm if tm > 0 else None),
                "amt_w": _r(ta / 10000.0, 2), "n": int(len(sg)),
            })
        proj_specs_map[str(pname)] = sp_rows

        rec_g = g.sort_values("年-月", ascending=False, na_position="last").head(150)
        proj_records_map[str(pname)] = [
            {
                "ym": str(r["年-月"]) if pd.notna(r["年-月"]) else "-",
                "cat": str(r["分类"]), "item": str(r["物品名称"]), "spec": str(r["规格"]),
                "roots": _r(r["数量"], 0), "price": _r(r["单价"]), "pm": _r(r["每米成本"]),
                "amt": _r(r["不含税金额"], 0), "supplier": str(r["供货商名称"]),
            }
            for _, r in rec_g.iterrows()
        ]

    monthly_list = [
        {
            "ym": str(r["年-月"]),
            "pile_pm": _r(r["桩材每米成本"]),
            "drv_pm": _r(r["打桩费每米成本"]),
            "comb_pm": _r(r["综合每米成本"]),
            "pile_m": _r(r["桩材总米数"], 1) or 0,
            "amt_w": _r(r["总金额_万"], 2) or 0,
            "n": int(r["样本数"]),
        }
        for _, r in monthly_df.iterrows()
    ]

    return {
        "meta": {
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "input_name": input_name,
            "currency": currency,
            "latest_month": str(yms.max()) if len(yms) else "-",
            "g_pile_pm": round(g_pile_pm, 2),
            "g_drv_pm": round(g_drv_pm, 2),
            "g_comb_pm": round(g_comb_pm, 2),
            "total_pile_roots": round(float(gp["数量"].sum()), 0),
            "total_pile_m": round(float(gp["总米数"].sum()), 1),
            "total_amt_w": round(tot_amt_w, 1),
            "project_count": len(projects_list),
            "section_count": stats["截面规格数"],
            "spec_count": int(analysis_df["规格"].nunique()),
            "clean_count": stats["最终分析行数"],
            "raw_count": stats["桩相关总行数"],
        },
        "monthly": monthly_list,
        "projects": projects_list,
        "proj_monthly": proj_monthly_map,
        "proj_specs": proj_specs_map,
        "proj_records": proj_records_map,
        "sections": sections_list,
        "specs": specs_list,
    }


def render_modern_html(payload: dict[str, Any], html_out: Path) -> None:
    data_json = json.dumps(payload, ensure_ascii=False)
    m = payload["meta"]
    cur = escape(m["currency"])

    html = f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>桩材与打桩费成本分析看板</title>
  <script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
  <style>
    :root {{
      --bg: #f1f5f9; --panel: #ffffff; --panel2: #f8fafc; --border: #e2e8f0;
      --text: #0f172a; --muted: #64748b; --brand: #d97706; --teal: #0d9488; --violet: #7c3aed;
      --brand-soft: rgba(217,119,6,.10); --up: #dc2626; --down: #059669;
      --shadow: 0 6px 20px rgba(15,23,42,.06);
    }}
    body.dark {{
      --bg: #0b1120; --panel: #111827; --panel2: #1e293b; --border: #263348;
      --text: #e2e8f0; --muted: #94a3b8; --brand: #fbbf24; --teal: #2dd4bf; --violet: #a78bfa;
      --brand-soft: rgba(251,191,36,.14); --up: #f87171; --down: #34d399;
      --shadow: 0 8px 24px rgba(0,0,0,.38);
    }}
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif; background: var(--bg); color: var(--text); font-size: 13px; line-height: 1.5; }}
    .wrap {{ max-width: 1480px; margin: 0 auto; padding: 20px 20px 44px; }}
    .hero {{
      background: linear-gradient(125deg, #1e293b 0%, #92400e 52%, #0f766e 100%);
      color: #fff; border-radius: 18px; padding: 24px 28px; box-shadow: 0 14px 32px rgba(15,23,42,.22);
      display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; flex-wrap: wrap;
    }}
    .hero h1 {{ margin: 0; font-size: 24px; }}
    .hero .sub {{ margin-top: 8px; opacity: .9; font-size: 13px; }}
    .btn {{
      background: var(--panel2); color: var(--text); border: 1px solid var(--border);
      padding: 7px 13px; border-radius: 9px; cursor: pointer; font-size: 12px; font-weight: 600; transition: .15s;
    }}
    .btn.hero-btn {{ background: rgba(255,255,255,.15); color: #fff; border-color: rgba(255,255,255,.28); }}
    .btn.hero-btn:hover {{ background: rgba(255,255,255,.26); }}
    .kpis {{ margin-top: 16px; display: grid; grid-template-columns: repeat(auto-fit, minmax(195px, 1fr)); gap: 12px; }}
    .kpi {{ background: var(--panel); border: 1px solid var(--border); border-radius: 14px; padding: 15px 18px; box-shadow: var(--shadow); position: relative; overflow: hidden; }}
    .kpi::before {{ content: ""; position: absolute; top: 0; left: 0; right: 0; height: 3px; background: linear-gradient(90deg, var(--brand), var(--teal)); }}
    .kpi .lbl {{ color: var(--muted); font-size: 12px; }}
    .kpi .val {{ margin-top: 6px; font-size: 25px; font-weight: 800; }}
    .kpi .sub {{ margin-top: 4px; font-size: 11px; color: var(--muted); }}
    .panel {{ margin-top: 16px; background: var(--panel); border: 1px solid var(--border); border-radius: 16px; padding: 18px 20px; box-shadow: var(--shadow); }}
    .panel-head {{ display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-wrap: wrap; margin-bottom: 12px; }}
    .panel-head h2 {{ margin: 0; font-size: 16px; font-weight: 700; }}
    .panel-sub {{ color: var(--muted); font-size: 12px; margin-top: 2px; }}
    .pills {{ display: flex; flex-wrap: wrap; gap: 7px; }}
    .pill {{ background: var(--panel2); color: var(--muted); border: 1px solid var(--border); padding: 6px 13px; border-radius: 99px; cursor: pointer; font-size: 12px; font-weight: 600; }}
    .pill.active {{ background: var(--brand); color: #fff; border-color: var(--brand); }}
    .grid-2 {{ display: grid; grid-template-columns: 1.15fr 1fr; gap: 16px; }}
    @media (max-width: 1080px) {{ .grid-2 {{ grid-template-columns: 1fr; }} }}
    .proj-cards {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(205px, 1fr)); gap: 9px; max-height: 290px; overflow-y: auto; padding: 2px; margin-bottom: 14px; }}
    .pcard {{ background: var(--panel2); border: 1px solid var(--border); border-radius: 10px; padding: 10px 12px; cursor: pointer; transition: .15s; }}
    .pcard:hover {{ border-color: var(--brand); transform: translateY(-1px); }}
    .pcard.active {{ background: var(--brand-soft); border-color: var(--brand); box-shadow: 0 0 0 1px var(--brand); }}
    .pcard .pname {{ font-weight: 700; font-size: 13px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
    .pcard .pprice {{ font-size: 17px; font-weight: 800; color: var(--brand); margin-top: 3px; }}
    .pcard .pmeta {{ font-size: 11px; color: var(--muted); margin-top: 2px; display: flex; justify-content: space-between; }}
    input.search {{ background: var(--panel2); color: var(--text); border: 1px solid var(--border); padding: 7px 12px; border-radius: 9px; font-size: 12px; min-width: 220px; }}
    input.search:focus {{ outline: none; border-color: var(--brand); }}
    .tbl-wrap {{ overflow: auto; max-height: 400px; border: 1px solid var(--border); border-radius: 10px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
    th, td {{ padding: 9px 11px; border-bottom: 1px solid var(--border); text-align: left; white-space: nowrap; }}
    th {{ background: var(--panel2); color: var(--muted); position: sticky; top: 0; z-index: 2; font-weight: 700; cursor: pointer; }}
    tbody tr:hover {{ background: var(--brand-soft); }}
    .num {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; text-align: right; }}
    .tag {{ display: inline-block; padding: 2px 8px; border-radius: 99px; font-size: 11px; font-weight: 700; }}
    .tag.pile {{ background: rgba(217,119,6,.15); color: var(--brand); }}
    .tag.drv {{ background: rgba(13,148,136,.15); color: var(--teal); }}
    .chart-box {{ width: 100%; min-height: 380px; }}
  </style>
</head>
<body>
<div class="wrap">
  <section class="hero">
    <div>
      <h1>🏗️ 桩材与打桩费成本分析看板</h1>
      <div class="sub">数据源：{escape(m["input_name"])} · 统计口径：标准单位=根且规格可解析（{cur}/m 及 {cur}/根，按米数/根数加权），已剔除运费/引孔/检测等服务费 · 生成于 {escape(m["generated_at"])}</div>
    </div>
    <div>
      <button class="btn hero-btn" id="btn-theme" onclick="toggleTheme()">🌙 夜间模式</button>
    </div>
  </section>

  <section class="kpis" id="kpi-grid"></section>

  <!-- 1. 整体月度每米成本趋势 -->
  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>📈 整体桩成本月度趋势（桩材每米 / 打桩费每米 / 综合每米 / 月采购总米数）</h2>
        <div class="panel-sub">双轴联动：折线展示各月加权每米成本，柱状图展示每月桩材采购总米数（m）</div>
      </div>
    </div>
    <div id="chart-monthly" class="chart-box" style="min-height:400px"></div>
  </section>

  <!-- 2. 各项目桩成本对比 + 单项目下钻 -->
  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>🏢 各项目桩成本全景对比与单项目月度下钻</h2>
        <div class="panel-sub">点击任意项目卡片或柱状图，右侧实时展示该项目月度每米走势 vs 公司全库均价，下方同步展示该项目规格与供货商明细</div>
      </div>
      <input class="search" id="proj-search" placeholder="🔍 搜索项目名称或编码..." oninput="renderProjectCards()" />
    </div>
    <div class="proj-cards" id="proj-cards"></div>
    <div class="grid-2">
      <div id="chart-proj-rank" class="chart-box" style="min-height:430px"></div>
      <div id="chart-proj-trend" class="chart-box" style="min-height:430px"></div>
    </div>
    <div style="margin-top:14px">
      <div class="panel-head" style="margin-bottom:8px">
        <h2 style="font-size:14px" id="proj-detail-title">当前选中项目明细</h2>
        <div class="pills" id="proj-sub-tabs">
          <button class="pill active" onclick="switchProjDetail('specs', this)">按规格汇总</button>
          <button class="pill" onclick="switchProjDetail('records', this)">采购明细与供货商</button>
        </div>
      </div>
      <div class="tbl-wrap" id="proj-detail-table"></div>
    </div>
  </section>

  <!-- 3. 截面规格 & 单规格成本对比 -->
  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>📐 截面规格与单规格成本对比（如 400x400 / 350x350 / 各桩长）</h2>
        <div class="panel-sub">支持一键切换：按截面每米成本、按具体规格每米成本、桩材单根价格区间、打桩费单根价格区间</div>
      </div>
      <div class="pills" id="spec-view-pills">
        <button class="pill active" onclick="switchSpecView('section_pm', this)">截面每米成本</button>
        <button class="pill" onclick="switchSpecView('spec_pm', this)">单规格每米成本</button>
        <button class="pill" onclick="switchSpecView('pile_range', this)">桩材单根价(低/均/高)</button>
        <button class="pill" onclick="switchSpecView('drv_range', this)">打桩费单根价(低/均/高)</button>
      </div>
    </div>
    <div id="chart-spec-main" class="chart-box" style="min-height:420px"></div>
  </section>

  <!-- 4. 项目汇总表 & 截面/规格汇总表 -->
  <section class="panel">
    <div class="panel-head">
      <h2>📋 全库项目桩成本汇总总表（点击行可联动上方项目走势）</h2>
      <input class="search" id="tbl-proj-search" placeholder="🔍 过滤项目..." oninput="renderProjTable()" />
    </div>
    <div class="tbl-wrap" id="tbl-proj"></div>
  </section>

  <section class="panel">
    <div class="panel-head">
      <h2>📊 截面规格汇总表（400x400 等按截面聚合）</h2>
    </div>
    <div class="tbl-wrap" id="tbl-section"></div>
  </section>
</div>

<script>
const D = {data_json};
const CUR = D.meta.currency || 'THB';
const SYM = CUR === 'THB' ? '฿' : '¥';
let state = {{
  dark: localStorage.getItem('pile_theme') === 'dark',
  selectedProj: D.projects.length ? D.projects[0].name : '',
  projDetailTab: 'specs',
  specView: 'section_pm',
}};

function fmt(n, dec=2) {{
  if (n === null || n === undefined || Number.isNaN(n)) return '-';
  return Number(n).toLocaleString('zh-CN', {{ minimumFractionDigits: dec, maximumFractionDigits: dec }});
}}
function plotlyTheme() {{
  return state.dark ? {{
    paper_bgcolor: '#111827', plot_bgcolor: '#111827',
    font: {{ color: '#e2e8f0', family: 'PingFang SC, Microsoft YaHei, sans-serif' }}, gridcolor: '#1f2937'
  }} : {{
    paper_bgcolor: '#ffffff', plot_bgcolor: '#ffffff',
    font: {{ color: '#0f172a', family: 'PingFang SC, Microsoft YaHei, sans-serif' }}, gridcolor: '#e2e8f0'
  }};
}}
function applyTheme() {{
  document.body.classList.toggle('dark', state.dark);
  document.getElementById('btn-theme').textContent = state.dark ? '☀️ 日间模式' : '🌙 夜间模式';
  renderAllCharts();
}}
function toggleTheme() {{
  state.dark = !state.dark;
  localStorage.setItem('pile_theme', state.dark ? 'dark' : 'light');
  applyTheme();
}}

function renderKPIs() {{
  const m = D.meta;
  const cards = [
    ['综合每米均价', `${{SYM}}${{fmt(m.g_comb_pm)}}/m`, `桩材 ${{SYM}}${{fmt(m.g_pile_pm)}} + 打桩 ${{SYM}}${{fmt(m.g_drv_pm)}}`],
    ['桩材加权每米价', `${{SYM}}${{fmt(m.g_pile_pm)}}/m`, `总计 ${{fmt(m.total_pile_roots, 0)}} 根 · ${{fmt(m.total_pile_m, 0)}} m`],
    ['打桩费加权每米价', `${{SYM}}${{fmt(m.g_drv_pm)}}/m`, `仅统计按根计价可折米样本`],
    ['累计桩类不含税金额', `${{SYM}}${{fmt(m.total_amt_w, 1)}} 万`, `最新采购月份 ${{m.latest_month}}`],
    ['覆盖工程项目数', `${{m.project_count}} 个`, `有效样本 ${{m.clean_count}} / 原始 ${{m.raw_count}} 条`],
    ['截面 / 细分规格', `${{m.section_count}} / ${{m.spec_count}}`, `如 400x400 / 350x350 等`],
  ];
  document.getElementById('kpi-grid').innerHTML = cards.map(([l, v, s]) =>
    `<div class="kpi"><div class="lbl">${{l}}</div><div class="val">${{v}}</div><div class="sub">${{s}}</div></div>`
  ).join('');
}}

function renderMonthlyChart() {{
  const rows = D.monthly || [];
  const t = plotlyTheme();
  const x = rows.map(r => r.ym);
  const traces = [
    {{ x, y: rows.map(r => r.pile_m), type: 'bar', name: '月采购桩材总米数(m)', yaxis: 'y2', marker: {{ color: state.dark ? 'rgba(251,191,36,0.22)' : 'rgba(217,119,6,0.16)' }}, hovertemplate: '采购总米数: %{{y:,.0f}} m<extra></extra>' }},
    {{ x, y: rows.map(r => r.pile_pm), type: 'scatter', mode: 'lines+markers', name: '桩材每米成本', line: {{ color: '#d97706', width: 2.8 }}, marker: {{ size: 7 }}, hovertemplate: `桩材: ${{SYM}}%{{y:.2f}}/m<extra></extra>` }},
    {{ x, y: rows.map(r => r.drv_pm), type: 'scatter', mode: 'lines+markers', name: '打桩费每米成本', line: {{ color: '#0d9488', width: 2.5 }}, marker: {{ size: 7 }}, hovertemplate: `打桩费: ${{SYM}}%{{y:.2f}}/m<extra></extra>` }},
    {{ x, y: rows.map(r => r.comb_pm), type: 'scatter', mode: 'lines+markers', name: '综合每米成本', line: {{ color: '#7c3aed', width: 3, dash: 'dot' }}, marker: {{ size: 7 }}, hovertemplate: `综合: ${{SYM}}%{{y:.2f}}/m<extra></extra>` }},
  ];
  Plotly.newPlot('chart-monthly', traces, {{
    paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    margin: {{ l: 55, r: 60, t: 35, b: 45 }}, hovermode: 'x unified',
    legend: {{ orientation: 'h', y: 1.09, x: 0 }},
    xaxis: {{ gridcolor: t.gridcolor }},
    yaxis: {{ title: `每米成本 (${{CUR}}/m)`, gridcolor: t.gridcolor }},
    yaxis2: {{ title: '总米数 (m)', overlaying: 'y', side: 'right', showgrid: false }},
  }}, {{ responsive: true, displaylogo: false }});
}}

function renderProjectCards() {{
  const kw = (document.getElementById('proj-search')?.value || '').trim().toLowerCase();
  const list = D.projects.filter(p => !kw || p.name.toLowerCase().includes(kw) || p.code.toLowerCase().includes(kw));
  document.getElementById('proj-cards').innerHTML = list.map(p => `
    <div class="pcard ${{state.selectedProj === p.name ? 'active' : ''}}" onclick="selectProject('${{p.name.replace(/'/g,"\\\\'")}}')">
      <div class="pname" title="${{p.name}}">${{p.name}}</div>
      <div class="pprice">${{p.comb_pm ? SYM + fmt(p.comb_pm) + '/m' : (p.pile_pm ? SYM + fmt(p.pile_pm) + '/m' : '-')}}</div>
      <div class="pmeta"><span>桩 ${{p.pile_pm ? fmt(p.pile_pm,0) : '-'}} · 打 ${{p.drv_pm ? fmt(p.drv_pm,0) : '-'}}</span><span>${{fmt(p.amt_w, 0)}}万</span></div>
    </div>`).join('');
}}

function selectProject(name) {{
  state.selectedProj = name;
  renderProjectCards();
  renderProjRankChart();
  renderProjTrendChart();
  renderProjDetailTable();
}}

function renderProjRankChart() {{
  const t = plotlyTheme();
  const sorted = [...D.projects].sort((a, b) => (a.comb_pm || a.pile_pm || 0) - (b.comb_pm || b.pile_pm || 0));
  const y = sorted.map(p => p.name);
  const traces = [
    {{ y, x: sorted.map(p => p.pile_pm || 0), type: 'bar', orientation: 'h', name: '桩材每米', marker: {{ color: '#d97706' }}, hovertemplate: `%{{y}}<br>桩材: ${{SYM}}%{{x:.2f}}/m<extra></extra>` }},
    {{ y, x: sorted.map(p => p.drv_pm || 0), type: 'bar', orientation: 'h', name: '打桩费每米', marker: {{ color: '#0d9488' }}, hovertemplate: `%{{y}}<br>打桩费: ${{SYM}}%{{x:.2f}}/m<extra></extra>` }},
  ];
  Plotly.newPlot('chart-proj-rank', traces, {{
    title: {{ text: '各项目每米桩成本堆叠对比（桩材 + 打桩费）', font: {{ size: 13 }} }},
    barmode: 'stack', paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    height: Math.max(430, sorted.length * 24 + 90), margin: {{ l: 130, r: 30, t: 45, b: 40 }},
    legend: {{ orientation: 'h', y: 1.07, x: 0 }},
    xaxis: {{ title: `每米成本 (${{CUR}}/m)`, gridcolor: t.gridcolor }},
    yaxis: {{ automargin: true }},
    shapes: [{{ type: 'line', x0: D.meta.g_comb_pm, x1: D.meta.g_comb_pm, y0: -0.5, y1: sorted.length - 0.5, line: {{ color: '#7c3aed', width: 2, dash: 'dash' }} }}],
  }}, {{ responsive: true, displaylogo: false }});
  document.getElementById('chart-proj-rank').on('plotly_click', ev => {{
    if (ev.points && ev.points[0]) selectProject(ev.points[0].y);
  }});
}}

function renderProjTrendChart() {{
  const t = plotlyTheme();
  const pname = state.selectedProj;
  const pRows = D.proj_monthly[pname] || [];
  const x = pRows.map(r => r.ym);
  const gMap = Object.fromEntries((D.monthly || []).map(r => [r.ym, r.pile_pm]));
  const traces = [
    {{ x, y: pRows.map(r => r.pile_m), type: 'bar', name: '本项目桩材米数(m)', yaxis: 'y2', marker: {{ color: 'rgba(217,119,6,0.20)' }} }},
    {{ x, y: pRows.map(r => r.pile_pm), type: 'scatter', mode: 'lines+markers', name: `${{pname}} 桩材/m`, line: {{ color: '#d97706', width: 3 }}, marker: {{ size: 8 }} }},
    {{ x, y: pRows.map(r => r.drv_pm), type: 'scatter', mode: 'lines+markers', name: `${{pname}} 打桩费/m`, line: {{ color: '#0d9488', width: 2.5 }}, marker: {{ size: 7 }} }},
    {{ x, y: x.map(m => gMap[m] ?? null), type: 'scatter', mode: 'lines', name: '全库同期桩材均价/m', line: {{ color: '#38bdf8', width: 2, dash: 'dash' }} }},
  ];
  Plotly.newPlot('chart-proj-trend', traces, {{
    title: {{ text: `${{pname}} — 月度每米成本走势`, font: {{ size: 13 }} }},
    paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    height: 430, margin: {{ l: 55, r: 55, t: 50, b: 45 }}, hovermode: 'x unified',
    legend: {{ orientation: 'h', y: 1.09, x: 0 }},
    xaxis: {{ gridcolor: t.gridcolor }},
    yaxis: {{ title: `每米成本 (${{CUR}}/m)`, gridcolor: t.gridcolor }},
    yaxis2: {{ title: '总米数(m)', overlaying: 'y', side: 'right', showgrid: false }},
  }}, {{ responsive: true, displaylogo: false }});
}}

function switchProjDetail(tab, btn) {{
  state.projDetailTab = tab;
  document.querySelectorAll('#proj-sub-tabs .pill').forEach(b => b.classList.remove('active'));
  if (btn) btn.classList.add('active');
  renderProjDetailTable();
}}

function renderProjDetailTable() {{
  const pname = state.selectedProj;
  document.getElementById('proj-detail-title').textContent = `📌 ${{pname}} — 桩采购规格与明细`;
  const wrap = document.getElementById('proj-detail-table');
  if (state.projDetailTab === 'specs') {{
    const rows = D.proj_specs[pname] || [];
    wrap.innerHTML = `<table><thead><tr><th>分类</th><th>规格</th><th>截面</th><th class="num">总根数</th><th class="num">总米数(m)</th><th class="num">加权单根价</th><th class="num">每米成本</th><th class="num">金额(万)</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td><span class="tag ${{r.cat==='桩材'?'pile':'drv'}}">${{r.cat}}</span></td><td><strong>${{r.spec}}</strong></td><td>${{r.sec}}</td><td class="num">${{fmt(r.roots,0)}}</td><td class="num">${{fmt(r.meters,1)}}</td><td class="num">${{SYM}}${{fmt(r.unit_avg)}}</td><td class="num"><strong>${{SYM}}${{fmt(r.pm)}}/m</strong></td><td class="num">${{fmt(r.amt_w,2)}}</td></tr>`).join('') + `</tbody></table>`;
  }} else {{
    const rows = D.proj_records[pname] || [];
    wrap.innerHTML = `<table><thead><tr><th>年月</th><th>分类</th><th>物品名称</th><th>规格</th><th class="num">根数</th><th class="num">单根价</th><th class="num">每米成本</th><th class="num">不含税金额</th><th>供货商</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td>${{r.ym}}</td><td><span class="tag ${{r.cat==='桩材'?'pile':'drv'}}">${{r.cat}}</span></td><td>${{r.item}}</td><td><strong>${{r.spec}}</strong></td><td class="num">${{fmt(r.roots,0)}}</td><td class="num">${{SYM}}${{fmt(r.price)}}</td><td class="num"><strong>${{SYM}}${{fmt(r.pm)}}</strong></td><td class="num">${{fmt(r.amt,0)}}</td><td>${{r.supplier}}</td></tr>`).join('') + `</tbody></table>`;
  }}
}}

function switchSpecView(v, btn) {{
  state.specView = v;
  document.querySelectorAll('#spec-view-pills .pill').forEach(b => b.classList.remove('active'));
  if (btn) btn.classList.add('active');
  renderSpecMainChart();
}}

function renderSpecMainChart() {{
  const t = plotlyTheme();
  let traces = [], yTitle = `每米成本 (${{CUR}}/m)`;
  if (state.specView === 'section_pm') {{
    const x = D.sections.map(s => s.sec);
    traces = [
      {{ x, y: D.sections.map(s => s.pile_pm), type: 'bar', name: '桩材每米成本', marker: {{ color: '#d97706' }} }},
      {{ x, y: D.sections.map(s => s.drv_pm), type: 'bar', name: '打桩费每米成本', marker: {{ color: '#0d9488' }} }},
      {{ x, y: D.sections.map(s => s.comb_pm), type: 'bar', name: '综合每米成本', marker: {{ color: '#7c3aed' }} }},
    ];
  }} else if (state.specView === 'spec_pm') {{
    const x = D.specs.map(s => s.spec);
    traces = [
      {{ x, y: D.specs.map(s => s.pile_pm), type: 'bar', name: '桩材每米', marker: {{ color: '#d97706' }} }},
      {{ x, y: D.specs.map(s => s.drv_pm), type: 'bar', name: '打桩费每米', marker: {{ color: '#0d9488' }} }},
      {{ x, y: D.specs.map(s => s.comb_pm), type: 'bar', name: '综合每米', marker: {{ color: '#7c3aed' }} }},
    ];
  }} else if (state.specView === 'pile_range') {{
    const list = D.specs.filter(s => s.pile_avg !== null);
    const x = list.map(s => s.spec);
    yTitle = `单根价 (${{CUR}}/根)`;
    traces = [
      {{ x, y: list.map(s => s.pile_min), type: 'bar', name: '最低价', marker: {{ color: '#2563eb' }} }},
      {{ x, y: list.map(s => s.pile_avg), type: 'bar', name: '加权均价', marker: {{ color: '#d97706' }} }},
      {{ x, y: list.map(s => s.pile_max), type: 'bar', name: '最高价', marker: {{ color: '#dc2626' }} }},
    ];
  }} else {{
    const list = D.specs.filter(s => s.drv_avg !== null);
    const x = list.map(s => s.spec);
    yTitle = `单根价 (${{CUR}}/根)`;
    traces = [
      {{ x, y: list.map(s => s.drv_min), type: 'bar', name: '最低价', marker: {{ color: '#2563eb' }} }},
      {{ x, y: list.map(s => s.drv_avg), type: 'bar', name: '加权均价', marker: {{ color: '#0d9488' }} }},
      {{ x, y: list.map(s => s.drv_max), type: 'bar', name: '最高价', marker: {{ color: '#dc2626' }} }},
    ];
  }}
  Plotly.newPlot('chart-spec-main', traces, {{
    barmode: 'group', paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    margin: {{ l: 55, r: 20, t: 35, b: 100 }}, hovermode: 'x unified',
    legend: {{ orientation: 'h', y: 1.09, x: 0 }},
    xaxis: {{ tickangle: -35, gridcolor: t.gridcolor }},
    yaxis: {{ title: yTitle, gridcolor: t.gridcolor }},
  }}, {{ responsive: true, displaylogo: false }});
}}

function renderProjTable() {{
  const kw = (document.getElementById('tbl-proj-search')?.value || '').trim().toLowerCase();
  const rows = D.projects.filter(p => !kw || p.name.toLowerCase().includes(kw) || p.code.toLowerCase().includes(kw));
  document.getElementById('tbl-proj').innerHTML = `<table><thead><tr>
    <th>项目编码</th><th>项目名称</th><th>主要截面</th><th class="num">桩材每米</th><th class="num">打桩费每米</th><th class="num">综合每米</th>
    <th class="num">桩材总米数(m)</th><th class="num">总金额(万)</th><th>最新月份</th>
  </tr></thead><tbody>` + rows.map(r => `
    <tr style="cursor:pointer" onclick="selectProject('${{r.name.replace(/'/g,"\\\\'")}}');document.getElementById('chart-proj-trend').scrollIntoView({{behavior:'smooth',block:'center'}})">
      <td>${{r.code || '-'}}</td><td><strong>${{r.name}}</strong></td><td>${{r.sections}}</td>
      <td class="num">${{r.pile_pm ? SYM + fmt(r.pile_pm) : '-'}}</td>
      <td class="num">${{r.drv_pm ? SYM + fmt(r.drv_pm) : '-'}}</td>
      <td class="num"><strong>${{r.comb_pm ? SYM + fmt(r.comb_pm) : '-'}}</strong></td>
      <td class="num">${{fmt(r.pile_m, 1)}}</td>
      <td class="num">${{fmt(r.amt_w, 1)}}</td>
      <td>${{r.latest_ym}}</td>
    </tr>`).join('') + `</tbody></table>`;
}}

function renderSectionTable() {{
  document.getElementById('tbl-section').innerHTML = `<table><thead><tr>
    <th>截面规格</th><th class="num">桩材每米成本</th><th class="num">打桩费每米成本</th><th class="num">综合每米成本</th>
    <th class="num">加权平均桩长(m)</th><th class="num">桩材总根数</th><th class="num">桩材总米数(m)</th><th class="num">涉及项目数</th>
  </tr></thead><tbody>` + D.sections.map(s => `
    <tr>
      <td><strong>${{s.sec}}</strong></td>
      <td class="num">${{s.pile_pm ? SYM + fmt(s.pile_pm) : '-'}}</td>
      <td class="num">${{s.drv_pm ? SYM + fmt(s.drv_pm) : '-'}}</td>
      <td class="num"><strong>${{s.comb_pm ? SYM + fmt(s.comb_pm) : '-'}}</strong></td>
      <td class="num">${{s.avg_len ? fmt(s.avg_len, 1) : '-'}}</td>
      <td class="num">${{fmt(s.pile_roots, 0)}}</td>
      <td class="num">${{fmt(s.pile_m, 1)}}</td>
      <td class="num">${{s.projects}}</td>
    </tr>`).join('') + `</tbody></table>`;
}}

function renderAllCharts() {{
  renderMonthlyChart();
  renderProjRankChart();
  renderProjTrendChart();
  renderSpecMainChart();
}}

renderKPIs();
renderProjectCards();
renderProjDetailTable();
renderProjTable();
renderSectionTable();
applyTheme();
</script>
</body>
</html>
"""
    html_out.write_text(html, encoding="utf-8")


def main():
    args = parse_args()
    if args.input_file:
        input_file = Path(args.input_file).expanduser().resolve()
    else:
        latest = find_latest_summary_file()
        if latest is None:
            raise FileNotFoundError(f"未找到输入文件: {DEFAULT_INPUT_FILE}")
        input_file = latest.resolve()

    if not input_file.exists():
        raise FileNotFoundError(f"未找到输入文件: {input_file}")

    output_file, excel_out = build_output_path(input_file, args.output_file)
    print(f"读取文件: {input_file}")
    source_df = load_source_data(input_file, args.sheet_name)
    analysis_df, stats, currency = prepare_analysis_data(source_df)
    if analysis_df.empty:
        raise ValueError("清洗后没有可用于分析的桩数据")

    pile_spec = summarize_by_spec(analysis_df, "桩材")
    driving_spec = summarize_by_spec(analysis_df, "打桩费")
    pile_sec = summarize_by_section(analysis_df, "桩材")
    driving_sec = summarize_by_section(analysis_df, "打桩费")
    proj_df = summarize_by_project(analysis_df)
    monthly_df = summarize_monthly(analysis_df)

    payload = build_payload(
        analysis_df, stats, pile_spec, driving_spec, pile_sec, driving_sec, proj_df, monthly_df, currency, input_file.name
    )
    render_modern_html(payload, output_file)

    # 自动同步最新 HTML 到共享盘成本统计工作台 html/ 入口目录
    portal_html_dir = Path("/Volumes/PC-SunYongtao/成本统计工作台/html")
    if portal_html_dir.is_dir():
        try:
            shutil.copy2(output_file, portal_html_dir / output_file.name)
            print(f"已同步 HTML 到看板目录: {portal_html_dir / output_file.name}")
        except Exception as e:
            print(f"同步 HTML 到看板目录失败: {e}")

    with pd.ExcelWriter(excel_out, engine="openpyxl") as writer:
        proj_df.to_excel(writer, sheet_name="项目桩成本汇总", index=False)
        monthly_df.to_excel(writer, sheet_name="整体月度趋势", index=False)
        pile_sec.to_excel(writer, sheet_name="桩材截面汇总", index=False)
        driving_sec.to_excel(writer, sheet_name="打桩费截面汇总", index=False)
        pile_spec.to_excel(writer, sheet_name="桩材规格汇总", index=False)
        driving_spec.to_excel(writer, sheet_name="打桩费规格汇总", index=False)
        analysis_df.to_excel(writer, sheet_name="明细数据", index=False)
        if apply_common_excel_layout is not None:
            wb = writer.book
            for sname in wb.sheetnames:
                try:
                    apply_common_excel_layout(wb[sname], numeric_start_col=1)
                except Exception:
                    pass

    print(f"\n处理完成")
    print(f"输出 HTML : {output_file}")
    print(f"输出 Excel: {excel_out}")
    print(f"纳入分析: {stats['最终分析行数']} 行 | 覆盖项目: {len(proj_df)} 个 | 截面: {stats['截面规格数']} 种 | 综合每米均价: {payload['meta']['g_comb_pm']} {currency}/m")


if __name__ == "__main__":
    main()
