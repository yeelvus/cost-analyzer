#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
from datetime import date, datetime, timedelta
from html import escape
import json
import math
import re
import sys
from pathlib import Path
from typing import Any
from urllib.parse import quote
from urllib.request import Request, urlopen

import numpy as np
import pandas as pd


SCRIPT_DIR = Path(__file__).resolve().parent
_PKG = SCRIPT_DIR.parent
_CODE = _PKG.parent
for _p in (str(_PKG), str(_CODE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

try:
    from _采购路径 import ANALYSIS_DIR, SUM_DIR

    SUMMARY_INPUT_ROOT = SUM_DIR
    ANALYSIS_OUTPUT_ROOT = ANALYSIS_DIR
except Exception:
    _PROJECT_ROOT = Path.home() / "Desktop" / "邯郸中材" / "01成本统计"
    _DATA_ROOT = _PROJECT_ROOT / "9_采购台账📦"
    SUMMARY_INPUT_ROOT = _DATA_ROOT / "E_采购部采购台账_sum"
    ANALYSIS_OUTPUT_ROOT = _PROJECT_ROOT / "0_html" / "采购数据分析"

INPUT_GLOB = "*std_sum*.xlsx"
DEFAULT_INPUT_FILE = Path(
    "/Users/wyattsun/Desktop/邯郸中材/01成本统计/03_Sum/09_采购台账/"
    "采购部采购台账_固化汇总.xlsx"
)
DEFAULT_SHEET_NAME = "合并数据"
OUTPUT_EXCEL_SUFFIX = "_钢筋价格趋势分析"
OUTPUT_HTML_SUFFIX = "_钢筋价格趋势分析"

STEEL_TOOL_EXCLUDE = (
    "运费", "搬运", "人工", "施工", "加工", "切割", "焊接",
    "扳手", "扎钩", "钢筋棚", "钢筋剪", "钢筋钩",
)

DIA_PATTERN = re.compile(r"[Φφ]\s*(\d+(?:\.\d+)?)")
MESH_CANON_PATTERN = re.compile(
    r"[Φφ]?(\d+(?:\.\d+)?)\s*@\s*(\d{2,3})\s*[xX]\s*(\d{2,3})(?:\s*-\s*(\d+(?:\.\d+)?)\s*[xX]\s*(\d+(?:\.\d+)?)\s*m)?",
    re.IGNORECASE,
)
MESH_RAW_PATTERN = re.compile(
    r"(\d+(?:\.\d+)?)\s*(?:mm|毫米)?\s*[xX×*＊]\s*(\d+(?:\.\d+)?)\s*(?:cm|厘米|mm|毫米)?\s*[xX×*＊]\s*(\d+(?:\.\d+)?)\s*(?:cm|厘米|mm|毫米)?\s*[xX×*＊]\s*(\d+(?:\.\d+)?)\s*[xX×*＊]\s*(\d+(?:\.\d+)?)\s*(?:m|米)?",
    re.IGNORECASE,
)

_EASTMONEY_SECIDS: dict[str, str] = {
    "螺纹钢主力": "113.RBM",
    "热卷主力": "113.HCM",
    "铁矿石主力": "114.IM",
}


def normalize_col_name(name: str) -> str:
    s = str(name).strip().lower()
    s = s.replace("（", "(").replace("）", ")")
    return re.sub(r"[\s_\-]+", "", s)


def is_blank(val: object) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and math.isnan(val):
        return True
    return str(val).strip().lower() in {"", "nan", "none", "null"}


def find_column(columns: list[str], aliases: list[str]) -> str | None:
    norm_map = {normalize_col_name(c): c for c in columns}
    for alias in aliases:
        key = normalize_col_name(alias)
        if key in norm_map:
            return norm_map[key]
    for col in columns:
        col_key = normalize_col_name(col)
        for alias in aliases:
            alias_key = normalize_col_name(alias)
            if alias_key and alias_key in col_key:
                return col
    return None


def normalize_unit(val: object) -> str:
    if is_blank(val):
        return ""
    return str(val).strip().lower().replace(" ", "")


def is_kg_unit(val: object) -> bool:
    return normalize_unit(val) in {"kg", "kgs", "公斤", "千克", "kg.", "kg/"}


def month_text(year_val: object, month_val: object) -> str | None:
    try:
        y = int(float(str(year_val).strip()))
        m = int(float(str(month_val).strip()))
        if 2000 <= y <= 2100 and 1 <= m <= 12:
            return f"{y}-{m:02d}"
    except Exception:
        pass
    return None


def parse_year_month_text(val: object) -> str | None:
    if is_blank(val):
        return None
    txt = str(val).strip()
    m = re.search(r"((?:19|20)\d{2})\D{0,2}(1[0-2]|0?[1-9])(?!\d)", txt)
    if m:
        return f"{int(m.group(1))}-{int(m.group(2)):02d}"
    m2 = re.fullmatch(r"((?:19|20)\d{2})(1[0-2]|0[1-9])", re.sub(r"\D", "", txt))
    if m2:
        return f"{int(m2.group(1))}-{int(m2.group(2)):02d}"
    return None


def detect_material(item_name: object) -> str | None:
    if is_blank(item_name):
        return None
    txt = str(item_name).strip()
    if not txt or any(k in txt for k in STEEL_TOOL_EXCLUDE):
        return None
    if "网片" in txt:
        return "钢筋网片"
    if "螺纹钢" in txt:
        return "螺纹钢"
    if "钢筋" in txt:
        return "钢筋"
    return None


def detect_material_from_class(material_class: object, item_name: object) -> str | None:
    item_type = detect_material(item_name)
    class_type = None
    if not is_blank(material_class):
        cls = str(material_class).strip()
        if "网片" in cls:
            class_type = "钢筋网片"
        elif "螺纹钢" in cls:
            class_type = "螺纹钢"
        elif "钢筋" in cls or "钢材" in cls:
            class_type = "钢筋"
    rank = {"钢筋": 1, "螺纹钢": 2, "钢筋网片": 3}
    candidates = [t for t in (item_type, class_type) if t is not None]
    if not candidates:
        return None
    return max(candidates, key=lambda t: rank.get(t, 0))


def fmt_num(v: float) -> str:
    r = round(v)
    if math.isclose(v, r, abs_tol=1e-9):
        return str(int(r))
    return f"{v:.6f}".rstrip("0").rstrip(".")


def canonical_diameter(spec: object) -> str | None:
    if is_blank(spec):
        return None
    m = DIA_PATTERN.search(str(spec))
    if not m:
        return None
    d = float(m.group(1))
    if d <= 0 or d > 100:
        return None
    return f"Φ{fmt_num(d)}"


def canonical_mesh_spec(spec: object) -> str | None:
    if is_blank(spec):
        return None
    txt = str(spec).strip().replace("×", "x").replace("＊", "x").replace("*", "x")
    m = MESH_CANON_PATTERN.search(txt)
    if m:
        dia, s1, s2 = float(m.group(1)), int(m.group(2)), int(m.group(3))
        if m.group(4) and m.group(5):
            return f"Φ{fmt_num(dia)}@{s1}x{s2}-{fmt_num(float(m.group(4)))}x{fmt_num(float(m.group(5)))}m"
        return f"Φ{fmt_num(dia)}@{s1}x{s2}"
    m2 = MESH_RAW_PATTERN.search(txt)
    if m2:
        dia, p1, p2, w, h = (float(m2.group(i)) for i in range(1, 6))
        p1_mm = int(round(p1 * 10 if p1 < 50 else p1))
        p2_mm = int(round(p2 * 10 if p2 < 50 else p2))
        return f"Φ{fmt_num(dia)}@{p1_mm}x{p2_mm}-{fmt_num(w)}x{fmt_num(h)}m"
    return canonical_diameter(txt)


def outlier_filter_series(
    series: pd.Series,
    mag_factor: float = 10.0,
    iqr_k: float = 2.5,
    iqr_min_n: int = 10,
) -> pd.Series:
    s = pd.to_numeric(series, errors="coerce")
    valid = s.notna() & (s > 0)
    keep = valid.copy()
    if valid.sum() == 0:
        return keep
    vals = s[valid]
    n = int(vals.shape[0])
    median = float(vals.median())
    mag_low = median / mag_factor if median > 0 else 0
    mag_high = median * mag_factor if median > 0 else np.inf
    keep &= (s >= mag_low) & (s <= mag_high)
    if n >= iqr_min_n:
        q1, q3 = float(vals.quantile(0.25)), float(vals.quantile(0.75))
        iqr = q3 - q1
        keep &= (s >= q1 - iqr_k * iqr) & (s <= q3 + iqr_k * iqr)
    return keep.fillna(False)


def build_output_paths(input_file: Path, excel_suffix: str, html_suffix: str) -> tuple[Path, Path]:
    excel_dir = ANALYSIS_OUTPUT_ROOT / "Excel"
    html_dir = ANALYSIS_OUTPUT_ROOT / "HTML"
    excel_dir.mkdir(parents=True, exist_ok=True)
    html_dir.mkdir(parents=True, exist_ok=True)
    excel_path = excel_dir / f"{input_file.stem}{excel_suffix}{input_file.suffix}"
    html_path = html_dir / f"{input_file.stem}{html_suffix}.html"
    return excel_path, html_path


def extract_year_month_from_name(path: Path) -> tuple[int, int] | None:
    m = re.search(r"(?<!\d)((?:19|20)\d{2})年(0?[1-9]|1[0-2])月", path.stem)
    return (int(m.group(1)), int(m.group(2))) if m else None


def find_latest_summary_file() -> Path | None:
    if not SUMMARY_INPUT_ROOT.is_dir():
        return None
    candidates = [p for p in SUMMARY_INPUT_ROOT.glob(INPUT_GLOB) if p.is_file()]
    if not candidates:
        return None
    def sort_key(p: Path):
        ym = extract_year_month_from_name(p)
        return (1, ym[0], ym[1], p.stat().st_mtime) if ym else (0, 0, 0, p.stat().st_mtime)
    return max(candidates, key=sort_key)


def parse_args():
    parser = argparse.ArgumentParser(description="钢筋价格趋势与多项目对比分析看板（kg口径）")
    parser.add_argument("input_file", nargs="?", default="", help=f"输入 Excel；默认 {DEFAULT_INPUT_FILE}")
    parser.add_argument("--sheet", default=DEFAULT_SHEET_NAME, help="工作表名，默认 合并数据")
    parser.add_argument("--excel-suffix", default=OUTPUT_EXCEL_SUFFIX, help="输出 Excel 后缀")
    parser.add_argument("--html-suffix", default=OUTPUT_HTML_SUFFIX, help="输出 HTML 后缀")
    parser.add_argument("--outlier-mag-factor", type=float, default=10.0)
    parser.add_argument("--outlier-iqr-k", type=float, default=2.5)
    parser.add_argument("--outlier-iqr-min-n", type=int, default=10)
    parser.add_argument("--skip-online", action="store_true", help="跳过在线期货行情拉取")
    return parser.parse_args()


def weighted_avg(df: pd.DataFrame) -> float:
    qty = df["数量"].fillna(0).clip(lower=0)
    amt = df["不含税金额"].fillna(0).clip(lower=0)
    tot_q = float(qty.sum())
    tot_a = float(amt.sum())
    if tot_q > 0 and tot_a > 0:
        return tot_a / tot_q
    return float(df["单价"].mean()) if len(df) else 0.0


def fetch_online_steel_history(months_back: int = 24, timeout_sec: int = 8) -> tuple[dict[str, list[dict[str, Any]]], str | None]:
    end_date = date.today().strftime("%Y%m%d")
    start_date = (date.today() - timedelta(days=months_back * 31)).strftime("%Y%m%d")
    results: dict[str, list[dict[str, Any]]] = {}
    errors: list[str] = []
    for name, secid in _EASTMONEY_SECIDS.items():
        url = (
            f"https://push2his.eastmoney.com/api/qt/stock/kline/get"
            f"?secid={secid}&fields1=f1,f2,f3,f4,f5,f6&fields2=f51,f52,f53,f54,f55,f56,f57,f58"
            f"&klt=101&fqt=1&beg={start_date}&end={end_date}&lmt=600"
        )
        req = Request(url, headers={"Referer": "https://quote.eastmoney.com", "User-Agent": "Mozilla/5.0"})
        try:
            with urlopen(req, timeout=timeout_sec) as resp:
                data = json.loads(resp.read().decode("utf-8", errors="ignore"))
            klines = (data.get("data") or {}).get("klines") or []
            rows = []
            for k in klines:
                parts = k.split(",")
                if len(parts) >= 3:
                    try:
                        rows.append({"date": parts[0], "close": float(parts[2])})
                    except ValueError:
                        pass
            if rows:
                results[name] = rows
        except Exception as e:
            errors.append(f"{name}: {e}")
    return results, ("; ".join(errors) if errors and not results else None)


def fetch_online_steel_snapshot(timeout_sec: int = 6) -> tuple[list[dict[str, Any]], str | None]:
    symbols = {"nf_RB0": "螺纹钢主力", "nf_HC0": "热卷主力", "nf_I0": "铁矿石主力"}
    url = quote(f"https://hq.sinajs.cn/list={','.join(symbols.keys())}", safe=":/?&=,_")
    req = Request(url, headers={"Referer": "https://finance.sina.com.cn", "User-Agent": "Mozilla/5.0"})
    try:
        with urlopen(req, timeout=timeout_sec) as resp:
            text = resp.read().decode("gbk", errors="ignore")
    except Exception as e:
        return [], f"在线行情获取失败: {e}"

    rows = []
    capture_time = ""
    for code, payload in re.findall(r'var\s+hq_str_(\w+)="([^"]*)";', text):
        if code not in symbols:
            continue
        parts = [x.strip() for x in payload.split(",")]
        nums = []
        for p in parts[1:12]:
            try:
                nums.append(float(p))
            except Exception:
                pass
        if not nums:
            continue
        latest = nums[0]
        high = max(nums[:5]) if len(nums) >= 2 else latest
        low = min(nums[:5]) if len(nums) >= 2 else latest
        amp = ((high - low) / latest * 100) if latest else None
        chg = None
        if len(nums) >= 2 and nums[1] != 0:
            c = (latest - nums[1]) / nums[1] * 100
            if abs(c) <= 30:
                chg = round(c, 2)
        ts = [p for p in reversed(parts) if re.search(r"\d{2}:\d{2}", p)]
        if ts and not capture_time:
            capture_time = ts[0]
        rows.append({
            "name": parts[0] or symbols[code],
            "price": round(latest, 2),
            "amp": round(amp, 2) if amp is not None else None,
            "chg": chg,
            "time": capture_time,
        })
    return rows, (None if rows else "在线行情返回为空")


def build_analytics_payload(
    clean_df: pd.DataFrame,
    outlier_df: pd.DataFrame,
    summary: pd.DataFrame,
    overview: pd.DataFrame,
    proj_summary: pd.DataFrame,
    proj_monthly: pd.DataFrame,
    overall_monthly: pd.DataFrame,
    online_snap: list[dict[str, Any]],
    online_hist: dict[str, list[dict[str, Any]]],
    online_err: str | None,
    currency_label: str,
    input_name: str,
) -> dict[str, Any]:
    """打包结构化 JSON 给前端交互式 Plotly 看板使用（支持多项目/多材料/月份实时联动）。"""
    total_hit = len(clean_df) + len(outlier_df)
    clean_cnt = len(clean_df)
    outlier_cnt = len(outlier_df)
    total_qty_t = float(clean_df["数量"].fillna(0).sum()) / 1000.0
    total_amt_w = float(clean_df["不含税金额"].fillna(0).sum()) / 10000.0
    global_wavg = weighted_avg(clean_df)

    # 整体月度趋势（按全部 + 分材料类型）
    overall_by_mat: dict[str, list[dict[str, Any]]] = {}
    for mat_key in ["全部", "钢筋", "螺纹钢", "钢筋网片"]:
        sub = clean_df if mat_key == "全部" else clean_df[clean_df["材料类型"] == mat_key]
        if sub.empty:
            overall_by_mat[mat_key] = []
            continue
        rows = []
        for ym, g in sub.groupby("年-月", sort=True):
            rows.append({
                "ym": str(ym),
                "wavg": round(weighted_avg(g), 2),
                "avg": round(float(g["单价"].mean()), 2),
                "med": round(float(g["单价"].median()), 2),
                "min": round(float(g["单价"].min()), 2),
                "max": round(float(g["单价"].max()), 2),
                "qty_t": round(float(g["数量"].fillna(0).sum()) / 1000.0, 2),
                "amt_w": round(float(g["不含税金额"].fillna(0).sum()) / 10000.0, 2),
                "n": int(len(g)),
            })
        overall_by_mat[mat_key] = rows

    # 计算最新月与上月整体环比
    all_m = overall_by_mat.get("全部", [])
    latest_month = all_m[-1]["ym"] if all_m else "-"
    latest_wavg = all_m[-1]["wavg"] if all_m else 0.0
    prev_wavg = all_m[-2]["wavg"] if len(all_m) >= 2 else None
    mom_pct = round((latest_wavg - prev_wavg) / prev_wavg * 100, 2) if prev_wavg else None

    # 各项目汇总 + 单项目月度序列 + 单项目规格/供货商明细
    projects_list = []
    for _, r in proj_summary.iterrows():
        projects_list.append({
            "code": str(r["项目编码"]),
            "name": str(r["项目名称"]),
            "wavg": round(float(r["加权均价"]), 2),
            "avg": round(float(r["算术均价"]), 2),
            "min": round(float(r["最低单价"]), 2),
            "max": round(float(r["最高单价"]), 2),
            "qty_t": round(float(r["采购总量_吨"]), 2),
            "amt_w": round(float(r["不含税金额_万"]), 2),
            "n": int(r["样本数"]),
            "months": int(r["采购月数"]),
            "latest_month": str(r["最新月份"]),
            "diff_vs_global": round(float(r["加权均价"]) - global_wavg, 2),
        })

    proj_monthly_map: dict[str, list[dict[str, Any]]] = {}
    for proj_name, g in proj_monthly.groupby("项目名称", sort=False):
        proj_monthly_map[str(proj_name)] = [
            {
                "ym": str(row["年-月"]),
                "wavg": round(float(row["加权均价"]), 2),
                "avg": round(float(row["平均单价"]), 2),
                "min": round(float(row["最低单价"]), 2),
                "max": round(float(row["最高单价"]), 2),
                "qty_t": round(float(row["采购量_吨"]), 2),
                "n": int(row["样本数"]),
            }
            for _, row in g.sort_values("年-月").iterrows()
        ]

    # 每个项目的规格汇总 & 采购明细（限前 200 条最新记录以保持 HTML 轻量流畅）
    proj_specs_map: dict[str, list[dict[str, Any]]] = {}
    proj_records_map: dict[str, list[dict[str, Any]]] = {}
    for proj_name, g in clean_df.groupby("项目名称", sort=False):
        sp_rows = []
        for (mat, spec), sg in g.groupby(["材料类型", "规格组"], sort=True):
            sp_rows.append({
                "mat": str(mat),
                "spec": str(spec),
                "wavg": round(weighted_avg(sg), 2),
                "avg": round(float(sg["单价"].mean()), 2),
                "min": round(float(sg["单价"].min()), 2),
                "max": round(float(sg["单价"].max()), 2),
                "qty_t": round(float(sg["数量"].fillna(0).sum()) / 1000.0, 2),
                "n": int(len(sg)),
                "latest_ym": str(sg["年-月"].max()),
            })
        sp_rows.sort(key=lambda x: (x["mat"], -x["qty_t"], -x["n"]))
        proj_specs_map[str(proj_name)] = sp_rows

        rec_g = g.sort_values("年-月", ascending=False).head(150)
        proj_records_map[str(proj_name)] = [
            {
                "ym": str(r["年-月"]),
                "mat": str(r["材料类型"]),
                "spec": str(r["规格组"]),
                "item": str(r["物品名称"]),
                "price": round(float(r["单价"]), 2),
                "qty": round(float(r["数量"]), 1) if pd.notna(r["数量"]) else 0,
                "amt": round(float(r["不含税金额"]), 0) if pd.notna(r["不含税金额"]) else 0,
                "supplier": str(r["供货商名称"]) if not is_blank(r["供货商名称"]) else "-",
            }
            for _, r in rec_g.iterrows()
        ]

    # 按材料 × 规格月度序列
    spec_series: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for mat in ["钢筋", "螺纹钢", "钢筋网片"]:
        part = summary[summary["材料类型"] == mat]
        spec_series[mat] = {}
        for spec, sg in part.groupby("规格组", sort=True):
            spec_series[mat][str(spec)] = [
                {
                    "ym": str(r["年-月"]),
                    "wavg": round(float(r["加权均价"]), 2),
                    "avg": round(float(r["平均单价"]), 2),
                    "n": int(r["样本数"]),
                    "qty_t": round(float(r["采购量_吨"]), 2),
                }
                for _, r in sg.sort_values("年-月").iterrows()
            ]

    # 最新规格报价表
    latest_specs = []
    for (mat, spec), part in summary.groupby(["材料类型", "规格组"], sort=False):
        d = part.sort_values("年-月")
        last = d.iloc[-1]
        prev = d.iloc[-2] if len(d) >= 2 else None
        l_avg = float(last["加权均价"])
        p_avg = float(prev["加权均价"]) if prev is not None else None
        diff = round(l_avg - p_avg, 2) if p_avg is not None else None
        pct = round((diff / p_avg * 100), 2) if (diff is not None and p_avg) else None
        latest_specs.append({
            "mat": str(mat),
            "spec": str(spec),
            "ym": str(last["年-月"]),
            "latest": round(l_avg, 2),
            "prev": round(p_avg, 2) if p_avg is not None else None,
            "diff": diff,
            "pct": pct,
            "n": int(last["样本数"]),
            "total_n": int(d["样本数"].sum()),
            "qty_t": round(float(d["采购量_吨"].sum()), 2),
        })
    latest_specs.sort(key=lambda x: (x["mat"], -x["qty_t"], -x["total_n"]))

    return {
        "meta": {
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "input_name": input_name,
            "currency": currency_label,
            "latest_month": latest_month,
            "latest_wavg": latest_wavg,
            "mom_pct": mom_pct,
            "global_wavg": round(global_wavg, 2),
            "total_qty_t": round(total_qty_t, 1),
            "total_amt_w": round(total_amt_w, 1),
            "project_count": len(projects_list),
            "clean_count": clean_cnt,
            "outlier_count": outlier_cnt,
            "outlier_ratio": round(outlier_cnt / total_hit * 100, 1) if total_hit else 0.0,
            "spec_count": int(clean_df[["材料类型", "规格组"]].drop_duplicates().shape[0]) if clean_cnt else 0,
        },
        "overall_by_mat": overall_by_mat,
        "projects": projects_list,
        "proj_monthly": proj_monthly_map,
        "proj_specs": proj_specs_map,
        "proj_records": proj_records_map,
        "spec_series": spec_series,
        "latest_specs": latest_specs,
        "online": {
            "snapshot": online_snap,
            "history": online_hist,
            "error": online_err or "",
        },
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
  <title>钢筋价格趋势与多项目对比分析看板</title>
  <script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
  <style>
    :root {{
      --bg: #f1f5f9;
      --panel: #ffffff;
      --panel2: #f8fafc;
      --border: #e2e8f0;
      --text: #0f172a;
      --muted: #64748b;
      --brand: #0284c7;
      --brand-soft: rgba(2,132,199,.10);
      --teal: #0d9488;
      --up: #dc2626;
      --down: #059669;
      --amber: #d97706;
      --shadow: 0 6px 20px rgba(15, 23, 42, 0.06);
    }}
    body.dark {{
      --bg: #0b1120;
      --panel: #111827;
      --panel2: #1e293b;
      --border: #263348;
      --text: #e2e8f0;
      --muted: #94a3b8;
      --brand: #38bdf8;
      --brand-soft: rgba(56,189,248,.14);
      --teal: #2dd4bf;
      --up: #f87171;
      --down: #34d399;
      --amber: #fbbf24;
      --shadow: 0 8px 24px rgba(0, 0, 0, 0.35);
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif;
      background: var(--bg);
      color: var(--text);
      font-size: 13px;
      line-height: 1.5;
    }}
    .wrap {{ max-width: 1480px; margin: 0 auto; padding: 20px 20px 44px; }}
    .hero {{
      background: linear-gradient(125deg, #0f172a 0%, #0f766e 52%, #0369a1 100%);
      color: #fff;
      border-radius: 18px;
      padding: 24px 28px;
      box-shadow: 0 14px 32px rgba(15, 23, 42, 0.22);
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 16px;
      flex-wrap: wrap;
    }}
    .hero h1 {{ margin: 0; font-size: 24px; letter-spacing: .3px; display: flex; align-items: center; gap: 10px; }}
    .hero .sub {{ margin: 8px 0 0; opacity: .88; font-size: 13px; }}
    .hero-actions {{ display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }}
    .btn {{
      background: var(--panel2); color: var(--text); border: 1px solid var(--border);
      padding: 7px 13px; border-radius: 9px; cursor: pointer; font-size: 12px; font-weight: 600; transition: .15s;
    }}
    .btn:hover {{ border-color: var(--brand); color: var(--brand); }}
    .btn.hero-btn {{ background: rgba(255,255,255,.14); color: #fff; border-color: rgba(255,255,255,.28); backdrop-filter: blur(6px); }}
    .btn.hero-btn:hover {{ background: rgba(255,255,255,.24); }}
    .kpis {{
      margin-top: 16px;
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(195px, 1fr));
      gap: 12px;
    }}
    .kpi {{
      background: var(--panel); border: 1px solid var(--border); border-radius: 14px;
      padding: 15px 18px; box-shadow: var(--shadow); position: relative; overflow: hidden;
    }}
    .kpi::before {{
      content: ""; position: absolute; top: 0; left: 0; right: 0; height: 3px;
      background: linear-gradient(90deg, var(--brand), var(--teal));
    }}
    .kpi .lbl {{ color: var(--muted); font-size: 12px; font-weight: 500; }}
    .kpi .val {{ margin-top: 6px; font-size: 26px; font-weight: 800; letter-spacing: -0.5px; }}
    .kpi .sub {{ margin-top: 4px; font-size: 11px; color: var(--muted); }}
    .up {{ color: var(--up); font-weight: 700; }}
    .down {{ color: var(--down); font-weight: 700; }}
    .panel {{
      margin-top: 16px;
      background: var(--panel); border: 1px solid var(--border); border-radius: 16px;
      padding: 18px 20px; box-shadow: var(--shadow);
    }}
    .panel-head {{
      display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-wrap: wrap;
      margin-bottom: 12px;
    }}
    .panel-head h2 {{ margin: 0; font-size: 16px; font-weight: 700; display: flex; align-items: center; gap: 8px; }}
    .panel-sub {{ color: var(--muted); font-size: 12px; margin-top: 2px; }}
    .pills {{ display: flex; flex-wrap: wrap; gap: 7px; }}
    .pill {{
      background: var(--panel2); color: var(--muted); border: 1px solid var(--border);
      padding: 6px 13px; border-radius: 99px; cursor: pointer; font-size: 12px; font-weight: 600; transition: .15s;
    }}
    .pill:hover {{ border-color: var(--brand); color: var(--brand); }}
    .pill.active {{ background: var(--brand); color: #fff; border-color: var(--brand); }}
    .grid-2 {{ display: grid; grid-template-columns: 1.15fr 1fr; gap: 16px; }}
    @media (max-width: 1080px) {{ .grid-2 {{ grid-template-columns: 1fr; }} }}
    .proj-cards {{
      display: grid; grid-template-columns: repeat(auto-fill, minmax(185px, 1fr)); gap: 9px;
      max-height: 290px; overflow-y: auto; padding: 2px; margin-bottom: 14px;
    }}
    .pcard {{
      background: var(--panel2); border: 1px solid var(--border); border-radius: 10px;
      padding: 10px 12px; cursor: pointer; transition: .15s;
    }}
    .pcard:hover {{ border-color: var(--brand); transform: translateY(-1px); }}
    .pcard.active {{ background: var(--brand-soft); border-color: var(--brand); box-shadow: 0 0 0 1px var(--brand); }}
    .pcard .pname {{ font-weight: 700; font-size: 13px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
    .pcard .pprice {{ font-size: 18px; font-weight: 800; color: var(--brand); margin-top: 3px; }}
    .pcard .pmeta {{ font-size: 11px; color: var(--muted); margin-top: 2px; display: flex; justify-content: space-between; }}
    input.search {{
      background: var(--panel2); color: var(--text); border: 1px solid var(--border);
      padding: 7px 12px; border-radius: 9px; font-size: 12px; min-width: 220px;
    }}
    input.search:focus {{ outline: none; border-color: var(--brand); }}
    .tbl-wrap {{ overflow: auto; max-height: 400px; border: 1px solid var(--border); border-radius: 10px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
    th, td {{ padding: 9px 11px; border-bottom: 1px solid var(--border); text-align: left; white-space: nowrap; }}
    th {{ background: var(--panel2); color: var(--muted); position: sticky; top: 0; z-index: 2; font-weight: 700; cursor: pointer; user-select: none; }}
    th:hover {{ color: var(--brand); }}
    tbody tr:hover {{ background: var(--brand-soft); }}
    .num {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; text-align: right; }}
    .tag {{ display: inline-block; padding: 2px 8px; border-radius: 99px; font-size: 11px; font-weight: 700; }}
    .tag.up {{ background: rgba(220,38,38,.12); color: var(--up); }}
    .tag.down {{ background: rgba(5,150,105,.12); color: var(--down); }}
    .tag.flat {{ background: rgba(100,116,139,.14); color: var(--muted); }}
    .online-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 10px; margin-bottom: 10px; }}
    .online-chip {{ background: var(--panel2); border: 1px solid var(--border); border-radius: 11px; padding: 12px 14px; }}
    .online-chip .price {{ font-size: 22px; font-weight: 800; margin-top: 4px; }}
    .chart-box {{ width: 100%; min-height: 360px; }}
  </style>
</head>
<body>
<div class="wrap">
  <section class="hero">
    <div>
      <h1>📊 钢筋采购价格趋势与多项目对比看板</h1>
      <div class="sub">数据源：{escape(m["input_name"])} · 统计口径：kg 单位加权均价（{cur}/kg），已自动过滤数量级及 IQR 离散值 · 生成于 {escape(m["generated_at"])}</div>
    </div>
    <div class="hero-actions">
      <button class="btn hero-btn" id="btn-theme" onclick="toggleTheme()">🌙 夜间模式</button>
    </div>
  </section>

  <section class="kpis" id="kpi-grid"></section>

  <!-- 1. 整体价格与采购量月度趋势 -->
  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>📈 整体钢筋价格月度趋势（加权均价 / 算术均价 / 价格区间 / 月采购量）</h2>
        <div class="panel-sub">双轴联动：蓝色实线为重量加权均价（总金额 ÷ 总重量），虚线为算术均价，浅色阴影为当月最高/最低价区间，柱状图为月采购吨数</div>
      </div>
      <div class="pills" id="overall-mat-pills">
        <button class="pill active" onclick="selectOverallMat('全部', this)">全部钢筋类</button>
        <button class="pill" onclick="selectOverallMat('钢筋', this)">钢筋</button>
        <button class="pill" onclick="selectOverallMat('螺纹钢', this)">螺纹钢</button>
        <button class="pill" onclick="selectOverallMat('钢筋网片', this)">钢筋网片</button>
      </div>
    </div>
    <div id="chart-overall" class="chart-box" style="min-height:420px"></div>
  </section>

  <!-- 2. 各项目钢筋价格对比 + 单项目交互下钻 -->
  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>🏗️ 各项目钢筋价格全景对比与单项目月度趋势下钻</h2>
        <div class="panel-sub">左侧为各项目加权均价排行（虚线为全库均价基准）；下方点击任意项目卡片，右侧实时对比该项目月度走势 vs 全库均价</div>
      </div>
      <input class="search" id="proj-search" placeholder="🔍 搜索项目名称或编码..." oninput="renderProjectCards()" />
    </div>
    <div class="proj-cards" id="proj-cards"></div>
    <div class="grid-2">
      <div>
        <div id="chart-proj-rank" class="chart-box" style="min-height:430px"></div>
      </div>
      <div>
        <div id="chart-proj-trend" class="chart-box" style="min-height:430px"></div>
      </div>
    </div>
    <div style="margin-top:14px">
      <div class="panel-head" style="margin-bottom:8px">
        <h2 style="font-size:14px" id="proj-detail-title">当前选中项目规格与采购明细</h2>
        <div class="pills" id="proj-sub-tabs">
          <button class="pill active" onclick="switchProjDetail('specs', this)">按规格汇总</button>
          <button class="pill" onclick="switchProjDetail('records', this)">最近采购明细</button>
        </div>
      </div>
      <div class="tbl-wrap" id="proj-detail-table"></div>
    </div>
  </section>

  <!-- 3. 按材料 × 规格月度价格趋势 -->
  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>🔩 按规格月度价格趋势（可点击图例单独显隐某规格）</h2>
        <div class="panel-sub">基于各规格月度加权均价绘制，支持切换 钢筋 / 螺纹钢 / 钢筋网片</div>
      </div>
      <div class="pills" id="spec-mat-pills">
        <button class="pill active" onclick="selectSpecMat('钢筋', this)">钢筋</button>
        <button class="pill" onclick="selectSpecMat('螺纹钢', this)">螺纹钢</button>
        <button class="pill" onclick="selectSpecMat('钢筋网片', this)">钢筋网片</button>
      </div>
    </div>
    <div id="chart-spec" class="chart-box" style="min-height:420px"></div>
  </section>

  <!-- 4. 全库项目汇总表 & 最新规格报价表 -->
  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>📋 全库项目钢筋采购均价总表（点击表头可排序，点击行可联动上方项目趋势）</h2>
      </div>
      <input class="search" id="tbl-proj-search" placeholder="🔍 过滤项目表..." oninput="renderProjSummaryTable()" />
    </div>
    <div class="tbl-wrap" id="tbl-proj-summary"></div>
  </section>

  <section class="panel">
    <div class="panel-head">
      <div>
        <h2>🏷️ 各规格最新采购报价与环比变动</h2>
      </div>
      <input class="search" id="tbl-spec-search" placeholder="🔍 过滤材料或规格（如 Φ12）..." oninput="renderLatestSpecTable()" />
    </div>
    <div class="tbl-wrap" id="tbl-latest-spec"></div>
  </section>

  <!-- 5. 在线钢材期货参考行情 -->
  <section class="panel" id="online-panel">
    <div class="panel-head">
      <div>
        <h2>🌐 国内钢材期货主力行情参考（人民币 元/吨）</h2>
        <div class="panel-sub" id="online-sub">来源：新浪财经 / 东方财富（供宏观走势参考）</div>
      </div>
    </div>
    <div class="online-grid" id="online-cards"></div>
    <div id="chart-online" class="chart-box" style="min-height:340px"></div>
  </section>
</div>

<script>
const D = {data_json};
const CUR = D.meta.currency || 'THB';
const SYM = CUR === 'THB' ? '฿' : '¥';
let state = {{
  dark: localStorage.getItem('rebar_theme') === 'dark',
  overallMat: '全部',
  specMat: '钢筋',
  selectedProj: D.projects.length ? D.projects[0].name : '',
  projDetailTab: 'specs',
  projSortKey: 'qty_t',
  projSortAsc: false,
}};

function fmt(n, dec=2) {{
  if (n === null || n === undefined || Number.isNaN(n)) return '-';
  return Number(n).toLocaleString('zh-CN', {{ minimumFractionDigits: dec, maximumFractionDigits: dec }});
}}

function plotlyTheme() {{
  return state.dark ? {{
    paper_bgcolor: '#111827', plot_bgcolor: '#111827',
    font: {{ color: '#e2e8f0', family: 'PingFang SC, Microsoft YaHei, sans-serif' }},
    gridcolor: '#1f2937',
  }} : {{
    paper_bgcolor: '#ffffff', plot_bgcolor: '#ffffff',
    font: {{ color: '#0f172a', family: 'PingFang SC, Microsoft YaHei, sans-serif' }},
    gridcolor: '#e2e8f0',
  }};
}}

function applyTheme() {{
  document.body.classList.toggle('dark', state.dark);
  document.getElementById('btn-theme').textContent = state.dark ? '☀️ 日间模式' : '🌙 夜间模式';
  renderAllCharts();
}}
function toggleTheme() {{
  state.dark = !state.dark;
  localStorage.setItem('rebar_theme', state.dark ? 'dark' : 'light');
  applyTheme();
}}

function renderKPIs() {{
  const m = D.meta;
  const momHtml = m.mom_pct === null ? '首月数据' :
    `<span class="${{m.mom_pct > 0 ? 'up' : (m.mom_pct < 0 ? 'down' : '')}}">较上月 ${{m.mom_pct > 0 ? '+' : ''}}${{m.mom_pct}}%</span>`;
  const cards = [
    ['最新月加权均价', `${{SYM}}${{fmt(m.latest_wavg)}}/kg`, `最新月份 ${{m.latest_month}} · ${{momHtml}}`],
    ['全周期加权均价', `${{SYM}}${{fmt(m.global_wavg)}}/kg`, `覆盖 ${{m.spec_count}} 个标准规格`],
    ['累计采购总重量', `${{fmt(m.total_qty_t, 1)}} 吨`, `有效清洗记录 ${{m.clean_count.toLocaleString()}} 条`],
    ['累计不含税金额', `${{SYM}}${{fmt(m.total_amt_w, 1)}} 万`, `货币口径：${{CUR}}`],
    ['涉及工程项目数', `${{m.project_count}} 个`, `支持下方卡片一键切换对比`],
    ['数据清洗质量', `${{(100 - m.outlier_ratio).toFixed(1)}}%`, `过滤离散异常 ${{m.outlier_count}} 条 (${{m.outlier_ratio}}%)`],
  ];
  document.getElementById('kpi-grid').innerHTML = cards.map(([l, v, s]) =>
    `<div class="kpi"><div class="lbl">${{l}}</div><div class="val">${{v}}</div><div class="sub">${{s}}</div></div>`
  ).join('');
}}

function selectOverallMat(mat, btn) {{
  state.overallMat = mat;
  document.querySelectorAll('#overall-mat-pills .pill').forEach(b => b.classList.remove('active'));
  if (btn) btn.classList.add('active');
  renderOverallChart();
}}

function renderOverallChart() {{
  const rows = D.overall_by_mat[state.overallMat] || [];
  const t = plotlyTheme();
  if (!rows.length) {{
    document.getElementById('chart-overall').innerHTML = '<p style="color:var(--muted);padding:20px">暂无该类别数据</p>';
    return;
  }}
  const x = rows.map(r => r.ym);
  const traces = [
    {{
      x, y: rows.map(r => r.qty_t), type: 'bar', name: '月采购量(吨)', yaxis: 'y2',
      marker: {{ color: state.dark ? 'rgba(56,189,248,0.22)' : 'rgba(2,132,199,0.16)' }},
      hovertemplate: '采购量: %{{y:,.1f}} 吨<extra></extra>',
    }},
    {{
      x: [...x, ...[...x].reverse()],
      y: [...rows.map(r => r.max), ...[...rows.map(r => r.min)].reverse()],
      fill: 'toself', type: 'scatter', mode: 'lines', line: {{ color: 'transparent' }},
      fillcolor: state.dark ? 'rgba(45,212,191,0.10)' : 'rgba(13,148,136,0.09)',
      name: '当月最高~最低区间', hoverinfo: 'skip',
    }},
    {{
      x, y: rows.map(r => r.wavg), type: 'scatter', mode: 'lines+markers', name: '加权均价',
      line: {{ color: '#0284c7', width: 3 }}, marker: {{ size: 7 }},
      customdata: rows.map(r => [r.n, r.min, r.max]),
      hovertemplate: `加权均价: ${{SYM}}%{{y:.2f}}/kg<br>区间: ${{SYM}}%{{customdata[1]:.2f}} ~ ${{SYM}}%{{customdata[2]:.2f}}<br>样本数: %{{customdata[0]}}<extra></extra>`,
    }},
    {{
      x, y: rows.map(r => r.avg), type: 'scatter', mode: 'lines', name: '算术均价',
      line: {{ color: '#f59e0b', width: 2, dash: 'dot' }},
      hovertemplate: `算术均价: ${{SYM}}%{{y:.2f}}/kg<extra></extra>`,
    }},
  ];
  Plotly.newPlot('chart-overall', traces, {{
    paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    margin: {{ l: 55, r: 58, t: 35, b: 45 }}, hovermode: 'x unified',
    legend: {{ orientation: 'h', y: 1.08, x: 0 }},
    xaxis: {{ gridcolor: t.gridcolor }},
    yaxis: {{ title: `单价 (${{CUR}}/kg)`, gridcolor: t.gridcolor }},
    yaxis2: {{ title: '采购量 (吨)', overlaying: 'y', side: 'right', showgrid: false }},
  }}, {{ responsive: true, displaylogo: false }});
}}

function renderProjectCards() {{
  const kw = (document.getElementById('proj-search')?.value || '').trim().toLowerCase();
  const list = D.projects.filter(p => !kw || p.name.toLowerCase().includes(kw) || p.code.toLowerCase().includes(kw));
  document.getElementById('proj-cards').innerHTML = list.map(p => {{
    const diff = p.diff_vs_global;
    const diffHtml = `<span class="${{diff > 0 ? 'up' : 'down'}}">${{diff > 0 ? '+' : ''}}${{diff.toFixed(2)}}</span>`;
    return `<div class="pcard ${{state.selectedProj === p.name ? 'active' : ''}}" onclick="selectProject('${{p.name.replace(/'/g, "\\\\'")}}')">
      <div class="pname" title="${{p.name}}">${{p.name}}</div>
      <div class="pprice">${{SYM}}${{fmt(p.wavg)}} <span style="font-size:11px;font-weight:500;color:var(--muted)">/kg</span></div>
      <div class="pmeta"><span>${{fmt(p.qty_t, 0)}}吨 · ${{p.n}}笔</span><span>较均价 ${{diffHtml}}</span></div>
    </div>`;
  }}).join('');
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
  const top = [...D.projects].sort((a, b) => a.wavg - b.wavg);
  const colors = top.map(p => p.name === state.selectedProj ? '#f59e0b' : (p.wavg > D.meta.global_wavg ? '#ef4444' : '#0d9488'));
  const trace = {{
    y: top.map(p => p.name),
    x: top.map(p => p.wavg),
    type: 'bar', orientation: 'h',
    marker: {{ color: colors }},
    text: top.map(p => `${{SYM}}${{p.wavg.toFixed(2)}} (${{fmt(p.qty_t, 0)}}t)`),
    textposition: 'outside',
    hovertemplate: `%{{y}}<br>加权均价: ${{SYM}}%{{x:.2f}}/kg<extra></extra>`,
  }};
  Plotly.newPlot('chart-proj-rank', [trace], {{
    title: {{ text: '各项目钢筋加权均价对比（橙=当前选中，红=高于全库均价，绿=低于均价）', font: {{ size: 13 }} }},
    paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    height: Math.max(430, top.length * 22 + 90),
    margin: {{ l: 135, r: 95, t: 45, b: 40 }},
    xaxis: {{ title: `加权均价 (${{CUR}}/kg)`, gridcolor: t.gridcolor }},
    yaxis: {{ automargin: true }},
    shapes: [{{
      type: 'line', x0: D.meta.global_wavg, x1: D.meta.global_wavg, y0: -0.5, y1: top.length - 0.5,
      line: {{ color: '#38bdf8', width: 2, dash: 'dash' }},
    }}],
    annotations: [{{
      x: D.meta.global_wavg, y: top.length - 0.4, text: `全库均价 ${{SYM}}${{D.meta.global_wavg}}`,
      showarrow: false, font: {{ color: '#38bdf8', size: 11 }}, yshift: 10,
    }}],
  }}, {{ responsive: true, displaylogo: false }});

  document.getElementById('chart-proj-rank').on('plotly_click', ev => {{
    if (ev.points && ev.points[0]) selectProject(ev.points[0].y);
  }});
}}

function renderProjTrendChart() {{
  const t = plotlyTheme();
  const pname = state.selectedProj;
  const pRows = D.proj_monthly[pname] || [];
  const gRows = D.overall_by_mat['全部'] || [];
  const gMap = Object.fromEntries(gRows.map(r => [r.ym, r.wavg]));
  const x = pRows.map(r => r.ym);
  const traces = [
    {{
      x, y: pRows.map(r => r.qty_t), type: 'bar', name: '本项目采购量(吨)', yaxis: 'y2',
      marker: {{ color: 'rgba(245,158,11,0.22)' }},
      hovertemplate: '采购量: %{{y:,.1f}} 吨<extra></extra>',
    }},
    {{
      x, y: pRows.map(r => r.wavg), type: 'scatter', mode: 'lines+markers', name: `${{pname}} 加权均价`,
      line: {{ color: '#f59e0b', width: 3 }}, marker: {{ size: 8 }},
      hovertemplate: `${{pname}}: ${{SYM}}%{{y:.2f}}/kg<extra></extra>`,
    }},
    {{
      x, y: x.map(m => gMap[m] ?? null), type: 'scatter', mode: 'lines+markers', name: '公司同期全库均价',
      line: {{ color: '#0284c7', width: 2, dash: 'dash' }}, marker: {{ size: 5 }},
      hovertemplate: `公司同期均价: ${{SYM}}%{{y:.2f}}/kg<extra></extra>`,
    }},
  ];
  Plotly.newPlot('chart-proj-trend', traces, {{
    title: {{ text: `${{pname}} — 月度钢筋单价走势 vs 公司同期均价`, font: {{ size: 13 }} }},
    paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    height: 430, margin: {{ l: 55, r: 55, t: 50, b: 45 }}, hovermode: 'x unified',
    legend: {{ orientation: 'h', y: 1.08, x: 0 }},
    xaxis: {{ gridcolor: t.gridcolor }},
    yaxis: {{ title: `单价 (${{CUR}}/kg)`, gridcolor: t.gridcolor }},
    yaxis2: {{ title: '采购量(吨)', overlaying: 'y', side: 'right', showgrid: false }},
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
  document.getElementById('proj-detail-title').textContent = `📌 ${{pname}} — 钢筋采购明细分析`;
  const wrap = document.getElementById('proj-detail-table');
  if (state.projDetailTab === 'specs') {{
    const rows = D.proj_specs[pname] || [];
    wrap.innerHTML = `<table><thead><tr><th>材料类型</th><th>规格组</th><th class="num">加权均价(${{CUR}}/kg)</th><th class="num">算术均价</th><th class="num">最低~最高</th><th class="num">采购量(吨)</th><th class="num">采购笔数</th><th>最新月份</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td>${{r.mat}}</td><td><strong>${{r.spec}}</strong></td><td class="num"><strong>${{SYM}}${{fmt(r.wavg)}}</strong></td><td class="num">${{SYM}}${{fmt(r.avg)}}</td><td class="num">${{fmt(r.min)}} ~ ${{fmt(r.max)}}</td><td class="num">${{fmt(r.qty_t, 2)}}</td><td class="num">${{r.n}}</td><td>${{r.latest_ym}}</td></tr>`).join('') +
      `</tbody></table>`;
  }} else {{
    const rows = D.proj_records[pname] || [];
    wrap.innerHTML = `<table><thead><tr><th>年月</th><th>材料</th><th>规格</th><th>物品名称</th><th class="num">单价(${{CUR}}/kg)</th><th class="num">数量(kg)</th><th class="num">不含税金额</th><th>供货商</th></tr></thead><tbody>` +
      rows.map(r => `<tr><td>${{r.ym}}</td><td>${{r.mat}}</td><td><strong>${{r.spec}}</strong></td><td>${{r.item}}</td><td class="num"><strong>${{SYM}}${{fmt(r.price)}}</strong></td><td class="num">${{fmt(r.qty, 0)}}</td><td class="num">${{fmt(r.amt, 0)}}</td><td>${{r.supplier}}</td></tr>`).join('') +
      `</tbody></table>`;
  }}
}}

function selectSpecMat(mat, btn) {{
  state.specMat = mat;
  document.querySelectorAll('#spec-mat-pills .pill').forEach(b => b.classList.remove('active'));
  if (btn) btn.classList.add('active');
  renderSpecChart();
}}

function renderSpecChart() {{
  const t = plotlyTheme();
  const map = D.spec_series[state.specMat] || {{}};
  const specs = Object.keys(map).sort();
  if (!specs.length) {{
    document.getElementById('chart-spec').innerHTML = '<p style="color:var(--muted);padding:20px">暂无该材料规格数据</p>';
    return;
  }}
  const traces = specs.map(sp => {{
    const arr = map[sp];
    return {{
      x: arr.map(r => r.ym), y: arr.map(r => r.wavg),
      mode: 'lines+markers', name: sp, line: {{ width: 2.2 }}, marker: {{ size: 6 }},
      customdata: arr.map(r => [r.n, r.qty_t]),
      hovertemplate: `${{sp}}<br>月份: %{{x}}<br>加权均价: ${{SYM}}%{{y:.2f}}/kg<br>采购量: %{{customdata[1]:.1f}}吨 (%{{customdata[0]}}笔)<extra></extra>`,
    }};
  }});
  Plotly.newPlot('chart-spec', traces, {{
    paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    margin: {{ l: 55, r: 20, t: 35, b: 45 }}, hovermode: 'x unified',
    legend: {{ orientation: 'h', y: 1.12, x: 0 }},
    xaxis: {{ gridcolor: t.gridcolor }},
    yaxis: {{ title: `加权均价 (${{CUR}}/kg)`, gridcolor: t.gridcolor }},
  }}, {{ responsive: true, displaylogo: false }});
}}

function sortProjSummary(key) {{
  if (state.projSortKey === key) state.projSortAsc = !state.projSortAsc;
  else {{ state.projSortKey = key; state.projSortAsc = false; }}
  renderProjSummaryTable();
}}

function renderProjSummaryTable() {{
  const kw = (document.getElementById('tbl-proj-search')?.value || '').trim().toLowerCase();
  let rows = D.projects.filter(p => !kw || p.name.toLowerCase().includes(kw) || p.code.toLowerCase().includes(kw));
  rows.sort((a, b) => {{
    const va = a[state.projSortKey], vb = b[state.projSortKey];
    if (typeof va === 'string') return state.projSortAsc ? va.localeCompare(vb) : vb.localeCompare(va);
    return state.projSortAsc ? (va - vb) : (vb - va);
  }});
  document.getElementById('tbl-proj-summary').innerHTML = `<table><thead><tr>
    <th onclick="sortProjSummary('code')">项目编码 ⇅</th>
    <th onclick="sortProjSummary('name')">项目名称 ⇅</th>
    <th class="num" onclick="sortProjSummary('wavg')">加权均价 ⇅</th>
    <th class="num" onclick="sortProjSummary('diff_vs_global')">较全库均价 ⇅</th>
    <th class="num" onclick="sortProjSummary('min')">最低~最高</th>
    <th class="num" onclick="sortProjSummary('qty_t')">采购总量(吨) ⇅</th>
    <th class="num" onclick="sortProjSummary('amt_w')">不含税金额(万) ⇅</th>
    <th class="num" onclick="sortProjSummary('n')">采购笔数 ⇅</th>
    <th onclick="sortProjSummary('latest_month')">最新月份 ⇅</th>
  </tr></thead><tbody>` +
  rows.map(r => {{
    const dCls = r.diff_vs_global > 0 ? 'up' : (r.diff_vs_global < 0 ? 'down' : 'flat');
    return `<tr style="cursor:pointer" onclick="selectProject('${{r.name.replace(/'/g,"\\\\'")}}');document.getElementById('chart-proj-trend').scrollIntoView({{behavior:'smooth',block:'center'}})">
      <td>${{r.code || '-'}}</td><td><strong>${{r.name}}</strong></td>
      <td class="num"><strong>${{SYM}}${{fmt(r.wavg)}}</strong></td>
      <td class="num"><span class="tag ${{dCls}}">${{r.diff_vs_global > 0 ? '+' : ''}}${{fmt(r.diff_vs_global)}}</span></td>
      <td class="num">${{fmt(r.min)}} ~ ${{fmt(r.max)}}</td>
      <td class="num">${{fmt(r.qty_t, 1)}}</td>
      <td class="num">${{fmt(r.amt_w, 1)}}</td>
      <td class="num">${{r.n}}</td>
      <td>${{r.latest_month}}</td>
    </tr>`;
  }}).join('') + `</tbody></table>`;
}}

function renderLatestSpecTable() {{
  const kw = (document.getElementById('tbl-spec-search')?.value || '').trim().toLowerCase();
  const rows = D.latest_specs.filter(r => !kw || r.mat.toLowerCase().includes(kw) || r.spec.toLowerCase().includes(kw));
  document.getElementById('tbl-latest-spec').innerHTML = `<table><thead><tr>
    <th>材料类型</th><th>规格组</th><th>最新月份</th>
    <th class="num">最新加权均价</th><th class="num">上期均价</th><th class="num">环比变化</th>
    <th class="num">累计采购量(吨)</th><th class="num">最新样本/总样本</th>
  </tr></thead><tbody>` +
  rows.map(r => {{
    const cls = r.pct > 0 ? 'up' : (r.pct < 0 ? 'down' : 'flat');
    const pctTxt = r.pct === null ? '-' : `${{r.pct > 0 ? '+' : ''}}${{r.pct}}% (${{r.diff > 0 ? '+' : ''}}${{r.diff}})`;
    return `<tr>
      <td>${{r.mat}}</td><td><strong>${{r.spec}}</strong></td><td>${{r.ym}}</td>
      <td class="num"><strong>${{SYM}}${{fmt(r.latest)}}</strong></td>
      <td class="num">${{r.prev === null ? '-' : SYM + fmt(r.prev)}}</td>
      <td class="num"><span class="tag ${{cls}}">${{pctTxt}}</span></td>
      <td class="num">${{fmt(r.qty_t, 1)}}</td>
      <td class="num">${{r.n}} / ${{r.total_n}}</td>
    </tr>`;
  }}).join('') + `</tbody></table>`;
}}

function renderOnline() {{
  const snap = D.online.snapshot || [];
  const hist = D.online.history || {{}};
  if (!snap.length && !Object.keys(hist).length) {{
    document.getElementById('online-sub').textContent = '离线模式或暂未获取到在线期货行情（不影响本地采购数据分析）';
    document.getElementById('chart-online').style.display = 'none';
    return;
  }}
  document.getElementById('online-cards').innerHTML = snap.map(r => {{
    const cls = r.chg > 0 ? 'up' : (r.chg < 0 ? 'down' : 'flat');
    return `<div class="online-chip">
      <div style="color:var(--muted);font-size:12px">${{r.name}}</div>
      <div class="price">¥${{fmt(r.price)}} <span style="font-size:11px;font-weight:500;color:var(--muted)">元/吨</span></div>
      <div style="font-size:12px;margin-top:4px"><span class="${{cls}}">涨跌 ${{r.chg === null ? '-' : (r.chg > 0 ? '+' : '') + r.chg + '%'}}</span> · 振幅 ${{r.amp === null ? '-' : r.amp + '%'}}</div>
    </div>`;
  }}).join('');
  const keys = Object.keys(hist);
  if (!keys.length) {{ document.getElementById('chart-online').style.display = 'none'; return; }}
  const t = plotlyTheme();
  const cols = {{ '螺纹钢主力': '#ef4444', '热卷主力': '#0284c7', '铁矿石主力': '#eab308' }};
  const traces = keys.map(k => ({{
    x: hist[k].map(x => x.date), y: hist[k].map(x => x.close),
    mode: 'lines', name: k, line: {{ width: 2, color: cols[k] }},
  }}));
  Plotly.newPlot('chart-online', traces, {{
    paper_bgcolor: t.paper_bgcolor, plot_bgcolor: t.plot_bgcolor, font: t.font,
    margin: {{ l: 55, r: 20, t: 30, b: 40 }}, hovermode: 'x unified',
    legend: {{ orientation: 'h', y: 1.08, x: 0 }},
    xaxis: {{ gridcolor: t.gridcolor }},
    yaxis: {{ title: '收盘价 (元/吨)', gridcolor: t.gridcolor }},
  }}, {{ responsive: true, displaylogo: false }});
}}

function renderAllCharts() {{
  renderOverallChart();
  renderProjRankChart();
  renderProjTrendChart();
  renderSpecChart();
  renderOnline();
}}

renderKPIs();
renderProjectCards();
renderProjDetailTable();
renderProjSummaryTable();
renderLatestSpecTable();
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
    elif DEFAULT_INPUT_FILE.is_file():
        input_file = DEFAULT_INPUT_FILE.resolve()
    else:
        latest = find_latest_summary_file()
        if latest is None:
            raise FileNotFoundError(f"未找到输入文件: {DEFAULT_INPUT_FILE}")
        input_file = latest.resolve()

    if not input_file.exists():
        raise FileNotFoundError(f"未找到输入文件: {input_file}")

    excel_out, html_out = build_output_paths(input_file, args.excel_suffix, args.html_suffix)
    print(f"读取文件: {input_file}")
    df = pd.read_excel(input_file, sheet_name=args.sheet)
    df.columns = [str(c).strip() for c in df.columns]
    cols = list(df.columns)

    item_col = find_column(cols, ["物品名称", "物料名称", "材料名称"])
    material_class_col = find_column(cols, ["材料归类", "物资归类", "物料归类"])
    spec_col = find_column(cols, ["规格", "规格型号", "物品规格"])
    unit_col = find_column(cols, ["标准单位", "单位标准化", "单位"])
    price_col = find_column(cols, ["单价", "含税单价", "不含税单价"])
    qty_col = find_column(cols, ["数量", "计算数量"])
    amt_col = find_column(cols, ["不含税金额", "含税金额", "金额"])
    proj_name_col = find_column(cols, ["项目名称", "项目"])
    proj_code_col = find_column(cols, ["项目编码", "项目编号"])
    supplier_col = find_column(cols, ["供货商名称", "供应商名称", "供货商", "供应商"])
    curr_col = find_column(cols, ["货币种类", "币种"])
    year_col = find_column(cols, ["年", "年份"])
    month_col = find_column(cols, ["月", "月份"])
    year_month_col = find_column(cols, ["年-月", "年月", "标准日期"])

    required = {"物品名称": item_col, "规格": spec_col, "单位": unit_col, "单价": price_col}
    if year_month_col is None and (year_col is None or month_col is None):
        required["年/月或年月"] = None
    missing = [k for k, v in required.items() if v is None]
    if missing:
        raise ValueError(f"缺少必要列: {missing}。当前列: {cols}")

    rename_map = {item_col: "物品名称", spec_col: "规格", unit_col: "单位", price_col: "单价"}
    optional_pairs = [
        (material_class_col, "材料归类"), (qty_col, "数量"), (amt_col, "不含税金额"),
        (proj_name_col, "项目名称"), (proj_code_col, "项目编码"),
        (supplier_col, "供货商名称"), (curr_col, "货币种类"),
    ]
    for c, target in optional_pairs:
        if c:
            rename_map[c] = target
    if year_month_col:
        rename_map[year_month_col] = "年月"
    else:
        rename_map[year_col] = "年"
        rename_map[month_col] = "月"

    work = df[list(rename_map.keys())].rename(columns=rename_map).copy()
    for col_name, default_val in [("项目名称", "未命名项目"), ("项目编码", ""), ("供货商名称", ""), ("货币种类", "泰铢")]:
        if col_name not in work.columns:
            work[col_name] = default_val
        else:
            work[col_name] = work[col_name].fillna(default_val).astype(str).str.strip()
            work.loc[work[col_name].isin(["", "nan", "None"]), col_name] = default_val

    work["材料类型"] = work.apply(lambda r: detect_material_from_class(r.get("材料归类"), r["物品名称"]), axis=1)
    work = work[work["材料类型"].notna()].copy()
    work = work[work["单位"].apply(is_kg_unit)].copy()
    work["单价"] = pd.to_numeric(work["单价"], errors="coerce")
    work["数量"] = pd.to_numeric(work["数量"], errors="coerce") if "数量" in work.columns else np.nan
    work["不含税金额"] = pd.to_numeric(work["不含税金额"], errors="coerce") if "不含税金额" in work.columns else np.nan
    # 若缺少不含税金额但有数量与单价，自动补算
    need_amt = work["不含税金额"].isna() & work["数量"].notna() & work["单价"].notna()
    work.loc[need_amt, "不含税金额"] = work.loc[need_amt, "数量"] * work.loc[need_amt, "单价"]
    work = work[work["单价"].notna() & (work["单价"] > 0)].copy()

    # 识别主币种（若 90%+ 为泰铢则统一过滤为泰铢口径避免混币种扭曲均价）
    curr_counts = work["货币种类"].value_counts()
    main_curr = str(curr_counts.index[0]) if len(curr_counts) else "泰铢"
    currency_label = "THB" if "泰" in main_curr or "THB" in main_curr.upper() else "RMB"
    if len(curr_counts) > 1 and curr_counts.iloc[0] / len(work) >= 0.9:
        work = work[work["货币种类"] == main_curr].copy()

    if "年月" in work.columns:
        work["年-月"] = work["年月"].apply(parse_year_month_text)
    else:
        work["年-月"] = work.apply(lambda r: month_text(r["年"], r["月"]), axis=1)
    work = work[work["年-月"].notna()].copy()

    work["规格组"] = None
    idx_mesh = work["材料类型"].eq("钢筋网片")
    work.loc[idx_mesh, "规格组"] = work.loc[idx_mesh, "规格"].apply(canonical_mesh_spec)
    work.loc[~idx_mesh, "规格组"] = work.loc[~idx_mesh, "规格"].apply(canonical_diameter)
    work = work[work["规格组"].notna()].copy()

    grp_cols = ["材料类型", "规格组", "年-月"]
    work["保留"] = (
        work.groupby(grp_cols)["单价"]
        .transform(
            lambda x: outlier_filter_series(
                x,
                mag_factor=max(float(args.outlier_mag_factor), 1.0),
                iqr_k=max(float(args.outlier_iqr_k), 0.5),
                iqr_min_n=max(int(args.outlier_iqr_min_n), 3),
            )
        )
        .fillna(False)
        .astype(bool)
    )

    clean_df = work[work["保留"]].copy()
    outlier_df = work[~work["保留"]].copy()

    # 1. 月度规格均价（含加权均价 & 采购量吨）
    def agg_group(g: pd.DataFrame) -> pd.Series:
        return pd.Series({
            "样本数": int(len(g)),
            "采购量_吨": float(g["数量"].fillna(0).sum()) / 1000.0,
            "加权均价": weighted_avg(g),
            "平均单价": float(g["单价"].mean()),
            "中位单价": float(g["单价"].median()),
            "最低单价": float(g["单价"].min()),
            "最高单价": float(g["单价"].max()),
        })

    summary = clean_df.groupby(["材料类型", "规格组", "年-月"], sort=True).apply(agg_group).reset_index()
    overview = (
        clean_df.groupby(["材料类型", "规格组"], sort=True)
        .apply(lambda g: pd.Series({
            "月份数": int(g["年-月"].nunique()),
            "总样本数": int(len(g)),
            "采购总量_吨": float(g["数量"].fillna(0).sum()) / 1000.0,
            "加权均价": weighted_avg(g),
            "总均价": float(g["单价"].mean()),
        }))
        .reset_index()
    )

    # 2. 各项目汇总 & 项目月度趋势
    proj_summary = (
        clean_df.groupby("项目名称", sort=True)
        .apply(lambda g: pd.Series({
            "项目编码": str(g["项目编码"].replace("", np.nan).dropna().iloc[0]) if g["项目编码"].replace("", np.nan).dropna().shape[0] else "",
            "样本数": int(len(g)),
            "采购月数": int(g["年-月"].nunique()),
            "最新月份": str(g["年-月"].max()),
            "采购总量_吨": float(g["数量"].fillna(0).sum()) / 1000.0,
            "不含税金额_万": float(g["不含税金额"].fillna(0).sum()) / 10000.0,
            "加权均价": weighted_avg(g),
            "算术均价": float(g["单价"].mean()),
            "最低单价": float(g["单价"].min()),
            "最高单价": float(g["单价"].max()),
        }))
        .reset_index()
        .sort_values("采购总量_吨", ascending=False)
        .reset_index(drop=True)
    )

    proj_monthly = clean_df.groupby(["项目名称", "年-月"], sort=True).apply(agg_group).reset_index()
    overall_monthly = clean_df.groupby("年-月", sort=True).apply(agg_group).reset_index()

    # 导出多 Sheet Excel
    with pd.ExcelWriter(excel_out, engine="openpyxl") as writer:
        proj_summary.to_excel(writer, sheet_name="项目钢筋汇总", index=False)
        proj_monthly.to_excel(writer, sheet_name="项目月度均价", index=False)
        overall_monthly.to_excel(writer, sheet_name="整体月度趋势", index=False)
        summary.to_excel(writer, sheet_name="月度规格均价", index=False)
        overview.to_excel(writer, sheet_name="规格总览", index=False)
        clean_df.to_excel(writer, sheet_name="清洗后明细", index=False)
        outlier_df.to_excel(writer, sheet_name="离散值明细", index=False)

    # 拉取在线期货行情
    online_snap, online_hist, online_err = [], {}, None
    if not args.skip_online:
        print("拉取在线钢材期货行情…")
        online_snap, snap_err = fetch_online_steel_snapshot()
        online_hist, hist_err = fetch_online_steel_history()
        online_err = snap_err or hist_err

    payload = build_analytics_payload(
        clean_df=clean_df,
        outlier_df=outlier_df,
        summary=summary,
        overview=overview,
        proj_summary=proj_summary,
        proj_monthly=proj_monthly,
        overall_monthly=overall_monthly,
        online_snap=online_snap,
        online_hist=online_hist,
        online_err=online_err,
        currency_label=currency_label,
        input_name=input_file.name,
    )
    render_modern_html(payload, html_out)

    # 若共享盘成本统计工作台已挂载，自动同步一份最新 HTML 到 html/ 入口目录
    portal_html_dir = Path("/Volumes/PC-SunYongtao/成本统计工作台/html")
    if portal_html_dir.is_dir():
        try:
            import shutil
            shutil.copy2(html_out, portal_html_dir / html_out.name)
            print(f"已同步 HTML 到看板目录: {portal_html_dir / html_out.name}")
        except Exception as e:
            print(f"同步 HTML 到看板目录失败（不影响本地输出）: {e}")

    print("\n处理完成")
    print(f"输出 Excel: {excel_out}")
    print(f"输出 HTML : {html_out}")
    print(f"有效记录: {len(clean_df)} 条 | 过滤离散: {len(outlier_df)} 条 | 覆盖项目: {len(proj_summary)} 个 | 全库加权均价: {payload['meta']['global_wavg']} {currency_label}/kg")


if __name__ == "__main__":
    main()
