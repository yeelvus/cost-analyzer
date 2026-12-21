# -*- coding: utf-8 -*-
"""机具费交互式 HTML 分析看板。"""
from __future__ import annotations

import glob
import json
import os
import re
import shutil
import warnings
from datetime import datetime
from pathlib import Path

import pandas as pd

from machine.config import (
    FULL_SUMMARY_FILENAME,
    LEGACY_SUM_DIR,
    REPORT_DIR,
    STD_SUM_DIR,
    SUM_DIR,
    ensure_data_dirs,
)

warnings.filterwarnings("ignore")

PORTAL_HTML_DIR = Path("/Volumes/PC-SunYongtao/成本统计工作台/html")
PORTAL_HTML_NAME = "机具租赁费用分析看板.html"


def find_latest_summary(sum_dir: Path | None = None) -> Path:
    ensure_data_dirs()
    dirs = []
    if sum_dir:
        dirs.append(Path(sum_dir))
    dirs.extend([STD_SUM_DIR, SUM_DIR, LEGACY_SUM_DIR])

    for d in dirs:
        if not d.exists():
            continue
        preferred = d / FULL_SUMMARY_FILENAME
        if preferred.exists():
            return preferred
        files = [
            Path(f)
            for f in glob.glob(str(d / "*全量标准化*汇总*.xlsx"))
            if not Path(f).name.startswith("~$")
        ]
        if not files:
            files = [
                Path(f)
                for f in glob.glob(str(d / "*汇总*.xlsx"))
                if not Path(f).name.startswith("~$") and "TEST_" not in Path(f).name
            ]
        if files:
            return max(files, key=lambda p: p.stat().st_mtime)
    raise FileNotFoundError(f"未找到标准汇总文件，已查: {dirs}")


def detect_header_row(df_raw: pd.DataFrame) -> int:
    for idx, row in df_raw.iterrows():
        row_str = "".join(row.astype(str)).lower()
        if "机具种类" in row_str and ("台班" in row_str or "项目" in row_str):
            return int(idx) if isinstance(idx, (int, float)) else 0
    return 0


def smart_find_column(df, possible_names, target_name):
    if target_name in df.columns:
        return target_name
    for name in possible_names:
        for col in df.columns:
            a = name.lower().replace("_", "").replace(" ", "")
            b = str(col).lower().replace("_", "").replace(" ", "")
            if a in b:
                return col
    return None


def parse_year_month(val) -> str:
    """尽量将 年月 / 月份 字段标准化为 YYYY-MM；无法解析则返回空字符串。"""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "nat"):
        return ""
    m = re.match(r"^(20\d{2})[-/\.]?(1[0-2]|0?[1-9])(?!\d)", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    m = re.search(r"(20\d{2})\s*年\s*(1[0-2]|0?[1-9])(?!\d)", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    try:
        ts = pd.to_datetime(s)
        if 2018 <= ts.year <= 2035:
            return ts.strftime("%Y-%m")
    except Exception:
        pass
    return ""


def _clean_text_series(series: pd.Series, default: str = "") -> pd.Series:
    return (
        series.fillna(default)
        .astype(str)
        .str.strip()
        .replace({"": default, "nan": default, "None": default, "NaN": default})
    )


def load_summary_dataframe(excel_path: Path) -> tuple[pd.DataFrame, dict]:
    xl = pd.ExcelFile(excel_path)
    extra = {}
    for name in xl.sheet_names:
        if name != "汇总":
            try:
                extra[name] = pd.read_excel(excel_path, sheet_name=name)
            except Exception:
                pass

    sheet = "汇总" if "汇总" in xl.sheet_names else xl.sheet_names[0]
    raw = pd.read_excel(excel_path, sheet_name=sheet, header=None)
    header_row = detect_header_row(raw)
    if header_row == 0 and any("机具" in str(v) or "项目" in str(v) for v in raw.iloc[0].tolist()):
        df = pd.read_excel(excel_path, sheet_name=sheet, header=0)
    else:
        df = pd.read_excel(excel_path, sheet_name=sheet, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]

    if "标准机具种类" not in df.columns and "机具种类" in df.columns:
        df = df.rename(columns={"机具种类": "标准机具种类"})
    if "标准型号规格" in df.columns:
        if "型号规格" in df.columns:
            df = df.drop(columns=["型号规格"])
        df = df.rename(columns={"标准型号规格": "型号规格"})

    groups = {
        "区域": ["区域", "项目区域"],
        "标准机具种类": ["标准机具种类", "机具种类"],
        "台班费_泰铢": ["台班费_泰铢", "台班费"],
        "本次结算台班": ["本次结算台班", "结算台班"],
        "加班小时": ["加班小时", "加班"],
        "加班费": ["加班费"],
        "进出场费运费": ["进出场费运费", "进出场费", "运费"],
        "移动费拆装费": ["移动费拆装费", "移动费", "拆装费"],
        "结算费用_泰铢": ["结算费用_泰铢", "结算费用"],
        "出租单位": ["出租单位", "供应商"],
        "项目名称": ["项目名称", "项目"],
        "项目编码": ["项目编码", "编码"],
        "月租金额_泰铢": ["月租金额_泰铢", "月租金额"],
        "日租金额_泰铢": ["日租金额_泰铢", "日租金额"],
        "备注加班费单价": ["备注加班费单价"],
    }
    rename = {}
    for std, cands in groups.items():
        found = smart_find_column(df, cands, std)
        if found and found != std and std not in df.columns:
            rename[found] = std
    if rename:
        df = df.rename(columns=rename)

    amount_col = "成本金额" if "成本金额" in df.columns else (
        "结算费用_泰铢" if "结算费用_泰铢" in df.columns else None
    )
    if amount_col is None:
        raise KeyError(f"缺少金额列，当前列: {list(df.columns)}")

    df["区域"] = _clean_text_series(df["区域"], "未知区域") if "区域" in df.columns else "未知区域"
    df["标准机具种类"] = _clean_text_series(df["标准机具种类"], "未分类机具")
    df["型号规格"] = _clean_text_series(df["型号规格"], "未注明规格") if "型号规格" in df.columns else "未注明规格"
    df["出租单位"] = _clean_text_series(df["出租单位"], "未注明出租单位") if "出租单位" in df.columns else "未注明出租单位"
    df["项目名称"] = _clean_text_series(df["项目名称"], "未命名项目") if "项目名称" in df.columns else "未命名项目"
    df["项目编码"] = _clean_text_series(df["项目编码"], "") if "项目编码" in df.columns else ""
    df["备注"] = _clean_text_series(df["备注"], "") if "备注" in df.columns else ""

    # 优先使用已标准化的「年月」，缺失时再回退解析「月份」，且不因年月为空丢弃记录
    ym_from_ym = df["年月"].apply(parse_year_month) if "年月" in df.columns else pd.Series("", index=df.index)
    ym_from_m = df["月份"].apply(parse_year_month) if "月份" in df.columns else pd.Series("", index=df.index)
    df["_年月"] = ym_from_ym.where(ym_from_ym != "", ym_from_m)
    df["月份"] = pd.to_datetime(df["_年月"] + "-01", errors="coerce")

    num_cols = [
        "台班费_泰铢", "本次结算台班", "加班小时", "加班费",
        "进出场费运费", "移动费拆装费", "结算费用_泰铢",
        "成本金额", "机具租赁预扣税3%", "机具租赁预扣税5%", "预扣税合计", "增值税7%",
        "月租金额_泰铢", "日租金额_泰铢", "备注加班费单价",
    ]
    for col in num_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
        else:
            df[col] = 0.0

    # 分析报告统一使用成本金额口径：结算费用_泰铢 + 增值税7% + 预扣税合计
    if "成本金额" in df.columns and df["成本金额"].abs().sum() > 0:
        df["_金额"] = df["成本金额"]
    else:
        wht = df["预扣税合计"] if df["预扣税合计"].abs().sum() > 0 else (df["机具租赁预扣税3%"] + df["机具租赁预扣税5%"])
        df["_金额"] = df["结算费用_泰铢"] + df["增值税7%"] + wht

    # 拆解基础台班费（结算费用扣除加班费、进出场费、移动拆装费，下限0）
    df["_附带费"] = df["进出场费运费"] + df["移动费拆装费"]
    df["_基础台班费"] = (df["结算费用_泰铢"] - df["加班费"] - df["_附带费"]).clip(lower=0.0)
    return df, extra


def kpi_cards(df: pd.DataFrame) -> dict:
    valid_months = df.loc[df["_年月"] != "", "_年月"].nunique()
    total_cost = float(df["_金额"].sum())
    settlement = float(df["结算费用_泰铢"].sum())
    overtime = float(df["加班费"].sum())
    vat = float(df["增值税7%"].sum())
    wht = float(df["预扣税合计"].sum())
    return {
        "记录数": int(len(df)),
        "项目数": int(df["项目名称"].nunique()),
        "机具种类数": int(df["标准机具种类"].nunique()),
        "出租单位数": int(df["出租单位"].nunique()),
        "费用合计_泰铢": round(total_cost, 2),
        "结算费用_泰铢": round(settlement, 2),
        "增值税7%_泰铢": round(vat, 2),
        "预扣税合计_泰铢": round(wht, 2),
        "加班费_泰铢": round(overtime, 2),
        "加班费占比_%": round(overtime / settlement * 100, 2) if settlement > 0 else 0.0,
        "月数": int(valid_months),
    }


def build_dashboard_payload(df: pd.DataFrame, kpis: dict, excel_name: str) -> dict:
    """生成嵌入 HTML 的紧凑前端数据包（支持零延迟全量交互筛选与下钻）。"""
    valid_ym = sorted(df.loc[df["_年月"] != "", "_年月"].unique().tolist())
    years = sorted({ym[:4] for ym in valid_ym})

    # 行级紧凑数组（每行 14 个字段，约 3400 行 -> JSON ~400KB，前端筛选与下钻极快）
    # 字段顺序: [0:项目编码, 1:项目名称, 2:机具种类, 3:型号规格, 4:出租单位, 5:年月,
    #           6:台班费, 7:台班数, 8:加班费, 9:附带费, 10:结算费用, 11:增值税, 12:预扣税, 13:成本金额,
    #           14:日租价, 15:月租价, 16:加班单价]
    records = [
        [
            code, proj, kind, spec, sup, ym,
            round(float(rate), 2),
            round(float(qty), 2),
            round(float(ot), 2),
            round(float(extra_fee), 2),
            round(float(settle), 2),
            round(float(vat), 2),
            round(float(wht), 2),
            round(float(cost), 2),
            round(float(daily), 2),
            round(float(monthly), 2),
            round(float(ot_rate), 2),
        ]
        for code, proj, kind, spec, sup, ym, rate, qty, ot, extra_fee, settle, vat, wht, cost, daily, monthly, ot_rate in zip(
            df["项目编码"],
            df["项目名称"],
            df["标准机具种类"],
            df["型号规格"],
            df["出租单位"],
            df["_年月"],
            df["台班费_泰铢"],
            df["本次结算台班"],
            df["加班费"],
            df["_附带费"],
            df["结算费用_泰铢"],
            df["增值税7%"],
            df["预扣税合计"],
            df["_金额"],
            df["日租金额_泰铢"],
            df["月租金额_泰铢"],
            df["备注加班费单价"],
        )
    ]

    # 预排项目列表和机具种类列表（按总成本降序）
    projects = (
        df.groupby("项目名称")["_金额"].sum().sort_values(ascending=False).index.tolist()
    )
    kinds = (
        df.groupby("标准机具种类")["_金额"].sum().sort_values(ascending=False).index.tolist()
    )

    return {
        "meta": {
            "source": excel_name,
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "min_ym": valid_ym[0] if valid_ym else "-",
            "max_ym": valid_ym[-1] if valid_ym else "-",
            "years": years,
            "projects": projects,
            "kinds": kinds,
        },
        "kpis": kpis,
        "records": records,
    }


def render_html_dashboard(payload: dict) -> str:
    data_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    meta = payload["meta"]
    return f"""<!DOCTYPE html>
<html lang="zh-CN" data-theme="light">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>机具租赁费用分析看板</title>
<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
<style>
:root {{
  --bg: #f1f5f9;
  --surface: #ffffff;
  --surface-2: #f8fafc;
  --border: #e2e8f0;
  --text: #0f172a;
  --muted: #64748b;
  --brand: #0f766e;
  --brand-2: #0284c7;
  --accent: #f59e0b;
  --danger: #ef4444;
  --good: #10b981;
  --shadow: 0 4px 18px rgba(15, 23, 42, 0.06);
  --radius: 14px;
}}
[data-theme="dark"] {{
  --bg: #0b1120;
  --surface: #111827;
  --surface-2: #1e293b;
  --border: #263349;
  --text: #f1f5f9;
  --muted: #94a3b8;
  --brand: #14b8a6;
  --brand-2: #38bdf8;
  --accent: #fbbf24;
  --danger: #f87171;
  --good: #34d399;
  --shadow: 0 6px 24px rgba(0, 0, 0, 0.35);
}}
* {{ box-sizing: border-box; }}
body {{
  margin: 0;
  font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", "Segoe UI", sans-serif;
  background: var(--bg);
  color: var(--text);
  transition: background .2s, color .2s;
}}
.wrap {{ max-width: 1440px; margin: 0 auto; padding: 18px 20px 48px; }}

/* Hero */
.hero {{
  background: linear-gradient(130deg, #0f3d4c 0%, #0f766e 55%, #0284c7 100%);
  color: #fff;
  border-radius: 18px;
  padding: 20px 24px;
  margin-bottom: 14px;
  box-shadow: 0 12px 30px rgba(15, 61, 76, 0.22);
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 14px;
}}
.hero h1 {{ margin: 0 0 6px; font-size: 22px; font-weight: 700; letter-spacing: .02em; }}
.hero .sub {{ font-size: 12.5px; opacity: .9; line-height: 1.6; }}
.hero-actions {{ display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }}
.btn {{
  border: 1px solid rgba(255,255,255,.28);
  background: rgba(255,255,255,.14);
  color: #fff;
  padding: 7px 13px;
  border-radius: 10px;
  font-size: 12.5px;
  cursor: pointer;
  backdrop-filter: blur(6px);
  transition: all .15s;
}}
.btn:hover {{ background: rgba(255,255,255,.24); }}

/* Global filter bar */
.filter-bar {{
  background: var(--surface);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 12px 16px;
  margin-bottom: 14px;
  box-shadow: var(--shadow);
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 12px;
}}
.f-item {{ display: flex; align-items: center; gap: 6px; font-size: 12.5px; color: var(--muted); }}
.f-item select, .f-item input {{
  background: var(--surface-2);
  color: var(--text);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 6px 10px;
  font-size: 12.5px;
  outline: none;
  min-width: 130px;
}}
.f-item select:focus, .f-item input:focus {{ border-color: var(--brand); }}
.btn-reset {{
  margin-left: auto;
  background: var(--surface-2);
  color: var(--text);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 6px 12px;
  font-size: 12.5px;
  cursor: pointer;
}}
.btn-reset:hover {{ border-color: var(--brand); color: var(--brand); }}

/* Project block picker */
.proj-panel {{
  background: var(--surface);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 12px 16px;
  margin-bottom: 14px;
  box-shadow: var(--shadow);
}}
.proj-panel-head {{
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  margin-bottom: 10px;
}}
.proj-panel-title {{
  font-size: 13px;
  font-weight: 700;
  color: var(--text);
  display: flex;
  align-items: center;
  gap: 8px;
}}
.proj-blocks {{
  display: flex;
  flex-wrap: wrap;
  gap: 7px;
  max-height: 180px;
  overflow-y: auto;
  padding: 2px 0;
}}
.proj-blocks.collapsed {{
  display: none;
}}
.proj-chip {{
  display: inline-flex;
  align-items: center;
  gap: 6px;
  padding: 6px 11px;
  border-radius: 10px;
  border: 1px solid var(--border);
  background: var(--surface-2);
  color: var(--text);
  font-size: 12.5px;
  cursor: pointer;
  transition: all .15s;
  user-select: none;
}}
.proj-chip:hover {{
  border-color: var(--brand);
  color: var(--brand);
  transform: translateY(-1px);
}}
.proj-chip .amt {{
  font-size: 11px;
  color: var(--muted);
  font-variant-numeric: tabular-nums;
}}
.proj-chip.active {{
  background: var(--brand);
  border-color: var(--brand);
  color: #fff;
  font-weight: 600;
  box-shadow: 0 3px 10px rgba(15, 118, 110, 0.25);
}}
.proj-chip.active .amt {{
  color: rgba(255, 255, 255, 0.85);
}}

/* Tabs */
.tabs {{
  display: flex;
  gap: 8px;
  margin-bottom: 14px;
  flex-wrap: wrap;
}}
.tab-btn {{
  background: var(--surface);
  color: var(--muted);
  border: 1px solid var(--border);
  border-radius: 11px;
  padding: 9px 16px;
  font-size: 13.5px;
  font-weight: 600;
  cursor: pointer;
  transition: all .15s;
}}
.tab-btn:hover {{ color: var(--brand); border-color: var(--brand); }}
.tab-btn.active {{
  background: var(--brand);
  color: #fff;
  border-color: var(--brand);
  box-shadow: 0 4px 12px rgba(15, 118, 110, 0.25);
}}
.tab-pane {{ display: none; }}
.tab-pane.active {{ display: block; }}

/* KPI cards */
.kpis {{
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(185px, 1fr));
  gap: 11px;
  margin-bottom: 14px;
}}
.kpi {{
  background: var(--surface);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 14px 16px;
  box-shadow: var(--shadow);
  position: relative;
  overflow: hidden;
}}
.kpi::before {{
  content: "";
  position: absolute;
  left: 0; top: 0; bottom: 0; width: 4px;
  background: var(--brand);
}}
.kpi.c2::before {{ background: var(--brand-2); }}
.kpi.c3::before {{ background: var(--accent); }}
.kpi.c4::before {{ background: var(--good); }}
.kpi .l {{ font-size: 12px; color: var(--muted); }}
.kpi .v {{ font-size: 22px; font-weight: 700; margin-top: 4px; color: var(--text); }}
.kpi .u {{ font-size: 11.5px; color: var(--muted); margin-top: 3px; }}

/* Panels & grids */
.panel {{
  background: var(--surface);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 15px 18px;
  margin-bottom: 14px;
  box-shadow: var(--shadow);
}}
.panel-head {{
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  margin-bottom: 10px;
}}
.panel h2 {{ margin: 0; font-size: 15px; font-weight: 700; color: var(--text); }}
.panel .hint {{ font-size: 12px; color: var(--muted); }}
.grid2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }}
.grid2-wide {{ display: grid; grid-template-columns: 1.35fr 1fr; gap: 14px; }}
@media (max-width: 980px) {{ .grid2, .grid2-wide {{ grid-template-columns: 1fr; }} }}
.chart {{ width: 100%; min-height: 360px; }}
.chart-tall {{ width: 100%; min-height: 430px; }}

/* Controls inside panel */
.seg {{
  display: inline-flex;
  background: var(--surface-2);
  border: 1px solid var(--border);
  border-radius: 9px;
  padding: 2px;
  gap: 2px;
}}
.seg button {{
  border: none;
  background: transparent;
  color: var(--muted);
  padding: 5px 10px;
  border-radius: 7px;
  font-size: 12px;
  cursor: pointer;
}}
.seg button.active {{
  background: var(--brand);
  color: #fff;
  font-weight: 600;
}}

/* Tables */
.tbl-wrap {{
  overflow: auto;
  max-height: 440px;
  border: 1px solid var(--border);
  border-radius: 10px;
}}
table {{
  width: 100%;
  border-collapse: collapse;
  font-size: 12.5px;
}}
th, td {{
  padding: 8px 10px;
  border-bottom: 1px solid var(--border);
  text-align: left;
  white-space: nowrap;
}}
th {{
  position: sticky;
  top: 0;
  background: var(--surface-2);
  color: var(--muted);
  font-weight: 600;
  cursor: pointer;
  user-select: none;
  z-index: 2;
}}
th:hover {{ color: var(--brand); }}
td.num, th.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
tbody tr:hover {{ background: rgba(15, 118, 110, 0.08); }}
tbody tr.clickable {{ cursor: pointer; }}
tbody tr.selected {{ background: rgba(15, 118, 110, 0.16); font-weight: 600; }}
.badge {{
  display: inline-block;
  padding: 2px 7px;
  border-radius: 999px;
  font-size: 11px;
  background: rgba(15, 118, 110, 0.12);
  color: var(--brand);
  font-weight: 600;
}}
.badge.warn {{ background: rgba(245, 158, 11, 0.15); color: var(--accent); }}
.badge.danger {{ background: rgba(239, 68, 68, 0.15); color: var(--danger); }}

.search-box {{
  background: var(--surface-2);
  color: var(--text);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 6px 10px;
  font-size: 12.5px;
  min-width: 210px;
  outline: none;
}}
.search-box:focus {{ border-color: var(--brand); }}
footer {{
  margin-top: 18px;
  font-size: 12px;
  color: var(--muted);
  line-height: 1.7;
  text-align: center;
}}
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div>
      <h1>🚜 机具租赁费用分析看板</h1>
      <div class="sub">
        数据源：{meta["source"]} · 时间范围：{meta["min_ym"]} ~ {meta["max_ym"]} · 生成时间：{meta["generated_at"]}<br/>
        成本口径：成本金额 = 结算费用 + 增值税 7% + 预扣税合计（单位：泰铢 THB）
      </div>
    </div>
    <div class="hero-actions">
      <button class="btn" id="themeToggle">🌙 切换深色</button>
    </div>
  </div>

  <!-- 全局筛选栏 -->
  <div class="filter-bar">
    <div class="f-item">
      <span>年份</span>
      <select id="fYear"><option value="ALL">全部年份</option></select>
    </div>
    <div class="f-item">
      <span>机具种类</span>
      <select id="fKind"><option value="ALL">全部机具</option></select>
    </div>
    <div class="f-item" id="filterStatus" style="font-weight:600;color:var(--brand);"></div>
    <button class="btn-reset" id="btnReset">重置筛选</button>
  </div>

  <!-- 项目块点击选择区 -->
  <div class="proj-panel">
    <div class="proj-panel-head">
      <div class="proj-panel-title">
        <span>🏗️ 项目快速选择（点击项目块筛选）</span>
        <span class="badge" id="selectedProjBadge">全部项目</span>
      </div>
      <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
        <input class="search-box" id="globalProjSearch" placeholder="筛选项目块..." style="min-width:160px;padding:4px 9px;" />
        <button class="btn-reset" id="toggleProjBlocks" style="margin-left:0;padding:4px 10px;">收起</button>
      </div>
    </div>
    <div class="proj-blocks" id="globalProjectBlocks"></div>
  </div>

  <!-- 顶层 KPI -->
  <div class="kpis" id="globalKpis"></div>

  <!-- 导航 Tabs -->
  <div class="tabs">
    <button class="tab-btn active" data-tab="tab-overview">📈 全局趋势与构成</button>
    <button class="tab-btn" data-tab="tab-projects">🏗️ 项目机具费下钻</button>
    <button class="tab-btn" data-tab="tab-prices">💰 机械租赁价格行情</button>
    <button class="tab-btn" data-tab="tab-diag">🔍 加班费与出租单位诊断</button>
  </div>

  <!-- TAB 1: 全局趋势与构成 -->
  <div class="tab-pane active" id="tab-overview">
    <div class="panel">
      <div class="panel-head">
        <div>
          <h2>① 月度机具成本金额曲线</h2>
          <div class="hint">支持在“月度+累计曲线”与“费用构成堆叠”之间切换</div>
        </div>
        <div class="seg" id="trendMode">
          <button class="active" data-mode="line">金额曲线 + 累计</button>
          <button data-mode="stack">费用构成堆叠</button>
        </div>
      </div>
      <div id="chartMonthly" class="chart"></div>
    </div>

    <div class="grid2-wide">
      <div class="panel">
        <div class="panel-head">
          <h2>② 主要机具种类成本 Top 15</h2>
          <span class="hint">悬停查看结算次数与均价</span>
        </div>
        <div id="chartKindsTop" class="chart-tall"></div>
      </div>
      <div class="panel">
        <div class="panel-head">
          <h2>③ 成本费用构成拆解</h2>
          <span class="hint">基础台班 / 加班 / 进出场移动 / 税费</span>
        </div>
        <div id="chartCostBreak" class="chart-tall"></div>
      </div>
    </div>

    <div class="panel">
      <div class="panel-head">
        <h2>④ 重点项目 × 月份投入热力图（Top 15 项目）</h2>
        <span class="hint">颜色越深表示当月机具费投入越大</span>
      </div>
      <div id="chartHeatmap" class="chart-tall"></div>
    </div>
  </div>

  <!-- TAB 2: 项目机具费下钻 -->
  <div class="tab-pane" id="tab-projects">
    <div class="grid2">
      <div class="panel">
        <div class="panel-head">
          <h2>① 各项目机具成本排行（Top 20）</h2>
          <span class="hint">点击柱子或右侧表格行即可下钻该项目</span>
        </div>
        <div id="chartProjRank" class="chart-tall"></div>
      </div>
      <div class="panel">
        <div class="panel-head">
          <h2>② 全部项目机具费总览表</h2>
          <input class="search-box" id="projSearch" placeholder="搜索项目名称/编码..." />
        </div>
        <div class="tbl-wrap">
          <table id="tblProjects">
            <thead>
              <tr>
                <th>项目名称</th>
                <th class="num">成本金额(万)</th>
                <th class="num">占比</th>
                <th class="num">加班费占比</th>
                <th class="num">机具种数</th>
                <th class="num">主力机具</th>
                <th class="num">月数</th>
              </tr>
            </thead>
            <tbody></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- 单项目深度画像 -->
    <div class="panel">
      <div class="panel-head">
        <div>
          <h2 id="drillTitle">③ 单项目机具使用深度画像</h2>
          <div class="hint">点击下方项目块、上方排行柱子或表格行，即可切换查看单项目详情</div>
        </div>
      </div>
      <div class="proj-blocks" id="drillProjectBlocks" style="margin-bottom:12px;max-height:130px;"></div>
      <div class="kpis" id="drillKpis"></div>
      <div class="grid2">
        <div>
          <div id="chartDrillMonthly" class="chart"></div>
        </div>
        <div>
          <div id="chartDrillKinds" class="chart"></div>
        </div>
      </div>
      <div style="margin-top:12px;">
        <div class="panel-head">
          <h2 style="font-size:14px;">该项目机具种类 × 型号规格明细汇总</h2>
          <span class="hint" id="drillTableHint"></span>
        </div>
        <div class="tbl-wrap" style="max-height:360px;">
          <table id="tblDrillDetail">
            <thead>
              <tr>
                <th>机具种类</th>
                <th>型号规格</th>
                <th class="num">记录数</th>
                <th class="num">结算台班</th>
                <th class="num">台班费中位价</th>
                <th class="num">加班费(泰铢)</th>
                <th class="num">成本金额(泰铢)</th>
                <th class="num">项目内占比</th>
              </tr>
            </thead>
            <tbody></tbody>
          </table>
        </div>
      </div>
    </div>
  </div>

  <!-- TAB 3: 机械租赁价格行情 -->
  <div class="tab-pane" id="tab-prices">
    <div class="panel">
      <div class="panel-head">
        <div>
          <h2>① 单类机械租赁价格深度分析</h2>
          <div class="hint">按型号规格对比台班费分布、跟踪月度单价趋势、对比不同项目成交价</div>
        </div>
        <div class="f-item">
          <span>选择机具种类</span>
          <select id="priceKindSelect" style="min-width:190px;"></select>
        </div>
      </div>
      <div class="kpis" id="priceKpis"></div>
      <div class="grid2">
        <div id="chartPriceBox" class="chart"></div>
        <div id="chartPriceTrend" class="chart"></div>
      </div>
      <div style="margin-top:12px;">
        <div id="chartPriceByProj" class="chart"></div>
      </div>
    </div>

    <div class="panel">
      <div class="panel-head">
        <div>
          <h2>② 全量机械 × 型号规格租赁价格行情表</h2>
          <div class="hint">包含台班费区间、备注提取的日租/月租/加班单价中位数（单位：泰铢）</div>
        </div>
        <input class="search-box" id="priceSearch" placeholder="搜索机具种类或型号规格..." />
      </div>
      <div class="tbl-wrap">
        <table id="tblPriceMatrix">
          <thead>
            <tr>
              <th>机具种类</th>
              <th>型号规格</th>
              <th class="num">记录数</th>
              <th class="num">项目数</th>
              <th class="num">台班费最低</th>
              <th class="num">台班费中位</th>
              <th class="num">台班费最高</th>
              <th class="num">日租中位</th>
              <th class="num">月租中位</th>
              <th class="num">加班单价</th>
              <th class="num">累计成本(万)</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>
    </div>
  </div>

  <!-- TAB 4: 加班费与出租单位诊断 -->
  <div class="tab-pane" id="tab-diag">
    <div class="grid2">
      <div class="panel">
        <div class="panel-head">
          <h2>① 各项目加班费金额与占比分析</h2>
          <span class="hint">红/橙标示加班费占结算费用偏高的项目，便于成本管控</span>
        </div>
        <div id="chartOvertimeProj" class="chart-tall"></div>
      </div>
      <div class="panel">
        <div class="panel-head">
          <h2>② 出租单位（供应商）成本 Top 15</h2>
          <span class="hint">识别核心供应商集中度</span>
        </div>
        <div id="chartSuppliers" class="chart-tall"></div>
      </div>
    </div>

    <div class="panel">
      <div class="panel-head">
        <div>
          <h2>③ 出租单位（供应商）明细汇总表</h2>
          <div class="hint">展示各出租单位累计金额、合作项目数、主要提供机具</div>
        </div>
        <input class="search-box" id="supSearch" placeholder="搜索出租单位..." />
      </div>
      <div class="tbl-wrap" style="max-height:360px;">
        <table id="tblSuppliers">
          <thead>
            <tr>
              <th>出租单位</th>
              <th class="num">成本金额(万)</th>
              <th class="num">占比</th>
              <th class="num">合作项目数</th>
              <th class="num">结算次数</th>
              <th>主力提供机具</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>
    </div>

    <div class="panel">
      <div class="panel-head">
        <div>
          <h2>④ 高额结算明细检索（按成本金额前 150 条）</h2>
          <div class="hint">支持按项目、机具、型号或出租单位实时过滤</div>
        </div>
        <input class="search-box" id="detailSearch" placeholder="输入关键字筛选明细..." />
      </div>
      <div class="tbl-wrap" style="max-height:380px;">
        <table id="tblTopRecords">
          <thead>
            <tr>
              <th>年月</th>
              <th>项目名称</th>
              <th>机具种类</th>
              <th>型号规格</th>
              <th>出租单位</th>
              <th class="num">台班费</th>
              <th class="num">台班数</th>
              <th class="num">加班费</th>
              <th class="num">成本金额</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>
    </div>
  </div>

  <footer>
    数据源：{meta["source"]}<br/>
    成本金额 = 结算费用_泰铢 + 增值税7% + 预扣税合计 · 所有图表均支持缩放、悬停查看明细与点击联动
  </footer>
</div>

<script>
const RAW = {data_json};
// 字段索引:
// 0:code 1:proj 2:kind 3:spec 4:sup 5:ym 6:rate 7:qty 8:ot 9:extra 10:settle 11:vat 12:wht 13:cost 14:daily 15:monthly 16:otRate

const state = {{
  year: "ALL",
  project: "ALL",
  kind: "ALL",
  trendMode: "line",
  drillProject: RAW.meta.projects[0] || "",
  priceKind: RAW.meta.kinds[0] || "",
  theme: localStorage.getItem("mach_theme") || "light",
}};

const fmtNum = (n, d=2) => (n == null || isNaN(n)) ? "-" : Number(n).toLocaleString("zh-CN", {{minimumFractionDigits:d, maximumFractionDigits:d}});
const fmtInt = (n) => (n == null || isNaN(n)) ? "-" : Math.round(n).toLocaleString("zh-CN");
const fmtWan = (n) => fmtNum((n || 0) / 10000, 1);
const median = (arr) => {{
  if (!arr.length) return null;
  const s = [...arr].sort((a,b) => a - b);
  const m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m] : (s[m-1] + s[m]) / 2;
}};

function applyTheme(t) {{
  state.theme = t;
  document.documentElement.setAttribute("data-theme", t);
  localStorage.setItem("mach_theme", t);
  document.getElementById("themeToggle").textContent = t === "dark" ? "☀️ 切换浅色" : "🌙 切换深色";
  renderAll();
}}

function plotLayout(extra={{}}) {{
  const dark = state.theme === "dark";
  return Object.assign({{
    paper_bgcolor: "rgba(0,0,0,0)",
    plot_bgcolor: "rgba(0,0,0,0)",
    font: {{ color: dark ? "#e2e8f0" : "#1e293b", family: "PingFang SC, Microsoft YaHei, sans-serif", size: 12 }},
    xaxis: {{ gridcolor: dark ? "#1e293b" : "#e2e8f0", zerolinecolor: dark ? "#334155" : "#cbd5e1" }},
    yaxis: {{ gridcolor: dark ? "#1e293b" : "#e2e8f0", zerolinecolor: dark ? "#334155" : "#cbd5e1" }},
    margin: {{ l: 60, r: 24, t: 30, b: 48 }},
    hoverlabel: {{ bgcolor: dark ? "#1e293b" : "#0f172a", font: {{ color: "#fff", size: 12 }} }},
  }}, extra);
}}

function getFiltered() {{
  return RAW.records.filter(r => {{
    if (state.year !== "ALL" && !r[5].startsWith(state.year)) return false;
    if (state.project !== "ALL" && r[1] !== state.project) return false;
    if (state.kind !== "ALL" && r[2] !== state.kind) return false;
    return true;
  }});
}}

function renderGlobalProjectBlocks() {{
  const baseRows = RAW.records.filter(r => {{
    if (state.year !== "ALL" && !r[5].startsWith(state.year)) return false;
    if (state.kind !== "ALL" && r[2] !== state.kind) return false;
    return true;
  }});
  const pCost = new Map();
  let total = 0;
  for (const r of baseRows) {{
    pCost.set(r[1], (pCost.get(r[1]) || 0) + r[13]);
    total += r[13];
  }}
  const q = (document.getElementById("globalProjSearch").value || "").trim().toLowerCase();
  const list = [...pCost.entries()]
    .sort((a, b) => b[1] - a[1])
    .filter(([name]) => !q || name.toLowerCase().includes(q));

  document.getElementById("selectedProjBadge").textContent =
    state.project === "ALL" ? `全部项目 (${{pCost.size}})` : state.project;

  const box = document.getElementById("globalProjectBlocks");
  const allChip = `<button type="button" class="proj-chip ${{state.project === "ALL" ? "active" : ""}}" data-proj="ALL">
    <span>全部项目</span><span class="amt">${{fmtWan(total)}}万</span>
  </button>`;
  const chips = list.map(([name, cost]) => `<button type="button" class="proj-chip ${{state.project === name ? "active" : ""}}" data-proj="${{name.replace(/"/g, '&quot;')}}">
    <span>${{name}}</span><span class="amt">${{fmtWan(cost)}}万</span>
  </button>`).join("");
  box.innerHTML = allChip + chips;

  box.querySelectorAll(".proj-chip").forEach(btn => {{
    btn.onclick = () => {{
      const p = btn.dataset.proj;
      if (p === "ALL" || state.project === p) {{
        state.project = "ALL";
      }} else {{
        state.project = p;
        state.drillProject = p;
      }}
      renderAll();
    }};
  }});
}}

function renderDrillProjectBlocks(allProjs) {{
  const box = document.getElementById("drillProjectBlocks");
  box.innerHTML = allProjs.map(d => `<button type="button" class="proj-chip ${{d.name === state.drillProject ? "active" : ""}}" data-proj="${{d.name.replace(/"/g, '&quot;')}}">
    <span>${{d.name}}</span><span class="amt">${{fmtWan(d.cost)}}万</span>
  </button>`).join("");
  box.querySelectorAll(".proj-chip").forEach(btn => {{
    btn.onclick = () => {{
      state.drillProject = btn.dataset.proj;
      renderProjectsTab(getFiltered());
    }};
  }});
}}

function initSelectors() {{
  const fy = document.getElementById("fYear");
  RAW.meta.years.forEach(y => fy.add(new Option(y + " 年", y)));
  const fk = document.getElementById("fKind");
  const pk = document.getElementById("priceKindSelect");
  RAW.meta.kinds.forEach(k => {{
    fk.add(new Option(k, k));
    pk.add(new Option(k, k));
  }});

  fy.onchange = e => {{ state.year = e.target.value; renderAll(); }};
  fk.onchange = e => {{
    state.kind = e.target.value;
    if (state.kind !== "ALL") {{
      state.priceKind = state.kind;
      pk.value = state.priceKind;
    }}
    renderAll();
  }};
  pk.onchange = e => {{ state.priceKind = e.target.value; renderPriceDetail(); }};

  document.getElementById("globalProjSearch").oninput = () => renderGlobalProjectBlocks();
  document.getElementById("toggleProjBlocks").onclick = e => {{
    const box = document.getElementById("globalProjectBlocks");
    const collapsed = box.classList.toggle("collapsed");
    e.target.textContent = collapsed ? "展开" : "收起";
  }};

  document.getElementById("btnReset").onclick = () => {{
    state.year = "ALL"; state.project = "ALL"; state.kind = "ALL";
    fy.value = "ALL"; fk.value = "ALL";
    document.getElementById("globalProjSearch").value = "";
    renderAll();
  }};

  document.querySelectorAll(".tab-btn").forEach(btn => {{
    btn.onclick = () => {{
      document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
      document.querySelectorAll(".tab-pane").forEach(p => p.classList.remove("active"));
      btn.classList.add("active");
      document.getElementById(btn.dataset.tab).classList.add("active");
      setTimeout(() => {{
        document.querySelectorAll(".js-plotly-plot").forEach(el => Plotly.Plots.resize(el));
      }}, 50);
    }};
  }});

  document.querySelectorAll("#trendMode button").forEach(btn => {{
    btn.onclick = () => {{
      document.querySelectorAll("#trendMode button").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      state.trendMode = btn.dataset.mode;
      renderOverview(getFiltered());
    }};
  }});

  document.getElementById("themeToggle").onclick = () => applyTheme(state.theme === "dark" ? "light" : "dark");
  document.getElementById("projSearch").oninput = () => renderProjectsTab(getFiltered());
  document.getElementById("priceSearch").oninput = () => renderPriceTable(getFiltered());
  document.getElementById("supSearch").oninput = () => renderDiagTab(getFiltered());
  document.getElementById("detailSearch").oninput = () => renderTopRecords(getFiltered());
}}

function renderGlobalKpis(rows) {{
  let cost=0, settle=0, ot=0, vat=0, wht=0;
  const projs = new Set(), kinds = new Set(), sups = new Set(), yms = new Set();
  for (const r of rows) {{
    cost += r[13]; settle += r[10]; ot += r[8]; vat += r[11]; wht += r[12];
    projs.add(r[1]); kinds.add(r[2]); sups.add(r[4]);
    if (r[5]) yms.add(r[5]);
  }}
  const otPct = settle > 0 ? (ot / settle * 100) : 0;
  document.getElementById("filterStatus").textContent =
    `当前视图：${{fmtInt(rows.length)}} 条记录 · ${{projs.size}} 个项目`;

  document.getElementById("globalKpis").innerHTML = `
    <div class="kpi"><div class="l">机具成本总金额</div><div class="v">${{fmtWan(cost)}} <span style="font-size:13px;font-weight:500;">万泰铢</span></div><div class="u">฿ ${{fmtNum(cost,0)}}</div></div>
    <div class="kpi c2"><div class="l">结算费用 / 税费</div><div class="v">${{fmtWan(settle)}} <span style="font-size:13px;font-weight:500;">万</span></div><div class="u">VAT ${{fmtWan(vat)}}万 · 预扣税 ${{fmtWan(wht)}}万</div></div>
    <div class="kpi c3"><div class="l">加班费总额及占比</div><div class="v">${{fmtWan(ot)}} <span style="font-size:13px;font-weight:500;">万</span></div><div class="u">占结算费用 ${{fmtNum(otPct,1)}}%</div></div>
    <div class="kpi c4"><div class="l">覆盖项目 / 覆盖月份</div><div class="v">${{projs.size}} <span style="font-size:13px;font-weight:500;">个</span></div><div class="u">跨越 ${{yms.size}} 个月</div></div>
    <div class="kpi c2"><div class="l">机具种类 / 出租单位</div><div class="v">${{kinds.size}} <span style="font-size:13px;font-weight:500;">种</span></div><div class="u">${{sups.size}} 家出租单位 · ${{fmtInt(rows.length)}} 条</div></div>
  `;
}}

function renderOverview(rows) {{
  // 1. 月度趋势
  const mMap = new Map();
  for (const r of rows) {{
    if (!r[5]) continue;
    const o = mMap.get(r[5]) || {{ cost:0, base:0, ot:0, extra:0, vat:0, wht:0, cnt:0 }};
    const base = Math.max(0, r[10] - r[8] - r[9]);
    o.cost += r[13]; o.base += base; o.ot += r[8]; o.extra += r[9]; o.vat += r[11]; o.wht += r[12]; o.cnt += 1;
    mMap.set(r[5], o);
  }}
  const months = [...mMap.keys()].sort();
  if (state.trendMode === "line") {{
    const yCost = months.map(m => mMap.get(m).cost / 10000);
    let acc = 0;
    const yCum = yCost.map(v => (acc += v));
    Plotly.newPlot("chartMonthly", [
      {{
        type: "bar", name: "月度成本(万泰铢)", x: months, y: yCost,
        marker: {{ color: "#0f766e", opacity: 0.85 }},
        hovertemplate: "%{{x}}<br>月度成本: %{{y:,.1f}} 万泰铢<extra></extra>"
      }},
      {{
        type: "scatter", mode: "lines+markers", name: "累计成本(万泰铢)", x: months, y: yCum, yaxis: "y2",
        line: {{ color: "#f59e0b", width: 2.5 }}, marker: {{ size: 5 }},
        hovertemplate: "%{{x}}<br>累计成本: %{{y:,.1f}} 万泰铢<extra></extra>"
      }}
    ], plotLayout({{
      yaxis: {{ title: "月度成本（万泰铢）", gridcolor: state.theme==="dark" ? "#1e293b" : "#e2e8f0" }},
      yaxis2: {{ title: "累计成本（万泰铢）", overlaying: "y", side: "right", showgrid: false }},
      legend: {{ orientation: "h", y: 1.12, x: 0 }},
      margin: {{ l: 64, r: 64, t: 28, b: 44 }},
    }}), {{ responsive: true, displayModeBar: false }});
  }} else {{
    const traces = [
      ["基础台班费", "base", "#0f766e"],
      ["加班费", "ot", "#f59e0b"],
      ["进出场/移动费", "extra", "#8b5cf6"],
      ["增值税7%", "vat", "#0284c7"],
      ["预扣税", "wht", "#64748b"],
    ].map(([name, key, color]) => ({{
      type: "bar", name, x: months,
      y: months.map(m => mMap.get(m)[key] / 10000),
      marker: {{ color }},
      hovertemplate: `%{{x}}<br>${{name}}: %{{y:,.1f}} 万泰铢<extra></extra>`
    }}));
    Plotly.newPlot("chartMonthly", traces, plotLayout({{
      barmode: "stack",
      yaxis: {{ title: "成本构成（万泰铢）", gridcolor: state.theme==="dark" ? "#1e293b" : "#e2e8f0" }},
      legend: {{ orientation: "h", y: 1.12, x: 0 }},
      margin: {{ l: 64, r: 24, t: 28, b: 44 }},
    }}), {{ responsive: true, displayModeBar: false }});
  }}

  // 2. 机具种类 Top15
  const kMap = new Map();
  for (const r of rows) {{
    const o = kMap.get(r[2]) || {{ cost:0, cnt:0, rates:[] }};
    o.cost += r[13]; o.cnt += 1;
    if (r[6] > 0) o.rates.push(r[6]);
    kMap.set(r[2], o);
  }}
  const topKinds = [...kMap.entries()].sort((a,b) => b[1].cost - a[1].cost).slice(0, 15).reverse();
  Plotly.newPlot("chartKindsTop", [{{
    type: "bar", orientation: "h",
    y: topKinds.map(d => d[0]),
    x: topKinds.map(d => d[1].cost / 10000),
    customdata: topKinds.map(d => [d[1].cnt, median(d[1].rates) || 0]),
    marker: {{ color: "#0284c7" }},
    text: topKinds.map(d => fmtNum(d[1].cost / 10000, 1) + "万"),
    textposition: "outside",
    hovertemplate: "%{{y}}<br>成本: %{{x:,.1f}} 万泰铢<br>记录数: %{{customdata[0]}} 条<br>台班中位价: ฿%{{customdata[1]:,.0f}}<extra></extra>"
  }}], plotLayout({{
    xaxis: {{ title: "成本金额（万泰铢）" }},
    margin: {{ l: 110, r: 58, t: 16, b: 42 }},
  }}), {{ responsive: true, displayModeBar: false }});

  // 3. 费用构成环形图
  let baseSum=0, otSum=0, extraSum=0, vatSum=0, whtSum=0;
  for (const r of rows) {{
    baseSum += Math.max(0, r[10] - r[8] - r[9]);
    otSum += r[8]; extraSum += r[9]; vatSum += r[11]; whtSum += r[12];
  }}
  Plotly.newPlot("chartCostBreak", [{{
    type: "pie", hole: 0.48,
    labels: ["基础台班费", "加班费", "进出场/移动费", "增值税7%", "预扣税合计"],
    values: [baseSum, otSum, extraSum, vatSum, whtSum],
    marker: {{ colors: ["#0f766e", "#f59e0b", "#8b5cf6", "#0284c7", "#64748b"] }},
    textinfo: "label+percent",
    hovertemplate: "%{{label}}<br>金额: ฿%{{value:,.0f}} (%{{percent}})<extra></extra>"
  }}], plotLayout({{
    showlegend: true,
    legend: {{ orientation: "h", y: -0.06 }},
    margin: {{ l: 20, r: 20, t: 20, b: 40 }},
  }}), {{ responsive: true, displayModeBar: false }});

  // 4. 重点项目 × 月份热力图
  const pTot = new Map();
  for (const r of rows) pTot.set(r[1], (pTot.get(r[1]) || 0) + r[13]);
  const topProjs = [...pTot.entries()].sort((a,b) => b[1] - a[1]).slice(0, 15).map(d => d[0]).reverse();
  const z = topProjs.map(p => months.map(m => {{
    let s = 0;
    for (const r of rows) if (r[1] === p && r[5] === m) s += r[13];
    return Math.round(s / 10000 * 10) / 10;
  }}));
  Plotly.newPlot("chartHeatmap", [{{
    type: "heatmap", x: months, y: topProjs, z,
    colorscale: "YlGnBu",
    colorbar: {{ title: "万泰铢" }},
    hovertemplate: "项目: %{{y}}<br>月份: %{{x}}<br>成本: %{{z:,.1f}} 万泰铢<extra></extra>"
  }}], plotLayout({{
    margin: {{ l: 135, r: 20, t: 16, b: 44 }},
  }}), {{ responsive: true, displayModeBar: false }});
}}

function renderProjectsTab(rows) {{
  const totalCost = rows.reduce((s, r) => s + r[13], 0) || 1;
  const pMap = new Map();
  for (const r of rows) {{
    let o = pMap.get(r[1]);
    if (!o) {{
      o = {{ code: r[0], name: r[1], cost:0, settle:0, ot:0, kinds: new Map(), yms: new Set(), cnt:0 }};
      pMap.set(r[1], o);
    }}
    o.cost += r[13]; o.settle += r[10]; o.ot += r[8]; o.cnt += 1;
    o.kinds.set(r[2], (o.kinds.get(r[2]) || 0) + r[13]);
    if (r[5]) o.yms.add(r[5]);
  }}
  const allProjs = [...pMap.values()].sort((a,b) => b.cost - a.cost);

  // Top 20 bar
  const top20 = allProjs.slice(0, 20).reverse();
  const el = document.getElementById("chartProjRank");
  Plotly.newPlot(el, [{{
    type: "bar", orientation: "h",
    y: top20.map(d => d.name),
    x: top20.map(d => d.cost / 10000),
    marker: {{ color: top20.map(d => d.name === state.drillProject ? "#f59e0b" : "#0f766e") }},
    text: top20.map(d => fmtNum(d.cost / 10000, 1) + "万"),
    textposition: "outside",
    hovertemplate: "%{{y}}<br>成本金额: %{{x:,.1f}} 万泰铢<extra></extra>"
  }}], plotLayout({{
    xaxis: {{ title: "成本金额（万泰铢）" }},
    margin: {{ l: 130, r: 58, t: 14, b: 42 }},
  }}), {{ responsive: true, displayModeBar: false }});

  el.on("plotly_click", ev => {{
    if (ev.points && ev.points[0]) {{
      state.drillProject = ev.points[0].y;
      renderProjectsTab(rows);
    }}
  }});

  // Table
  const q = (document.getElementById("projSearch").value || "").trim().toLowerCase();
  const tbody = document.querySelector("#tblProjects tbody");
  const filtered = allProjs.filter(d => !q || d.name.toLowerCase().includes(q) || d.code.toLowerCase().includes(q));
  tbody.innerHTML = filtered.map(d => {{
    const topK = [...d.kinds.entries()].sort((a,b) => b[1] - a[1])[0];
    const otPct = d.settle > 0 ? d.ot / d.settle * 100 : 0;
    const badgeCls = otPct >= 15 ? "danger" : (otPct >= 10 ? "warn" : "");
    const sel = d.name === state.drillProject ? "selected" : "";
    return `<tr class="clickable ${{sel}}" data-proj="${{d.name.replace(/"/g, '&quot;')}}">
      <td>${{d.name}}</td>
      <td class="num"><b>${{fmtWan(d.cost)}}</b></td>
      <td class="num">${{fmtNum(d.cost / totalCost * 100, 1)}}%</td>
      <td class="num"><span class="badge ${{badgeCls}}">${{fmtNum(otPct, 1)}}%</span></td>
      <td class="num">${{d.kinds.size}}</td>
      <td class="num">${{topK ? topK[0] : "-"}}</td>
      <td class="num">${{d.yms.size}}</td>
    </tr>`;
  }}).join("");

  tbody.querySelectorAll("tr").forEach(tr => {{
    tr.onclick = () => {{
      state.drillProject = tr.dataset.proj;
      renderProjectsTab(rows);
    }};
  }});

  if (!pMap.has(state.drillProject) && allProjs.length) {{
    state.drillProject = allProjs[0].name;
  }}
  renderDrillProjectBlocks(allProjs);
  renderProjectDrill();
}}

function renderProjectDrill() {{
  const pName = state.drillProject;
  const rows = RAW.records.filter(r => r[1] === pName && (state.year === "ALL" || r[5].startsWith(state.year)));
  document.getElementById("drillTitle").textContent = `③ 单项目机具使用深度画像 — ${{pName || "未选择"}}`;

  let cost=0, settle=0, ot=0;
  const sups = new Set(), kinds = new Set(), yms = new Set();
  for (const r of rows) {{
    cost += r[13]; settle += r[10]; ot += r[8];
    sups.add(r[4]); kinds.add(r[2]); if (r[5]) yms.add(r[5]);
  }}
  const otPct = settle > 0 ? ot / settle * 100 : 0;
  document.getElementById("drillKpis").innerHTML = `
    <div class="kpi"><div class="l">项目机具总成本</div><div class="v">${{fmtWan(cost)}} <span style="font-size:12px;">万</span></div><div class="u">฿ ${{fmtNum(cost,0)}}</div></div>
    <div class="kpi c2"><div class="l">项目结算费用</div><div class="v">${{fmtWan(settle)}} <span style="font-size:12px;">万</span></div><div class="u">${{fmtInt(rows.length)}} 条结算记录</div></div>
    <div class="kpi c3"><div class="l">项目加班费</div><div class="v">${{fmtWan(ot)}} <span style="font-size:12px;">万</span></div><div class="u">占结算费用 ${{fmtNum(otPct,1)}}%</div></div>
    <div class="kpi c4"><div class="l">机具种数 / 出租单位</div><div class="v">${{kinds.size}} <span style="font-size:12px;">种</span></div><div class="u">${{sups.size}} 家单位 · ${{yms.size}} 个月</div></div>
  `;

  // 项目月度曲线
  const mMap = new Map();
  for (const r of rows) {{
    if (!r[5]) continue;
    mMap.set(r[5], (mMap.get(r[5]) || 0) + r[13]);
  }}
  const ms = [...mMap.keys()].sort();
  let acc = 0;
  const yM = ms.map(m => mMap.get(m) / 10000);
  const yAcc = yM.map(v => (acc += v));
  Plotly.newPlot("chartDrillMonthly", [
    {{ type: "bar", name: "当月成本(万)", x: ms, y: yM, marker: {{ color: "#0f766e" }} }},
    {{ type: "scatter", mode: "lines+markers", name: "累计成本(万)", x: ms, y: yAcc, yaxis: "y2", line: {{ color: "#f59e0b", width: 2.2 }} }}
  ], plotLayout({{
    title: {{ text: "项目月度机具费曲线", font: {{ size: 13.5 }} }},
    yaxis: {{ title: "当月(万泰铢)" }},
    yaxis2: {{ title: "累计(万泰铢)", overlaying: "y", side: "right", showgrid: false }},
    legend: {{ orientation: "h", y: 1.15 }},
    margin: {{ l: 58, r: 58, t: 46, b: 40 }},
  }}), {{ responsive: true, displayModeBar: false }});

  // 项目主要机具类型
  const kMap = new Map();
  for (const r of rows) kMap.set(r[2], (kMap.get(r[2]) || 0) + r[13]);
  const topK = [...kMap.entries()].sort((a,b) => b[1] - a[1]).slice(0, 10).reverse();
  Plotly.newPlot("chartDrillKinds", [{{
    type: "bar", orientation: "h",
    y: topK.map(d => d[0]), x: topK.map(d => d[1] / 10000),
    marker: {{ color: "#0284c7" }},
    text: topK.map(d => fmtNum(d[1] / 10000, 1) + "万"),
    textposition: "outside",
  }}], plotLayout({{
    title: {{ text: "项目主要使用机具类型 Top 10", font: {{ size: 13.5 }} }},
    xaxis: {{ title: "成本金额（万泰铢）" }},
    margin: {{ l: 100, r: 54, t: 46, b: 40 }},
  }}), {{ responsive: true, displayModeBar: false }});

  // 项目机具×型号明细表
  const dMap = new Map();
  for (const r of rows) {{
    const key = r[2] + "||" + r[3];
    const o = dMap.get(key) || {{ kind: r[2], spec: r[3], cnt:0, qty:0, rates:[], ot:0, cost:0 }};
    o.cnt += 1; o.qty += r[7]; if (r[6] > 0) o.rates.push(r[6]); o.ot += r[8]; o.cost += r[13];
    dMap.set(key, o);
  }}
  const list = [...dMap.values()].sort((a,b) => b.cost - a.cost);
  document.getElementById("drillTableHint").textContent = `共 ${{list.length}} 项机具规格组合`;
  document.querySelector("#tblDrillDetail tbody").innerHTML = list.map(o => `<tr>
    <td><b>${{o.kind}}</b></td>
    <td>${{o.spec}}</td>
    <td class="num">${{o.cnt}}</td>
    <td class="num">${{fmtNum(o.qty, 1)}}</td>
    <td class="num">${{o.rates.length ? "฿" + fmtNum(median(o.rates), 0) : "-"}}</td>
    <td class="num">${{fmtNum(o.ot, 0)}}</td>
    <td class="num"><b>${{fmtNum(o.cost, 0)}}</b></td>
    <td class="num">${{cost > 0 ? fmtNum(o.cost / cost * 100, 1) + "%" : "-"}}</td>
  </tr>`).join("");
}}

function renderPriceDetail() {{
  const kind = state.priceKind;
  const rows = RAW.records.filter(r => r[2] === kind && (state.year === "ALL" || r[5].startsWith(state.year)));
  const rates = rows.filter(r => r[6] > 0).map(r => r[6]);
  const dailies = rows.filter(r => r[14] > 0).map(r => r[14]);
  const monthlies = rows.filter(r => r[15] > 0).map(r => r[15]);
  const otRates = rows.filter(r => r[16] > 0).map(r => r[16]);
  const totalCost = rows.reduce((s, r) => s + r[13], 0);

  document.getElementById("priceKpis").innerHTML = `
    <div class="kpi"><div class="l">${{kind}} 累计成本</div><div class="v">${{fmtWan(totalCost)}} <span style="font-size:12px;">万</span></div><div class="u">${{fmtInt(rows.length)}} 条记录</div></div>
    <div class="kpi c2"><div class="l">台班费中位价</div><div class="v">${{rates.length ? "฿" + fmtNum(median(rates), 0) : "-"}}</div><div class="u">区间：${{rates.length ? fmtNum(Math.min(...rates),0) + " ~ " + fmtNum(Math.max(...rates),0) : "-"}}</div></div>
    <div class="kpi c4"><div class="l">日租 / 月租中位价</div><div class="v">${{dailies.length ? "฿" + fmtNum(median(dailies), 0) : (monthlies.length ? "฿" + fmtNum(median(monthlies), 0) : "-")}}</div><div class="u">日租 ${{dailies.length}} 条 · 月租 ${{monthlies.length}} 条</div></div>
    <div class="kpi c3"><div class="l">加班单价中位</div><div class="v">${{otRates.length ? "฿" + fmtNum(median(otRates), 0) + "/h" : "-"}}</div><div class="u">${{otRates.length}} 条有备注加班单价</div></div>
  `;

  // 1. 按型号规格箱线图（Top 10 型号）
  const specCnt = new Map();
  for (const r of rows) if (r[6] > 0) specCnt.set(r[3], (specCnt.get(r[3]) || 0) + 1);
  const topSpecs = [...specCnt.entries()].sort((a,b) => b[1] - a[1]).slice(0, 10).map(d => d[0]);
  const boxTraces = topSpecs.map(sp => ({{
    type: "box", name: sp.length > 14 ? sp.slice(0,14) + "…" : sp,
    y: rows.filter(r => r[3] === sp && r[6] > 0).map(r => r[6]),
    boxpoints: "outliers",
    marker: {{ color: "#0f766e" }},
  }}));
  Plotly.newPlot("chartPriceBox", boxTraces, plotLayout({{
    title: {{ text: `${{kind}} 各主要型号规格台班费分布（箱线图）`, font: {{ size: 13.5 }} }},
    yaxis: {{ title: "台班费（泰铢）" }},
    showlegend: false,
    margin: {{ l: 64, r: 20, t: 46, b: 70 }},
  }}), {{ responsive: true, displayModeBar: false }});

  // 2. 月度单价走势（中位价 + 均值）
  const mRates = new Map();
  for (const r of rows) {{
    if (!r[5] || r[6] <= 0) continue;
    const arr = mRates.get(r[5]) || [];
    arr.push(r[6]);
    mRates.set(r[5], arr);
  }}
  const ms = [...mRates.keys()].sort();
  Plotly.newPlot("chartPriceTrend", [
    {{
      type: "scatter", mode: "lines+markers", name: "台班费中位价",
      x: ms, y: ms.map(m => median(mRates.get(m))),
      line: {{ color: "#0284c7", width: 2.5 }}
    }},
    {{
      type: "scatter", mode: "lines+markers", name: "台班费均价",
      x: ms, y: ms.map(m => mRates.get(m).reduce((a,b)=>a+b,0) / mRates.get(m).length),
      line: {{ color: "#f59e0b", width: 2, dash: "dot" }}
    }}
  ], plotLayout({{
    title: {{ text: `${{kind}} 租赁单价月度走势`, font: {{ size: 13.5 }} }},
    yaxis: {{ title: "台班费（泰铢）" }},
    legend: {{ orientation: "h", y: 1.14 }},
    margin: {{ l: 64, r: 20, t: 46, b: 44 }},
  }}), {{ responsive: true, displayModeBar: false }});

  // 3. 不同项目该机具中位单价对比（Top 15 项目按记录数）
  const pRates = new Map();
  for (const r of rows) {{
    if (r[6] <= 0) continue;
    const arr = pRates.get(r[1]) || [];
    arr.push(r[6]);
    pRates.set(r[1], arr);
  }}
  const pList = [...pRates.entries()]
    .map(([p, arr]) => ({{ p, med: median(arr), cnt: arr.length }}))
    .sort((a,b) => b.med - a.med)
    .slice(0, 18);
  Plotly.newPlot("chartPriceByProj", [{{
    type: "bar",
    x: pList.map(d => d.p),
    y: pList.map(d => d.med),
    customdata: pList.map(d => d.cnt),
    marker: {{ color: "#14b8a6" }},
    text: pList.map(d => "฿" + fmtNum(d.med, 0)),
    textposition: "outside",
    hovertemplate: "%{{x}}<br>台班费中位价: ฿%{{y:,.0f}}<br>样本数: %{{customdata}} 条<extra></extra>"
  }}], plotLayout({{
    title: {{ text: `${{kind}} 在各项目的台班费中位价对比（横向比价）`, font: {{ size: 13.5 }} }},
    yaxis: {{ title: "台班费中位价（泰铢）" }},
    margin: {{ l: 64, r: 20, t: 46, b: 86 }},
  }}), {{ responsive: true, displayModeBar: false }});
}}

function renderPriceTable(rows) {{
  const map = new Map();
  for (const r of rows) {{
    const key = r[2] + "||" + r[3];
    let o = map.get(key);
    if (!o) {{
      o = {{ kind: r[2], spec: r[3], cnt:0, projs: new Set(), rates:[], daily:[], monthly:[], ot:[], cost:0 }};
      map.set(key, o);
    }}
    o.cnt += 1; o.projs.add(r[1]); o.cost += r[13];
    if (r[6] > 0) o.rates.push(r[6]);
    if (r[14] > 0) o.daily.push(r[14]);
    if (r[15] > 0) o.monthly.push(r[15]);
    if (r[16] > 0) o.ot.push(r[16]);
  }}
  const q = (document.getElementById("priceSearch").value || "").trim().toLowerCase();
  const list = [...map.values()]
    .filter(o => !q || o.kind.toLowerCase().includes(q) || o.spec.toLowerCase().includes(q))
    .sort((a,b) => b.cost - a.cost)
    .slice(0, 200);

  document.querySelector("#tblPriceMatrix tbody").innerHTML = list.map(o => `<tr class="clickable" data-kind="${{o.kind.replace(/"/g, '&quot;')}}">
    <td><b>${{o.kind}}</b></td>
    <td>${{o.spec}}</td>
    <td class="num">${{o.cnt}}</td>
    <td class="num">${{o.projs.size}}</td>
    <td class="num">${{o.rates.length ? fmtNum(Math.min(...o.rates), 0) : "-"}}</td>
    <td class="num"><b>${{o.rates.length ? fmtNum(median(o.rates), 0) : "-"}}</b></td>
    <td class="num">${{o.rates.length ? fmtNum(Math.max(...o.rates), 0) : "-"}}</td>
    <td class="num">${{o.daily.length ? fmtNum(median(o.daily), 0) : "-"}}</td>
    <td class="num">${{o.monthly.length ? fmtNum(median(o.monthly), 0) : "-"}}</td>
    <td class="num">${{o.ot.length ? fmtNum(median(o.ot), 0) : "-"}}</td>
    <td class="num"><b>${{fmtWan(o.cost)}}</b></td>
  </tr>`).join("");

  document.querySelectorAll("#tblPriceMatrix tbody tr").forEach(tr => {{
    tr.onclick = () => {{
      state.priceKind = tr.dataset.kind;
      document.getElementById("priceKindSelect").value = state.priceKind;
      renderPriceDetail();
      window.scrollTo({{ top: 180, behavior: "smooth" }});
    }};
  }});
}}

function renderDiagTab(rows) {{
  // 1. 项目加班费金额与占比
  const pMap = new Map();
  for (const r of rows) {{
    const o = pMap.get(r[1]) || {{ name: r[1], settle:0, ot:0 }};
    o.settle += r[10]; o.ot += r[8];
    pMap.set(r[1], o);
  }}
  const otList = [...pMap.values()].filter(d => d.ot > 0).sort((a,b) => b.ot - a.ot).slice(0, 15);
  Plotly.newPlot("chartOvertimeProj", [
    {{
      type: "bar", name: "加班费(万泰铢)", x: otList.map(d => d.name), y: otList.map(d => d.ot / 10000),
      marker: {{ color: otList.map(d => (d.settle>0 && d.ot/d.settle>=0.15) ? "#ef4444" : "#f59e0b") }},
    }},
    {{
      type: "scatter", mode: "lines+markers", name: "占结算费用%", yaxis: "y2",
      x: otList.map(d => d.name), y: otList.map(d => d.settle > 0 ? d.ot / d.settle * 100 : 0),
      line: {{ color: "#0284c7", width: 2.2 }}
    }}
  ], plotLayout({{
    yaxis: {{ title: "加班费（万泰铢）" }},
    yaxis2: {{ title: "占结算费用(%)", overlaying: "y", side: "right", showgrid: false }},
    legend: {{ orientation: "h", y: 1.12 }},
    margin: {{ l: 58, r: 54, t: 30, b: 92 }},
  }}), {{ responsive: true, displayModeBar: false }});

  // 2. 出租单位 Top 15
  const totalCost = rows.reduce((s, r) => s + r[13], 0) || 1;
  const sMap = new Map();
  for (const r of rows) {{
    let o = sMap.get(r[4]);
    if (!o) {{ o = {{ name: r[4], cost:0, cnt:0, projs: new Set(), kinds: new Map() }}; sMap.set(r[4], o); }}
    o.cost += r[13]; o.cnt += 1; o.projs.add(r[1]);
    o.kinds.set(r[2], (o.kinds.get(r[2]) || 0) + r[13]);
  }}
  const sups = [...sMap.values()].sort((a,b) => b.cost - a.cost);
  const topSup = sups.slice(0, 15).reverse();
  Plotly.newPlot("chartSuppliers", [{{
    type: "bar", orientation: "h",
    y: topSup.map(d => d.name.length > 18 ? d.name.slice(0,18) + "…" : d.name),
    x: topSup.map(d => d.cost / 10000),
    customdata: topSup.map(d => [d.name, d.projs.size, d.cnt]),
    marker: {{ color: "#8b5cf6" }},
    text: topSup.map(d => fmtNum(d.cost / 10000, 1) + "万"),
    textposition: "outside",
    hovertemplate: "%{{customdata[0]}}<br>成本: %{{x:,.1f}} 万泰铢<br>合作项目: %{{customdata[1]}} 个 · %{{customdata[2]}} 次<extra></extra>"
  }}], plotLayout({{
    xaxis: {{ title: "成本金额（万泰铢）" }},
    margin: {{ l: 150, r: 58, t: 16, b: 42 }},
  }}), {{ responsive: true, displayModeBar: false }});

  // 3. 出租单位表
  const q = (document.getElementById("supSearch").value || "").trim().toLowerCase();
  document.querySelector("#tblSuppliers tbody").innerHTML = sups
    .filter(d => !q || d.name.toLowerCase().includes(q))
    .slice(0, 120)
    .map(d => {{
      const topK = [...d.kinds.entries()].sort((a,b) => b[1] - a[1]).slice(0, 2).map(x => x[0]).join("、");
      return `<tr>
        <td>${{d.name}}</td>
        <td class="num"><b>${{fmtWan(d.cost)}}</b></td>
        <td class="num">${{fmtNum(d.cost / totalCost * 100, 1)}}%</td>
        <td class="num">${{d.projs.size}}</td>
        <td class="num">${{d.cnt}}</td>
        <td>${{topK || "-"}}</td>
      </tr>`;
    }}).join("");

  renderTopRecords(rows);
}}

function renderTopRecords(rows) {{
  const q = (document.getElementById("detailSearch").value || "").trim().toLowerCase();
  const list = rows
    .filter(r => !q || (r[1]+r[2]+r[3]+r[4]+r[5]).toLowerCase().includes(q))
    .sort((a,b) => b[13] - a[13])
    .slice(0, 150);
  document.querySelector("#tblTopRecords tbody").innerHTML = list.map(r => `<tr>
    <td>${{r[5] || "-"}}</td>
    <td>${{r[1]}}</td>
    <td><b>${{r[2]}}</b></td>
    <td>${{r[3]}}</td>
    <td>${{r[4]}}</td>
    <td class="num">${{r[6] ? fmtNum(r[6], 0) : "-"}}</td>
    <td class="num">${{fmtNum(r[7], 1)}}</td>
    <td class="num">${{fmtNum(r[8], 0)}}</td>
    <td class="num"><b>${{fmtNum(r[13], 0)}}</b></td>
  </tr>`).join("");
}}

function renderAll() {{
  renderGlobalProjectBlocks();
  const rows = getFiltered();
  renderGlobalKpis(rows);
  renderOverview(rows);
  renderProjectsTab(rows);
  renderPriceDetail();
  renderPriceTable(rows);
  renderDiagTab(rows);
}}

initSelectors();
applyTheme(state.theme);
</script>
</body>
</html>
"""


def sync_to_portal(html_path: Path) -> Path | None:
    if PORTAL_HTML_DIR.exists():
        target = PORTAL_HTML_DIR / PORTAL_HTML_NAME
        shutil.copy2(html_path, target)
        print(f"已同步 HTML 到看板目录: {target}")
        return target
    return None


def run_report(excel_path: Path | None = None, output_dir: Path | None = None) -> Path:
    ensure_data_dirs()
    excel_path = Path(excel_path) if excel_path else find_latest_summary()
    output_dir = Path(output_dir or REPORT_DIR)
    output_dir.mkdir(parents=True, exist_ok=True)
    print(f"使用标准汇总: {excel_path}")

    df, _ = load_summary_dataframe(excel_path)
    kpis = kpi_cards(df)
    print(
        f"读取 {kpis['记录数']} 行 | 成本合计 {kpis['费用合计_泰铢']:,.2f} 泰铢 | "
        f"项目 {kpis['项目数']} 个 | 机具 {kpis['机具种类数']} 种 | 出租单位 {kpis['出租单位数']} 家"
    )

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    html_path = output_dir / f"机具租赁费用分析报告_{ts}.html"

    payload = build_dashboard_payload(df, kpis, excel_path.name)
    html_content = render_html_dashboard(payload)
    html_path.write_text(html_content, encoding="utf-8")

    sync_to_portal(html_path)

    # 仅保留最新 HTML 看板，并清理历史遗留的 Excel 统计汇总文件
    html_files = sorted(glob.glob(str(output_dir / "机具租赁费用分析报告_*.html")))
    for old in html_files[:-1]:
        try:
            os.remove(old)
        except Exception:
            pass
    for old_xlsx in glob.glob(str(output_dir / "机具租赁统计汇总_*.xlsx")):
        try:
            os.remove(old_xlsx)
        except Exception:
            pass

    print("=" * 60)
    print(f"HTML 看板: {html_path}")
    print("=" * 60)
    return html_path


def main(argv=None):
    run_report()
