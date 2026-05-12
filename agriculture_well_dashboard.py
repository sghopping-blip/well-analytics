"""
agriculture_well_dashboard.py
==============================
Generates AgricultureWellAnalyticsDashboard.xlsx from
AgricultureWellCompletionReport.csv (produced by well_completion_analysis.py).

Output : AgricultureWellAnalyticsDashboard.xlsx  (same folder as input CSV)
Python : 3.11+
Deps   : pandas, openpyxl
"""

from __future__ import annotations

import logging
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

# ---------------------------------------------------------------------------
# USER CONFIGURATION
# ---------------------------------------------------------------------------

INPUT_CSV_PATH: Path = Path(r"C:\Users\shopping\python\AgricultureWellCompletionReport.csv")
OUTPUT_DIR: Path | None = None
OUTPUT_FILENAME: str = "AgricultureWellAnalyticsDashboard.xlsx"

# ---------------------------------------------------------------------------
# COLUMN NAMES
# ---------------------------------------------------------------------------

COL_COUNTY    = "COUNTYNAME"
COL_USE       = "PLANNEDUSEFORMERUSE"
COL_DATE_WORK = "DATEWORKENDED"
COL_DATE_RECV = "RECEIVEDDATE"
COL_DRILL     = "TOTALDRILLDEPTH"
COL_COMPLETED = "TOTALCOMPLETEDDEPTH"
COL_STATIC    = "STATICWATERLEVEL"
COL_YIELD     = "WELLYIELD"
COL_YIELD_UNIT= "WELLYIELDUNITOFMEASURE"

NUMERIC_COLS  = (COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD)
DATE_COLS     = (COL_DATE_WORK, COL_DATE_RECV)

DEPTH_CAP_FT  = 10_000.0
STATIC_CAP_FT = 5_000.0
YIELD_CAP_GPM = 40_000.0

# ---------------------------------------------------------------------------
# DESIGN TOKENS
# ---------------------------------------------------------------------------

C_NAVY       = "FF1B3A6B"
C_STEEL      = "FF2E6DA4"
C_TEAL       = "FF0D7377"
C_LIGHT_BLUE = "FFD6E8F7"
C_GOLD       = "FFB8860B"
C_WHITE      = "FFFFFFFF"
C_NEAR_WHITE = "FFF5F7FA"
C_DARK_GREY  = "FF404040"
C_MID_GREY   = "FF888888"
C_BORDER     = "FFB0BEC5"
FONT_NAME    = "Arial"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger(__name__)


# ===========================================================================
# STYLE HELPERS
# ===========================================================================

def _font(bold=False, size=10, color=C_DARK_GREY, italic=False):
    return Font(name=FONT_NAME, bold=bold, size=size, color=color, italic=italic)

def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _border(color=C_BORDER):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def _thick_bottom(top_color=C_BORDER, bottom_color=C_NAVY):
    return Border(left=Side(style="thin", color=top_color),
                  right=Side(style="thin", color=top_color),
                  top=Side(style="thin", color=top_color),
                  bottom=Side(style="medium", color=bottom_color))

def style_header_row(ws, row, ncols, bg=C_NAVY, fg=C_WHITE, size=10):
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        c.font = _font(bold=True, size=size, color=fg)
        c.fill = _fill(bg)
        c.alignment = _align(h="center")
        c.border = _border(color=bg)

def style_data_rows(ws, first_row, last_row, ncols):
    for r in range(first_row, last_row + 1):
        bg = C_LIGHT_BLUE if r % 2 == 0 else C_WHITE
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = _fill(bg)
            cell.font = _font(size=9)
            cell.alignment = _align(v="center")
            cell.border = _border()

def autosize(ws, min_w=8, max_w=42, pad=3):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        best = max((len(str(c.value or "")) for c in col), default=0)
        ws.column_dimensions[letter].width = min(max_w, max(min_w, best + pad))

def _na(value):
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    return value

def write_df(ws, df, start_row=1):
    for ri, row in enumerate(dataframe_to_rows(df, index=False, header=True), start=start_row):
        for ci, val in enumerate(row, start=1):
            ws.cell(row=ri, column=ci, value=_na(val))
    return start_row + len(df)


# ===========================================================================
# LOADING & CLEANING
# ===========================================================================

def load_csv(path):
    if not path.exists():
        raise FileNotFoundError(f"CSV not found: {path}")
    log.info("Loading %s  (%.1f MB)", path.name, path.stat().st_size / 1e6)
    df = pd.read_csv(path, encoding="utf-8-sig", low_memory=False)
    df.columns = [c.strip() for c in df.columns]
    log.info("Loaded %s rows x %s columns.", f"{len(df):,}", len(df.columns))
    return df

def validate_cols(df, required):
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise KeyError(f"Columns missing: {missing}")

def clean(raw):
    df = raw.copy()
    quality = {"invalid": {}, "nulls": {}, "dupes": 0}

    for col in (COL_COUNTY, COL_USE, COL_YIELD_UNIT):
        if col in df.columns:
            df[col] = (df[col].astype(str).str.strip().str.title()
                       .replace({"Nan": pd.NA, "None": pd.NA, "<Na>": pd.NA, "Nat": pd.NA}))

    for col in DATE_COLS:
        if col not in df.columns:
            continue
        before = int(df[col].isna().sum())
        df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=False)
        quality["invalid"][col] = int(df[col].isna().sum()) - before

    caps = {COL_DRILL: DEPTH_CAP_FT, COL_COMPLETED: DEPTH_CAP_FT,
            COL_STATIC: STATIC_CAP_FT, COL_YIELD: YIELD_CAP_GPM}
    for col in NUMERIC_COLS:
        if col not in df.columns:
            continue
        before = int(df[col].isna().sum())
        df[col] = pd.to_numeric(df[col], errors="coerce")
        df.loc[df[col] < 0, col] = pd.NA
        cap = caps.get(col)
        if cap:
            df.loc[df[col] > cap, col] = pd.NA
        quality["invalid"][col] = int(df[col].isna().sum()) - before

    if COL_DATE_WORK in df.columns:
        df["_YEAR"] = df[COL_DATE_WORK].dt.year.astype("Int64")

    key_fields = [COL_COUNTY, COL_USE, COL_DATE_WORK, COL_DATE_RECV,
                  COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD]
    for col in key_fields:
        if col in df.columns:
            quality["nulls"][col] = int(df[col].isna().sum())

    quality["dupes"] = int(df.duplicated().sum())
    log.info("Cleaning complete. Dupes: %s", quality["dupes"])
    return df, quality


# ===========================================================================
# AGGREGATIONS
# ===========================================================================

def agg_county(df):
    g = df.groupby(COL_COUNTY, dropna=True).agg(
        Well_Count          =(COL_COUNTY,    "count"),
        Avg_Drill_Depth     =(COL_DRILL,     "mean"),
        Avg_Completed_Depth =(COL_COMPLETED, "mean"),
        Avg_Static_WL       =(COL_STATIC,    "mean"),
        Avg_Yield_GPM       =(COL_YIELD,     "mean"),
        Median_Yield_GPM    =(COL_YIELD,     "median"),
    ).reset_index()
    g.columns = ["County","Well Count","Avg Drill Depth (ft)",
                 "Avg Completed Depth (ft)","Avg Static Water Level (ft)",
                 "Avg Yield (GPM)","Median Yield (GPM)"]
    for col in g.columns[2:]:
        g[col] = g[col].round(1)
    return g.sort_values("Well Count", ascending=False).reset_index(drop=True)

def agg_trends(df):
    if "_YEAR" not in df.columns:
        return pd.DataFrame()
    cur = datetime.now().year
    valid = df[(df["_YEAR"] >= 1900) & (df["_YEAR"] <= cur)]
    g = valid.groupby("_YEAR", dropna=True).agg(
        Record_Count   =("_YEAR",       "count"),
        Avg_Drill_Depth=(COL_DRILL,     "mean"),
        Avg_Yield_GPM  =(COL_YIELD,     "mean"),
    ).reset_index()
    g.columns = ["Year","Record Count","Avg Drill Depth (ft)","Avg Yield (GPM)"]
    g["Avg Drill Depth (ft)"] = g["Avg Drill Depth (ft)"].round(1)
    g["Avg Yield (GPM)"]      = g["Avg Yield (GPM)"].round(1)
    return g.sort_values("Year").reset_index(drop=True)

def agg_depth(df):
    rows = []
    for col, label in [(COL_DRILL,"Total Drill Depth (ft)"),
                       (COL_COMPLETED,"Total Completed Depth (ft)"),
                       (COL_STATIC,"Static Water Level (ft)")]:
        if col not in df.columns:
            continue
        s = df[col].dropna()
        if s.empty:
            continue
        rows.append({
            "Metric": label, "Count": int(len(s)),
            "Min": round(float(s.min()),1), "P25": round(float(s.quantile(.25)),1),
            "Median": round(float(s.median()),1), "Mean": round(float(s.mean()),1),
            "P75": round(float(s.quantile(.75)),1), "P90": round(float(s.quantile(.90)),1),
            "Max": round(float(s.max()),1), "Std Dev": round(float(s.std()),1),
        })
    return pd.DataFrame(rows)

def agg_yield(df):
    if COL_YIELD not in df.columns:
        return pd.DataFrame(), pd.DataFrame()
    cy = (df.groupby(COL_COUNTY, dropna=True)[COL_YIELD]
            .agg(["count","mean","median","max"]).reset_index())
    cy.columns = ["County","Well Count","Avg Yield (GPM)","Median Yield (GPM)","Max Yield (GPM)"]
    for col in ("Avg Yield (GPM)","Median Yield (GPM)","Max Yield (GPM)"):
        cy[col] = cy[col].round(1)
    cy = cy[cy["Well Count"] >= 3].sort_values("Avg Yield (GPM)", ascending=False).reset_index(drop=True)

    q1, q3 = df[COL_YIELD].quantile(.25), df[COL_YIELD].quantile(.75)
    fence = q3 + 3 * (q3 - q1)
    wanted = [c for c in [COL_COUNTY, COL_YIELD, COL_COMPLETED, COL_DATE_WORK] if c in df.columns]
    out = df[df[COL_YIELD] > fence][wanted].sort_values(COL_YIELD, ascending=False).head(50).copy()
    rename = {COL_COUNTY:"County", COL_YIELD:"Yield (GPM)",
              COL_COMPLETED:"Completed Depth (ft)", COL_DATE_WORK:"Date Work Ended"}
    out.rename(columns={k:v for k,v in rename.items() if k in out.columns}, inplace=True)
    if "Yield (GPM)" in out.columns:
        out["Yield (GPM)"] = out["Yield (GPM)"].round(1)
    if "Date Work Ended" in out.columns:
        out["Date Work Ended"] = out["Date Work Ended"].dt.strftime("%Y-%m-%d").fillna("")
    return cy, out

def agg_quality(raw, quality):
    n = len(raw)
    rows = []
    for col in [COL_COUNTY, COL_USE, COL_DATE_WORK, COL_DATE_RECV,
                COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD]:
        if col not in raw.columns:
            continue
        nulls = quality["nulls"].get(col, int(raw[col].isna().sum()))
        errs  = quality["invalid"].get(col, 0)
        pct   = round(nulls / n * 100, 1) if n else 0
        rows.append({"Field": col, "Total Records": n, "Null / Missing": nulls,
                     "Missing %": pct, "Conversion Errors": errs,
                     "Completeness %": round(100 - pct, 1)})
    rows.append({"Field": "--- DUPLICATE ROWS ---", "Total Records": n,
                 "Null / Missing": quality["dupes"],
                 "Missing %": round(quality["dupes"] / n * 100, 1) if n else 0,
                 "Conversion Errors": 0, "Completeness %": ""})
    return pd.DataFrame(rows)


# ===========================================================================
# SHEET BUILDERS
# ===========================================================================

def build_executive_summary(wb, df, raw, quality):
    ws = wb["Executive_Summary"]
    ws.sheet_view.showGridLines = False
    log.info("  Executive_Summary")

    ws.merge_cells("A1:M1")
    ws["A1"] = "CALIFORNIA AGRICULTURE WELL COMPLETION REPORT"
    ws["A1"].font = _font(bold=True, size=20, color=C_WHITE)
    ws["A1"].fill = _fill(C_NAVY)
    ws["A1"].alignment = _align(h="center")
    ws.row_dimensions[1].height = 40

    ws.merge_cells("A2:M2")
    ws["A2"] = "Agriculture & Animal Well Analytics   Executive Summary Dashboard"
    ws["A2"].font = _font(size=12, color=C_WHITE, italic=True)
    ws["A2"].fill = _fill(C_STEEL)
    ws["A2"].alignment = _align(h="center")
    ws.row_dimensions[2].height = 24

    ws.merge_cells("A3:M3")
    ws["A3"] = (f"Generated: {datetime.now():%B %d, %Y  %H:%M}"
                f"   |   Source: AgricultureWellCompletionReport.csv")
    ws["A3"].font = _font(size=9, color=C_MID_GREY, italic=True)
    ws["A3"].alignment = _align(h="center")
    ws.row_dimensions[3].height = 14
    ws.row_dimensions[4].height = 10

    n          = len(raw)
    n_counties = int(df[COL_COUNTY].nunique())
    avg_drill  = df[COL_DRILL].mean()
    med_drill  = df[COL_DRILL].median()
    avg_comp   = df[COL_COMPLETED].mean()
    avg_static = df[COL_STATIC].mean()
    avg_yield  = df[COL_YIELD].mean()
    min_date   = df[COL_DATE_WORK].min() if COL_DATE_WORK in df.columns else None
    max_date   = df[COL_DATE_WORK].max() if COL_DATE_WORK in df.columns else None
    date_str   = (f"{min_date:%b %Y} - {max_date:%b %Y}"
                  if pd.notna(min_date) and pd.notna(max_date) else "N/A")
    total_nulls = sum(quality["nulls"].values())
    total_cells = n * len(quality["nulls"])
    miss_pct    = round(total_nulls / total_cells * 100, 1) if total_cells else 0

    def fnum(v, d=1):
        return "N/A" if pd.isna(v) else f"{v:,.{d}f}"

    kpis = [
        ("Total Records",          f"{n:,}",           "filtered agriculture / animal wells", C_NAVY),
        ("Counties Represented",   str(n_counties),    "of 58 California counties",           C_STEEL),
        ("Avg Drill Depth",        fnum(avg_drill),    "feet below surface",                  C_TEAL),
        ("Median Drill Depth",     fnum(med_drill),    "feet  50th percentile",               C_TEAL),
        ("Avg Completed Depth",    fnum(avg_comp),     "feet below surface",                  C_STEEL),
        ("Avg Static Water Level", fnum(avg_static),   "feet",                                C_STEEL),
        ("Avg Well Yield",         fnum(avg_yield),    "gallons per minute (GPM)",            C_TEAL),
        ("Date Range",             date_str,           "earliest to latest work-end date",    C_NAVY),
        ("Missing Data",           f"{miss_pct}%",     "across 8 key analytical fields",      C_GOLD),
    ]

    for i, (label, value, sub, accent) in enumerate(kpis):
        col = 2 + i
        for row, val, bold, size, fill_c in [
            (5, label.upper(), True,  8,  C_NEAR_WHITE),
            (6, value,         True,  17, C_WHITE),
            (7, sub,           False, 8,  C_NEAR_WHITE),
        ]:
            c = ws.cell(row=row, column=col)
            c.value     = val
            c.fill      = _fill(fill_c)
            c.alignment = _align(h="center", wrap=True)
            c.border    = _border(color=accent)
            if row == 6:
                c.font = Font(name=FONT_NAME, bold=True, size=17, color=accent)
            else:
                c.font = _font(bold=bold, size=size,
                               color=C_MID_GREY if not bold else C_DARK_GREY,
                               italic=(row == 7))

    for r in (5, 6, 7):
        ws.row_dimensions[r].height = 24
    ws.row_dimensions[8].height = 12

    def section_hdr(row, col, end_col, text):
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
        c = ws.cell(row=row, column=col)
        c.value = f"  {text}"
        c.font = _font(bold=True, size=11, color=C_WHITE)
        c.fill = _fill(C_NAVY)
        c.alignment = _align(h="left")
        c.border = _thick_bottom()
        ws.row_dimensions[row].height = 20

    section_hdr(9, 2, 5, "Top 10 Counties by Well Count")
    county_top10 = (df.groupby(COL_COUNTY, dropna=True).size()
                      .reset_index(name="Wells")
                      .sort_values("Wells", ascending=False)
                      .head(10).reset_index(drop=True))

    for ci, h in enumerate(["#","County","Well Count","% of Total"], start=2):
        c = ws.cell(row=10, column=ci)
        c.value = h; c.font = _font(bold=True, size=9, color=C_WHITE)
        c.fill = _fill(C_STEEL); c.alignment = _align(h="center"); c.border = _border(color=C_STEEL)

    for ri, (_, rd) in enumerate(county_top10.iterrows(), start=11):
        bg = C_LIGHT_BLUE if ri % 2 == 0 else C_WHITE
        for ci, val in enumerate([ri-10, rd[COL_COUNTY], int(rd["Wells"]),
                                   f"{rd['Wells']/n*100:.1f}%"], start=2):
            c = ws.cell(row=ri, column=ci)
            c.value = val; c.font = _font(size=9); c.fill = _fill(bg)
            c.alignment = _align(h="center" if ci != 3 else "left"); c.border = _border()

    section_hdr(9, 7, 12, "Workbook Contents")
    sheets_info = [
        ("Raw_Filtered_Data",    "Unmodified filtered input (102k rows)"),
        ("Clean_Analysis_Data",  "Cleaned, typed, capped dataset"),
        ("County_Analysis",      "County aggregations + bar chart"),
        ("Time_Trends",          "Annual trends + line chart"),
        ("Depth_Analysis",       "Depth percentile distribution table"),
        ("Water_Yield_Analysis", "Yield rankings, outliers + scatter chart"),
        ("Data_Quality_Checks",  "Nulls, conversion errors, duplicates"),
    ]
    for ci, h in enumerate(["Sheet Name","Description"], start=7):
        c = ws.cell(row=10, column=ci)
        c.value = h; c.font = _font(bold=True, size=9, color=C_WHITE)
        c.fill = _fill(C_STEEL); c.alignment = _align(h="center"); c.border = _border(color=C_STEEL)
    for ri, (sname, sdesc) in enumerate(sheets_info, start=11):
        bg = C_LIGHT_BLUE if ri % 2 == 0 else C_WHITE
        for ci, val in enumerate([sname, sdesc], start=7):
            c = ws.cell(row=ri, column=ci)
            c.value = val; c.font = _font(size=9); c.fill = _fill(bg)
            c.alignment = _align(h="left"); c.border = _border()

    ws.column_dimensions["A"].width = 2
    for i in range(9):
        ws.column_dimensions[get_column_letter(2 + i)].width = 18
    ws.column_dimensions["G"].width = 30
    ws.column_dimensions["H"].width = 44
    ws.freeze_panes = "A4"


def _fast_write_sheet(ws, df, header_bg=C_NAVY):
    """
    Write a large DataFrame to an existing openpyxl sheet quickly by
    appending rows as lists (no per-cell formatting overhead).
    Applies header styling and freeze pane only.
    """
    ncols = len(df.columns)
    # Header row
    ws.append(list(df.columns))
    style_header_row(ws, 1, ncols, bg=header_bg)
    # Data rows — convert to plain Python objects first so openpyxl never
    # sees pandas NA / numpy scalars it can't handle
    for row_tuple in df.itertuples(index=False, name=None):
        ws.append([_na(v) for v in row_tuple])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ncols)}1"
    autosize(ws)


def build_raw_sheet(wb, raw):
    ws = wb["Raw_Filtered_Data"]
    log.info("  Raw_Filtered_Data (%s rows) ...", f"{len(raw):,}")
    _fast_write_sheet(ws, raw, header_bg=C_NAVY)


def build_clean_sheet(wb, df):
    ws = wb["Clean_Analysis_Data"]
    log.info("  Clean_Analysis_Data ...")
    display = df[[c for c in df.columns if not c.startswith("_")]].copy()
    for col in DATE_COLS:
        if col in display.columns:
            display[col] = display[col].dt.strftime("%Y-%m-%d").fillna("")
    _fast_write_sheet(ws, display, header_bg=C_STEEL)
    # Apply number formats to numeric columns after bulk write
    col_idx = {c: i+1 for i, c in enumerate(display.columns)}
    last_row = len(display) + 1
    for col, fmt in {COL_DRILL:'#,##0.0', COL_COMPLETED:'#,##0.0',
                     COL_STATIC:'#,##0.0', COL_YIELD:'#,##0.0'}.items():
        if col in col_idx:
            ci = col_idx[col]
            for r in range(2, last_row + 1):
                ws.cell(row=r, column=ci).number_format = fmt


def build_county_sheet(wb, county_df):
    ws = wb["County_Analysis"]
    log.info("  County_Analysis ...")
    ws["A1"] = "County-Level Well Analytics"
    ws["A1"].font = _font(bold=True, size=14, color=C_NAVY)
    ws["A2"] = f"Sorted by well count descending  |  Generated: {datetime.now():%Y-%m-%d}"
    ws["A2"].font = _font(size=9, color=C_MID_GREY, italic=True)
    ws.row_dimensions[3].height = 6

    ncols    = len(county_df.columns)
    last_row = write_df(ws, county_df, start_row=4)
    style_header_row(ws, 4, ncols)
    style_data_rows(ws, 5, last_row, ncols)

    col_idx = {c: i+1 for i, c in enumerate(county_df.columns)}
    for col in county_df.columns[1:]:
        ci  = col_idx[col]
        fmt = '#,##0' if col == "Well Count" else '#,##0.0'
        for r in range(5, last_row + 1):
            ws.cell(row=r, column=ci).number_format = fmt

    wc_letter = get_column_letter(col_idx["Well Count"])
    ws.conditional_formatting.add(
        f"{wc_letter}5:{wc_letter}{last_row}",
        DataBarRule(start_type="min", end_type="max", color="2E6DA4", showValue=True))

    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(ncols)}4"
    autosize(ws)

    top_n = min(15, len(county_df))
    chart = BarChart()
    chart.type = "bar"; chart.grouping = "clustered"
    chart.title = "Top Counties by Agricultural Well Count"
    chart.y_axis.title = "County"; chart.x_axis.title = "Number of Wells"
    chart.style = 10; chart.width = 24; chart.height = 14
    data = Reference(ws, min_col=col_idx["Well Count"], min_row=4, max_row=4+top_n)
    cats = Reference(ws, min_col=1, min_row=5, max_row=4+top_n)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = "2E6DA4"
    ws.add_chart(chart, f"A{last_row + 3}")


def build_trends_sheet(wb, trends_df):
    ws = wb["Time_Trends"]
    log.info("  Time_Trends ...")
    ws["A1"] = "Annual Well Completion Trends - Agriculture & Animal"
    ws["A1"].font = _font(bold=True, size=14, color=C_NAVY)
    ws["A2"] = f"Years 1900-{datetime.now().year}  |  Generated: {datetime.now():%Y-%m-%d}"
    ws["A2"].font = _font(size=9, color=C_MID_GREY, italic=True)
    ws.row_dimensions[3].height = 6

    if trends_df.empty:
        ws["A4"] = "No parseable date data available."; return

    ncols    = len(trends_df.columns)
    last_row = write_df(ws, trends_df, start_row=4)
    style_header_row(ws, 4, ncols, bg=C_TEAL)
    style_data_rows(ws, 5, last_row, ncols)

    col_idx = {c: i+1 for i, c in enumerate(trends_df.columns)}
    for col in ("Record Count","Avg Drill Depth (ft)","Avg Yield (GPM)"):
        ci  = col_idx[col]
        fmt = '#,##0' if col == "Record Count" else '#,##0.0'
        for r in range(5, last_row + 1):
            ws.cell(row=r, column=ci).number_format = fmt

    rc_letter = get_column_letter(col_idx["Record Count"])
    ws.conditional_formatting.add(
        f"{rc_letter}5:{rc_letter}{last_row}",
        ColorScaleRule(start_type="min", start_color="D6E8F7",
                       end_type="max",   end_color="1B3A6B"))
    ws.freeze_panes = "A5"
    autosize(ws)

    nrows = last_row - 4
    lc = LineChart()
    lc.title = "Agricultural Wells Completed by Year"
    lc.y_axis.title = "Record Count"; lc.x_axis.title = "Year"
    lc.style = 10; lc.width = 26; lc.height = 14; lc.smooth = True
    lc.y_axis.numFmt = '#,##0'
    data = Reference(ws, min_col=col_idx["Record Count"], min_row=4, max_row=4+nrows)
    cats = Reference(ws, min_col=col_idx["Year"], min_row=5, max_row=4+nrows)
    lc.add_data(data, titles_from_data=True)
    lc.set_categories(cats)
    lc.series[0].graphicalProperties.line.solidFill = "1B3A6B"
    lc.series[0].graphicalProperties.line.width = 22000
    ws.add_chart(lc, f"A{last_row + 3}")


def build_depth_sheet(wb, depth_df):
    ws = wb["Depth_Analysis"]
    log.info("  Depth_Analysis ...")
    ws["A1"] = "Depth Distribution Analysis"
    ws["A1"].font = _font(bold=True, size=14, color=C_NAVY)
    ws["A2"] = (f"Percentile statistics  |  Outlier cap: drill/completed <= "
                f"{DEPTH_CAP_FT:,.0f} ft, static <= {STATIC_CAP_FT:,.0f} ft")
    ws["A2"].font = _font(size=9, color=C_MID_GREY, italic=True)
    ws.row_dimensions[3].height = 6

    ncols    = len(depth_df.columns)
    last_row = write_df(ws, depth_df, start_row=4)
    style_header_row(ws, 4, ncols)
    style_data_rows(ws, 5, last_row, ncols)

    col_idx = {c: i+1 for i, c in enumerate(depth_df.columns)}
    for col in ("Min","P25","Median","Mean","P75","P90","Max","Std Dev"):
        if col not in col_idx: continue
        ci = col_idx[col]
        fmt = '#,##0' if col == "Count" else '#,##0.0'
        for r in range(5, last_row + 1):
            ws.cell(row=r, column=ci).number_format = fmt

    mean_letter = get_column_letter(col_idx["Mean"])
    ws.conditional_formatting.add(
        f"{mean_letter}5:{mean_letter}{last_row}",
        ColorScaleRule(start_type="min", start_color="D6E8F7",
                       end_type="max",   end_color="1B3A6B"))
    autosize(ws)


def build_yield_sheet(wb, df, cy_df, outlier_df):
    ws = wb["Water_Yield_Analysis"]
    log.info("  Water_Yield_Analysis ...")
    ws["A1"] = "Water Yield Analysis - Agricultural Wells"
    ws["A1"].font = _font(bold=True, size=14, color=C_NAVY)
    ws.row_dimensions[2].height = 6
    ws["A3"] = "County Yield Ranking  (counties with >= 3 wells, sorted by average yield)"
    ws["A3"].font = _font(bold=True, size=11, color=C_STEEL)

    if cy_df.empty:
        ws["A4"] = "Insufficient data."
        table_end_row = 5
    else:
        top_n    = min(20, len(cy_df))
        sub      = cy_df.head(top_n)
        ncols1   = len(sub.columns)
        end_row1 = write_df(ws, sub, start_row=4)
        style_header_row(ws, 4, ncols1, bg=C_STEEL)
        style_data_rows(ws, 5, end_row1, ncols1)
        col_idx1 = {c: i+1 for i, c in enumerate(sub.columns)}
        for col in ("Avg Yield (GPM)","Median Yield (GPM)","Max Yield (GPM)"):
            ci = col_idx1.get(col)
            if ci:
                for r in range(5, end_row1 + 1):
                    ws.cell(row=r, column=ci).number_format = '#,##0.0'
        table_end_row = end_row1

    s2_row = table_end_row + 3
    ws.cell(row=s2_row, column=1).value = "High-Yield Outlier Wells  (> 3xIQR above Q3)"
    ws.cell(row=s2_row, column=1).font  = _font(bold=True, size=11, color=C_GOLD)

    if outlier_df.empty:
        ws.cell(row=s2_row+1, column=1).value = "No outliers detected."
        scatter_anchor = s2_row + 4
    else:
        ncols2   = len(outlier_df.columns)
        end_row2 = write_df(ws, outlier_df, start_row=s2_row+1)
        style_header_row(ws, s2_row+1, ncols2, bg=C_GOLD)
        style_data_rows(ws, s2_row+2, end_row2, ncols2)
        scatter_anchor = end_row2 + 3

    helper_row = scatter_anchor + 20
    sample = (df[[COL_COMPLETED, COL_YIELD]].dropna()
                .sample(min(600, df[[COL_COMPLETED, COL_YIELD]].dropna().shape[0]),
                        random_state=42)
                .reset_index(drop=True))

    ws.cell(row=helper_row, column=1).value = "Completed Depth (ft)"
    ws.cell(row=helper_row, column=2).value = "Well Yield (GPM)"
    ws.cell(row=helper_row, column=1).font  = _font(bold=True, size=9)
    ws.cell(row=helper_row, column=2).font  = _font(bold=True, size=9)
    for i, (_, r) in enumerate(sample.iterrows(), start=1):
        ws.cell(row=helper_row+i, column=1, value=float(r[COL_COMPLETED]))
        ws.cell(row=helper_row+i, column=2, value=float(r[COL_YIELD]))

    sc = ScatterChart()
    sc.title = "Completed Depth vs Well Yield  (sample up to 600 wells)"
    sc.x_axis.title = "Completed Depth (ft)"; sc.y_axis.title = "Well Yield (GPM)"
    sc.style = 10; sc.width = 24; sc.height = 14
    sc.x_axis.numFmt = '#,##0'; sc.y_axis.numFmt = '#,##0'
    y_ref = Reference(ws, min_col=2, min_row=helper_row, max_row=helper_row+len(sample))
    x_ref = Reference(ws, min_col=1, min_row=helper_row+1, max_row=helper_row+len(sample))
    from openpyxl.chart.data_source import AxDataSource, NumDataSource, NumRef
    sc.add_data(y_ref, titles_from_data=True)
    # xVal requires AxDataSource wrapping a NumRef
    sc.series[0].xVal = AxDataSource(numRef=NumRef(f=x_ref))
    sc.series[0].marker.symbol = "circle"; sc.series[0].marker.size = 4
    sc.series[0].graphicalProperties.solidFill = "2E6DA4"
    sc.series[0].graphicalProperties.line.noFill = True
    ws.add_chart(sc, f"D{scatter_anchor}")

    ws.freeze_panes = "A4"
    autosize(ws)


def build_quality_sheet(wb, quality_df):
    ws = wb["Data_Quality_Checks"]
    log.info("  Data_Quality_Checks ...")
    ws["A1"] = "Data Quality Report"
    ws["A1"].font = _font(bold=True, size=14, color=C_NAVY)
    ws["A2"] = "Null counts, conversion errors, physical-cap removals, and duplicates"
    ws["A2"].font = _font(size=9, color=C_MID_GREY, italic=True)
    ws.row_dimensions[3].height = 6

    ncols    = len(quality_df.columns)
    last_row = write_df(ws, quality_df, start_row=4)
    style_header_row(ws, 4, ncols, bg=C_DARK_GREY)
    style_data_rows(ws, 5, last_row, ncols)

    col_idx = {c: i+1 for i, c in enumerate(quality_df.columns)}
    for col, fmt in (("Total Records",'#,##0'),("Null / Missing",'#,##0'),
                     ("Conversion Errors",'#,##0')):
        ci = col_idx.get(col)
        if ci:
            for r in range(5, last_row+1):
                ws.cell(row=r, column=ci).number_format = fmt

    mp_letter = get_column_letter(col_idx["Missing %"])
    ws.conditional_formatting.add(
        f"{mp_letter}5:{mp_letter}{last_row}",
        ColorScaleRule(
            start_type="num", start_value=0,   start_color="63BE7B",
            mid_type="num",   mid_value=30,    mid_color="FFEB84",
            end_type="num",   end_value=100,   end_color="F8696B"))
    autosize(ws)


# ===========================================================================
# ORCHESTRATION
# ===========================================================================

def build_workbook(raw, df, quality, out_path):
    SHEETS = ["Executive_Summary","Raw_Filtered_Data","Clean_Analysis_Data",
              "County_Analysis","Time_Trends","Depth_Analysis",
              "Water_Yield_Analysis","Data_Quality_Checks"]
    wb = Workbook()
    wb.active.title = SHEETS[0]
    for name in SHEETS[1:]:
        wb.create_sheet(name)

    log.info("Computing aggregations ...")
    county_df        = agg_county(df)
    trends_df        = agg_trends(df)
    depth_df         = agg_depth(df)
    cy_df, out_df    = agg_yield(df)
    quality_df       = agg_quality(raw, quality)

    log.info("Building sheets ...")
    build_executive_summary(wb, df, raw, quality)
    build_raw_sheet(wb, raw)
    build_clean_sheet(wb, df)
    build_county_sheet(wb, county_df)
    build_trends_sheet(wb, trends_df)
    build_depth_sheet(wb, depth_df)
    build_yield_sheet(wb, df, cy_df, out_df)
    build_quality_sheet(wb, quality_df)

    wb.save(out_path)
    log.info("Saved -> %s  (%.1f MB)", out_path, out_path.stat().st_size / 1e6)


def run(csv_path, output_dir=None):
    csv_path = csv_path.resolve()
    out_dir  = (output_dir or csv_path.parent).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / OUTPUT_FILENAME

    log.info("Dashboard pipeline started.")
    raw = load_csv(csv_path)
    validate_cols(raw, (COL_COUNTY, COL_DATE_WORK, COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD))
    df, quality = clean(raw)
    build_workbook(raw, df, quality, out_path)
    log.info("Complete. Open: %s", out_path)


def main():
    try:
        run(INPUT_CSV_PATH, OUTPUT_DIR)
    except FileNotFoundError as e:
        log.error("File not found: %s", e); sys.exit(1)
    except KeyError as e:
        log.error("Schema error: %s", e); sys.exit(2)
    except Exception as e:
        log.exception("Unexpected error: %s", e); sys.exit(99)


if __name__ == "__main__":
    main()
