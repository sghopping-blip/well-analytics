"""
app.py — Agriculture Well Analytics Explorer
=============================================
Interactive Streamlit dashboard for California agriculture well completion data.

Launch : streamlit run app.py
Data   : AgricultureWellCompletionReport.csv (same directory)
Python : 3.11+
"""

from __future__ import annotations

import warnings
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

warnings.filterwarnings("ignore")

# ============================================================================
# CONFIGURATION
# ============================================================================

APP_TITLE   = "Agriculture Well Analytics"
APP_ICON    = "💧"
CSV_PATH    = Path(__file__).parent / "AgricultureWellCompletionReport.csv"

# Physical plausibility caps applied during cleaning
DEPTH_CAP   = 10_000.0
STATIC_CAP  = 5_000.0
YIELD_CAP   = 40_000.0

# Column names
COL_COUNTY    = "COUNTYNAME"
COL_USE       = "PLANNEDUSEFORMERUSE"
COL_DATE_RECV = "RECEIVEDDATE"
COL_DATE_WORK = "DATEWORKENDED"
COL_DRILL     = "TOTALDRILLDEPTH"
COL_COMPLETED = "TOTALCOMPLETEDDEPTH"
COL_STATIC    = "STATICWATERLEVEL"
COL_YIELD     = "WELLYIELD"

REQUIRED_COLS = (COL_COUNTY, COL_USE, COL_DATE_RECV,
                 COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD)

# ── Colour palette ────────────────────────────────────────────────────────────
CREAM        = "#F7F3EC"
CREAM_DARK   = "#EDE7DB"
DARK_GREEN   = "#1E3D0F"
MID_GREEN    = "#3A6B1E"
LIGHT_GREEN  = "#6FAD52"
PALE_GREEN   = "#C8DFB4"
ACCENT       = "#5A9235"
ACCENT_LIGHT = "#7DC455"
TEXT_DARK    = "#141F0A"
TEXT_MID     = "#3D5230"
TEXT_MUTED   = "#7A9168"
BORDER       = "#CCDDB8"
BORDER_LIGHT = "#E2EDD6"
WHITE        = "#FFFFFF"
WARN         = "#C07C0A"
DANGER       = "#943020"

PLOTLY_TEMPLATE = "plotly_white"
CHART_COLORS    = [DARK_GREEN, MID_GREEN, LIGHT_GREEN, ACCENT,
                   "#A8C882", "#C4D9A0", "#3D7A1F", "#5A9E35"]

# ============================================================================
# PAGE CONFIG  (must be first Streamlit call)
# ============================================================================

st.set_page_config(
    page_title=APP_TITLE,
    page_icon=APP_ICON,
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Global CSS ────────────────────────────────────────────────────────────────
st.markdown(f"""
<style>
  /* ── Google Fonts ─────────────────────────────────────────────────────── */
  @import url('https://fonts.googleapis.com/css2?family=DM+Serif+Display:ital@0;1&family=DM+Sans:ital,opsz,wght@0,9..40,300;0,9..40,400;0,9..40,500;0,9..40,600;0,9..40,700;1,9..40,300&display=swap');

  /* ── Reset & Base ─────────────────────────────────────────────────────── */
  html, body {{
      background-color: {CREAM};
  }}
  [class*="css"], .stApp {{
      font-family: 'DM Sans', sans-serif;
      background-color: {CREAM};
      color: {TEXT_DARK};
  }}

  /* ── Main container ────────────────────────────────────────────────────── */
  .main .block-container {{
      padding: 2rem 2.5rem 3rem 2.5rem;
      max-width: 1440px;
      background-color: {CREAM};
  }}

  /* ── Erase default Streamlit chrome ───────────────────────────────────── */
  #MainMenu, footer, header {{ visibility: hidden; }}
  .stDeployButton {{ display: none; }}
  [data-testid="stToolbar"] {{ display: none; }}

  /* ── Sidebar ───────────────────────────────────────────────────────────── */
  [data-testid="stSidebar"] {{
      background: linear-gradient(180deg, {DARK_GREEN} 0%, #162B0A 100%);
      border-right: 1px solid rgba(255,255,255,0.06);
  }}
  [data-testid="stSidebar"] > div:first-child {{
      padding-top: 0;
  }}
  [data-testid="stSidebar"] * {{
      color: {CREAM} !important;
  }}
  [data-testid="stSidebar"] .stTextInput input,
  [data-testid="stSidebar"] .stDateInput input {{
      background: rgba(255,255,255,0.07) !important;
      border: 1px solid rgba(255,255,255,0.15) !important;
      border-radius: 6px !important;
      color: {CREAM} !important;
      font-size: 0.82rem !important;
  }}
  [data-testid="stSidebar"] .stTextInput input:focus,
  [data-testid="stSidebar"] .stDateInput input:focus {{
      border-color: {LIGHT_GREEN} !important;
      box-shadow: 0 0 0 2px rgba(111,173,82,0.2) !important;
  }}
  [data-testid="stSidebar"] .stMultiSelect [data-baseweb="select"] {{
      background: rgba(255,255,255,0.07) !important;
      border: 1px solid rgba(255,255,255,0.15) !important;
      border-radius: 6px !important;
  }}
  [data-testid="stSidebar"] .stMultiSelect [data-baseweb="tag"] {{
      background: rgba(111,173,82,0.35) !important;
      border-radius: 4px !important;
  }}
  [data-testid="stSidebar"] label,
  [data-testid="stSidebar"] .stSelectbox label,
  [data-testid="stSidebar"] .stMultiSelect label,
  [data-testid="stSidebar"] .stSlider label,
  [data-testid="stSidebar"] .stDateInput label,
  [data-testid="stSidebar"] .stTextInput label {{
      color: {PALE_GREEN} !important;
      font-size: 0.70rem !important;
      font-weight: 600 !important;
      letter-spacing: 0.08em !important;
      text-transform: uppercase !important;
  }}
  [data-testid="stSidebar"] .stSlider [data-baseweb="slider"] {{
      margin-top: 0.4rem;
  }}
  [data-testid="stSidebar"] .stSlider [data-testid="stThumbValue"] {{
      background: {MID_GREEN} !important;
      color: {CREAM} !important;
      border-radius: 4px !important;
      font-size: 0.7rem !important;
  }}
  [data-testid="stSidebar"] hr {{
      border: none !important;
      border-top: 1px solid rgba(255,255,255,0.10) !important;
      margin: 0.9rem 0 !important;
  }}

  /* ── Sidebar section labels ────────────────────────────────────────────── */
  .sidebar-section-label {{
      font-size: 0.62rem;
      font-weight: 700;
      letter-spacing: 0.14em;
      text-transform: uppercase;
      color: rgba(200,223,180,0.55);
      margin: 0.6rem 0 0.4rem 0;
      display: block;
  }}

  /* ── Dashboard header ──────────────────────────────────────────────────── */
  .dash-header-wrap {{
      display: flex;
      align-items: flex-end;
      justify-content: space-between;
      padding: 0 0 1.2rem 0;
      border-bottom: 1px solid {BORDER};
      margin-bottom: 1.8rem;
  }}
  .dash-eyebrow {{
      font-size: 0.65rem;
      font-weight: 700;
      letter-spacing: 0.16em;
      text-transform: uppercase;
      color: {ACCENT};
      margin-bottom: 0.35rem;
  }}
  .dash-title {{
      font-family: 'DM Serif Display', Georgia, serif;
      font-size: 2.1rem;
      font-weight: 400;
      color: {DARK_GREEN};
      line-height: 1.05;
      letter-spacing: -0.02em;
  }}
  .dash-subtitle {{
      font-size: 0.83rem;
      color: {TEXT_MUTED};
      font-weight: 400;
      margin-top: 0.4rem;
      letter-spacing: 0.01em;
  }}
  .dash-meta {{
      font-size: 0.72rem;
      color: {TEXT_MUTED};
      text-align: right;
      line-height: 1.7;
  }}
  .dash-meta strong {{
      color: {TEXT_MID};
      font-weight: 600;
  }}

  /* ── KPI cards ─────────────────────────────────────────────────────────── */
  .kpi-grid {{
      display: grid;
      grid-template-columns: repeat(6, 1fr);
      gap: 0.75rem;
      margin-bottom: 2rem;
  }}
  .kpi-card {{
      background: {WHITE};
      border: 1px solid {BORDER_LIGHT};
      border-radius: 10px;
      padding: 1.1rem 1.15rem 0.95rem 1.15rem;
      position: relative;
      overflow: hidden;
      transition: box-shadow 0.2s ease;
  }}
  .kpi-card::before {{
      content: '';
      position: absolute;
      top: 0; left: 0; right: 0;
      height: 3px;
      background: linear-gradient(90deg, {DARK_GREEN}, {LIGHT_GREEN});
  }}
  .kpi-card:hover {{
      box-shadow: 0 4px 20px rgba(30,61,15,0.10);
  }}
  .kpi-icon {{
      font-size: 1rem;
      margin-bottom: 0.55rem;
      opacity: 0.7;
  }}
  .kpi-label {{
      font-size: 0.63rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.10em;
      color: {TEXT_MUTED};
      margin-bottom: 0.3rem;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
  }}
  .kpi-value {{
      font-family: 'DM Serif Display', Georgia, serif;
      font-size: 1.85rem;
      font-weight: 400;
      color: {DARK_GREEN};
      line-height: 1.0;
      letter-spacing: -0.02em;
  }}
  .kpi-sub {{
      font-size: 0.68rem;
      color: {TEXT_MUTED};
      margin-top: 0.3rem;
      font-weight: 400;
  }}
  .kpi-badge {{
      display: inline-block;
      background: {PALE_GREEN};
      color: {DARK_GREEN};
      border-radius: 20px;
      padding: 0.1rem 0.5rem;
      font-size: 0.62rem;
      font-weight: 700;
      letter-spacing: 0.05em;
      margin-top: 0.3rem;
  }}

  /* ── Section headers ───────────────────────────────────────────────────── */
  .section-wrap {{
      display: flex;
      align-items: center;
      gap: 0.65rem;
      margin: 2.2rem 0 1.1rem 0;
  }}
  .section-pip {{
      width: 3px;
      height: 1.1rem;
      background: linear-gradient(180deg, {DARK_GREEN}, {LIGHT_GREEN});
      border-radius: 2px;
      flex-shrink: 0;
  }}
  .section-header {{
      font-size: 0.68rem;
      font-weight: 700;
      color: {TEXT_MID};
      text-transform: uppercase;
      letter-spacing: 0.12em;
  }}
  .section-rule {{
      flex: 1;
      height: 1px;
      background: {BORDER_LIGHT};
  }}

  /* ── Chart card wrapper ────────────────────────────────────────────────── */
  .chart-card {{
      background: {WHITE};
      border: 1px solid {BORDER_LIGHT};
      border-radius: 10px;
      padding: 0.5rem 0.25rem 0.25rem 0.25rem;
      margin-bottom: 0.75rem;
  }}

  /* ── Insight cards ─────────────────────────────────────────────────────── */
  .insight-card {{
      background: {WHITE};
      border: 1px solid {BORDER_LIGHT};
      border-left: 3px solid {LIGHT_GREEN};
      border-radius: 8px;
      padding: 0.85rem 1rem;
      margin-bottom: 0.55rem;
      font-size: 0.83rem;
      color: {TEXT_MID};
      line-height: 1.55;
  }}
  .insight-card b {{
      color: {DARK_GREEN};
      font-weight: 600;
  }}

  /* ── Quality badges ────────────────────────────────────────────────────── */
  .badge-warn {{
      display: inline-block;
      background: {WARN};
      color: white;
      border-radius: 4px;
      padding: 0.15rem 0.55rem;
      font-size: 0.68rem;
      font-weight: 700;
      letter-spacing: 0.03em;
  }}
  .badge-ok {{
      display: inline-block;
      background: {MID_GREEN};
      color: white;
      border-radius: 4px;
      padding: 0.15rem 0.55rem;
      font-size: 0.68rem;
      font-weight: 700;
      letter-spacing: 0.03em;
  }}

  /* ── Quality summary table ─────────────────────────────────────────────── */
  .quality-table {{
      width: 100%;
      font-size: 0.80rem;
      border-collapse: collapse;
  }}
  .quality-table th {{
      font-size: 0.62rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.09em;
      color: {TEXT_MUTED};
      padding: 0 0.75rem 0.6rem 0.75rem;
      border-bottom: 1px solid {BORDER_LIGHT};
      white-space: nowrap;
  }}
  .quality-table td {{
      padding: 0.45rem 0.75rem;
      border-bottom: 1px solid {BORDER_LIGHT};
      color: {TEXT_MID};
  }}
  .quality-table tr:last-child td {{
      border-bottom: none;
  }}

  /* ── Download button ────────────────────────────────────────────────────── */
  [data-testid="stDownloadButton"] > button {{
      background: {DARK_GREEN} !important;
      color: {CREAM} !important;
      border: none !important;
      border-radius: 7px !important;
      font-size: 0.78rem !important;
      font-weight: 600 !important;
      letter-spacing: 0.04em !important;
      padding: 0.55rem 1.1rem !important;
      transition: background 0.2s ease !important;
  }}
  [data-testid="stDownloadButton"] > button:hover {{
      background: {MID_GREEN} !important;
  }}

  /* ── Expander ────────────────────────────────────────────────────────────── */
  [data-testid="stExpander"] {{
      border: 1px solid {BORDER_LIGHT} !important;
      border-radius: 10px !important;
      background: {WHITE} !important;
  }}
  [data-testid="stExpander"] summary {{
      font-size: 0.82rem !important;
      font-weight: 600 !important;
      color: {TEXT_MID} !important;
      letter-spacing: 0.01em !important;
      padding: 0.8rem 1rem !important;
  }}

  /* ── Dataframe ────────────────────────────────────────────────────────────── */
  [data-testid="stDataFrame"] {{
      border: 1px solid {BORDER_LIGHT} !important;
      border-radius: 8px !important;
  }}

  /* ── Info / warning banners ──────────────────────────────────────────────── */
  [data-testid="stAlert"] {{
      border-radius: 8px !important;
      font-size: 0.83rem !important;
  }}

  /* ── Footer ──────────────────────────────────────────────────────────────── */
  .dash-footer {{
      margin-top: 3rem;
      padding-top: 1.2rem;
      border-top: 1px solid {BORDER_LIGHT};
      font-size: 0.70rem;
      color: {TEXT_MUTED};
      display: flex;
      justify-content: space-between;
      align-items: center;
  }}
  .dash-footer-brand {{
      font-weight: 700;
      color: {TEXT_MID};
      letter-spacing: 0.01em;
  }}

  /* ── Sidebar logo block ──────────────────────────────────────────────────── */
  .sidebar-logo {{
      padding: 1.5rem 1.1rem 1rem 1.1rem;
      border-bottom: 1px solid rgba(255,255,255,0.08);
      margin-bottom: 0.5rem;
  }}
  .sidebar-logo-title {{
      font-family: 'DM Serif Display', Georgia, serif;
      font-size: 1.05rem;
      font-weight: 400;
      color: {CREAM};
      letter-spacing: -0.01em;
      line-height: 1.2;
  }}
  .sidebar-logo-sub {{
      font-size: 0.65rem;
      font-weight: 500;
      letter-spacing: 0.08em;
      text-transform: uppercase;
      color: rgba(200,223,180,0.55);
      margin-top: 0.25rem;
  }}
  .sidebar-record-count {{
      font-size: 0.72rem;
      color: rgba(200,223,180,0.7);
      margin-top: 0.5rem;
  }}
  .sidebar-record-count strong {{
      color: {PALE_GREEN};
      font-weight: 600;
  }}
</style>
""", unsafe_allow_html=True)


# ============================================================================
# DATA LOADING & CLEANING  (cached)
# ============================================================================

@st.cache_data(show_spinner="Loading well completion data …")
def load_and_clean(csv_path: Path) -> pd.DataFrame:
    """Load CSV, validate schema, apply type coercion and plausibility caps."""
    if not csv_path.exists():
        st.error(f"CSV not found: `{csv_path}`  —  place AgricultureWellCompletionReport.csv "
                 f"in the same folder as app.py.")
        st.stop()

    df = pd.read_csv(csv_path, encoding="utf-8-sig", low_memory=False)
    df.columns = [c.strip() for c in df.columns]

    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        st.error(f"Required columns not found in CSV: {missing}")
        st.stop()

    # Text
    for col in (COL_COUNTY, COL_USE):
        df[col] = df[col].astype(str).str.strip().str.title()
        df[col] = df[col].replace({"Nan": pd.NA, "None": pd.NA, "Nat": pd.NA})

    # Dates
    df[COL_DATE_RECV] = pd.to_datetime(df[COL_DATE_RECV], errors="coerce", dayfirst=False)
    df[COL_DATE_WORK] = pd.to_datetime(df[COL_DATE_WORK], errors="coerce", dayfirst=False)

    # Numerics with plausibility caps
    caps = {COL_DRILL: DEPTH_CAP, COL_COMPLETED: DEPTH_CAP,
            COL_STATIC: STATIC_CAP, COL_YIELD: YIELD_CAP}
    for col, cap in caps.items():
        df[col] = pd.to_numeric(df[col], errors="coerce")
        df.loc[df[col] < 0, col] = np.nan
        df.loc[df[col] > cap, col] = np.nan

    df["_YEAR"] = df[COL_DATE_WORK].dt.year
    return df


# ============================================================================
# FILTER ENGINE
# ============================================================================

def apply_filters(
    df: pd.DataFrame,
    counties: list[str],
    date_range: tuple[date, date],
    drill_range: tuple[float, float],
    completed_range: tuple[float, float],
    static_range: tuple[float, float],
    yield_range: tuple[float, float],
    use_keyword: str,
    exclude_missing: bool,
) -> pd.DataFrame:
    out = df.copy()

    if counties:
        out = out[out[COL_COUNTY].isin(counties)]

    if date_range[0] and date_range[1]:
        out = out[
            (out[COL_DATE_RECV] >= pd.Timestamp(date_range[0])) &
            (out[COL_DATE_RECV] <= pd.Timestamp(date_range[1]))
        ]

    for col, (lo, hi) in [
        (COL_DRILL,     drill_range),
        (COL_COMPLETED, completed_range),
        (COL_STATIC,    static_range),
        (COL_YIELD,     yield_range),
    ]:
        out = out[(out[col].isna()) | ((out[col] >= lo) & (out[col] <= hi))]

    if use_keyword.strip():
        kw = use_keyword.strip().lower()
        out = out[out[COL_USE].fillna("").str.lower().str.contains(kw, regex=False)]

    if exclude_missing:
        key_cols = [COL_COUNTY, COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD]
        out = out.dropna(subset=[c for c in key_cols if c in out.columns])

    return out.reset_index(drop=True)


# ============================================================================
# KPI HELPERS
# ============================================================================

def kpi_card(label: str, value: str, sub: str = "", icon: str = "") -> str:
    icon_html = f"<div class='kpi-icon'>{icon}</div>" if icon else ""
    sub_html  = f"<div class='kpi-sub'>{sub}</div>" if sub else ""
    return f"""
    <div class="kpi-card">
      {icon_html}
      <div class="kpi-label">{label}</div>
      <div class="kpi-value">{value}</div>
      {sub_html}
    </div>"""

def fmt(v, decimals=1, suffix=""):
    if pd.isna(v) or v is None:
        return "—"
    if abs(v) >= 1_000:
        return f"{v:,.{decimals}f}{suffix}"
    return f"{v:.{decimals}f}{suffix}"

def section_header(title: str) -> str:
    return f"""
    <div class="section-wrap">
      <div class="section-pip"></div>
      <div class="section-header">{title}</div>
      <div class="section-rule"></div>
    </div>"""


# ============================================================================
# CHART BUILDERS
# ============================================================================

_FONT_FAMILY = "DM Sans, sans-serif"

_LAYOUT_BASE = dict(
    template=PLOTLY_TEMPLATE,
    font=dict(family=_FONT_FAMILY, color=TEXT_DARK, size=11),
    paper_bgcolor=WHITE,
    plot_bgcolor="#FAFDF7",
    margin=dict(l=14, r=14, t=44, b=14),
    title_font=dict(family=_FONT_FAMILY, size=13, color=TEXT_DARK),
)

def _apply_base(fig):
    fig.update_layout(**_LAYOUT_BASE)
    fig.update_xaxes(
        showgrid=True, gridcolor=BORDER_LIGHT, gridwidth=1,
        linecolor=BORDER, zeroline=False,
        tickfont=dict(size=10, color=TEXT_MUTED),
    )
    fig.update_yaxes(
        showgrid=True, gridcolor=BORDER_LIGHT, gridwidth=1,
        linecolor=BORDER, zeroline=False,
        tickfont=dict(size=10, color=TEXT_MUTED),
    )
    return fig


def chart_top_counties(df: pd.DataFrame, n: int = 15) -> go.Figure:
    counts = (df[COL_COUNTY].value_counts().head(n)
                .reset_index().rename(columns={"index": "County", COL_COUNTY: "Wells"}))
    counts.columns = ["County", "Wells"]
    fig = px.bar(
        counts, x="Wells", y="County", orientation="h",
        color="Wells", color_continuous_scale=[[0, PALE_GREEN], [0.5, LIGHT_GREEN], [1, DARK_GREEN]],
        text="Wells",
        labels={"Wells": "Well Count", "County": ""},
        title=f"Top {n} Counties by Well Count",
    )
    fig.update_traces(
        textposition="outside",
        texttemplate="%{text:,}",
        textfont=dict(size=9, color=TEXT_MID),
        hovertemplate="<b>%{y}</b><br>Wells: %{x:,}<extra></extra>",
    )
    fig.update_layout(
        yaxis=dict(autorange="reversed"),
        coloraxis_showscale=False,
        height=430,
        title_font_size=13,
    )
    return _apply_base(fig)


def chart_time_trend(df: pd.DataFrame) -> go.Figure:
    cur = datetime.now().year
    trend = (df[(df["_YEAR"] >= 1950) & (df["_YEAR"] <= cur)]
               .groupby("_YEAR").size()
               .reset_index(name="Wells"))
    trend.columns = ["Year", "Wells"]
    fig = px.area(
        trend, x="Year", y="Wells",
        labels={"Wells": "Wells Completed", "Year": ""},
        title="Wells Completed by Year",
        color_discrete_sequence=[DARK_GREEN],
    )
    fig.update_traces(
        fill="tozeroy",
        fillcolor=f"rgba(200,223,180,0.35)",
        line_color=DARK_GREEN,
        line_width=2,
        hovertemplate="<b>%{x}</b><br>Wells: %{y:,}<extra></extra>",
    )
    fig.update_layout(height=350, title_font_size=13)
    return _apply_base(fig)


def chart_scatter_depth_yield(df: pd.DataFrame) -> go.Figure:
    sub = df[[COL_COMPLETED, COL_YIELD, COL_COUNTY]].dropna()
    if len(sub) > 2000:
        sub = sub.sample(2000, random_state=42)
    fig = px.scatter(
        sub, x=COL_COMPLETED, y=COL_YIELD, color=COL_COUNTY,
        labels={COL_COMPLETED: "Completed Depth (ft)",
                COL_YIELD: "Well Yield (GPM)", COL_COUNTY: "County"},
        title="Completed Depth vs Well Yield",
        opacity=0.55,
        color_discrete_sequence=CHART_COLORS,
    )
    fig.update_traces(
        marker=dict(size=5, line=dict(width=0.4, color=WHITE)),
        hovertemplate="<b>%{fullData.name}</b><br>"
                      "Depth: %{x:,.0f} ft<br>Yield: %{y:,.0f} GPM<extra></extra>",
    )
    fig.update_layout(
        height=390,
        title_font_size=13,
        legend=dict(
            orientation="v", x=1.01,
            font=dict(size=9),
            bgcolor="rgba(255,255,255,0.8)",
            bordercolor=BORDER_LIGHT,
            borderwidth=1,
        ),
    )
    return _apply_base(fig)


def chart_yield_histogram(df: pd.DataFrame) -> go.Figure:
    sub = df[COL_YIELD].dropna()
    p95 = sub.quantile(0.95)
    sub = sub[sub <= p95]
    fig = px.histogram(
        sub, nbins=50,
        labels={"value": "Well Yield (GPM)", "count": "Number of Wells"},
        title="Well Yield Distribution  (≤ 95th percentile)",
        color_discrete_sequence=[MID_GREEN],
    )
    fig.update_traces(
        marker_line_color=DARK_GREEN,
        marker_line_width=0.6,
        hovertemplate="Yield: %{x:.0f} GPM<br>Count: %{y:,}<extra></extra>",
    )
    fig.update_layout(height=350, title_font_size=13, showlegend=False)
    return _apply_base(fig)


def chart_depth_boxplot(df: pd.DataFrame, top_n: int = 12) -> go.Figure:
    top_counties = df[COL_COUNTY].value_counts().head(top_n).index.tolist()
    sub = df[df[COL_COUNTY].isin(top_counties)][[COL_COUNTY, COL_COMPLETED]].dropna()
    fig = px.box(
        sub, x=COL_COUNTY, y=COL_COMPLETED,
        labels={COL_COUNTY: "", COL_COMPLETED: "Completed Depth (ft)"},
        title=f"Completed Depth Distribution — Top {top_n} Counties",
        color=COL_COUNTY,
        color_discrete_sequence=CHART_COLORS,
    )
    fig.update_traces(
        boxmean=True,
        hovertemplate="<b>%{x}</b><br>Depth: %{y:,.0f} ft<extra></extra>",
    )
    fig.update_layout(
        height=410,
        title_font_size=13,
        showlegend=False,
        xaxis_tickangle=-35,
    )
    return _apply_base(fig)


def chart_missing_data(df: pd.DataFrame) -> go.Figure:
    key_cols = [COL_COUNTY, COL_USE, COL_DATE_RECV, COL_DATE_WORK,
                COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD]
    labels, pcts, colors = [], [], []
    for col in key_cols:
        if col not in df.columns:
            continue
        pct = df[col].isna().mean() * 100
        labels.append(col.replace("TOTAL","").replace("WATER","WTR"))
        pcts.append(round(pct, 1))
        colors.append(DANGER if pct > 50 else WARN if pct > 20 else MID_GREEN)

    fig = go.Figure(go.Bar(
        x=labels, y=pcts,
        marker_color=colors,
        marker_line_width=0,
        text=[f"{p:.1f}%" for p in pcts],
        textposition="outside",
        textfont=dict(size=9, color=TEXT_MID),
        hovertemplate="<b>%{x}</b><br>Missing: %{y:.1f}%<extra></extra>",
    ))
    fig.update_layout(
        title="Missing Data % by Field",
        yaxis=dict(title="Missing %", range=[0, 110]),
        xaxis=dict(title=""),
        height=320,
        title_font_size=13,
        showlegend=False,
    )
    return _apply_base(fig)


def chart_county_comparison(df: pd.DataFrame) -> go.Figure:
    grp = (df.groupby(COL_COUNTY, dropna=True)
             .agg(Wells=(COL_COUNTY, "count"),
                  Avg_Yield=(COL_YIELD, "mean"),
                  Avg_Depth=(COL_COMPLETED, "mean"))
             .reset_index()
             .dropna(subset=["Avg_Yield", "Avg_Depth"]))
    grp = grp[grp["Wells"] >= 10]
    fig = px.scatter(
        grp, x="Avg_Depth", y="Avg_Yield", size="Wells", color=COL_COUNTY,
        labels={"Avg_Depth": "Avg Completed Depth (ft)",
                "Avg_Yield": "Avg Well Yield (GPM)",
                "Wells": "Well Count", COL_COUNTY: "County"},
        title="County Comparison — Avg Depth vs Avg Yield  (bubble = well count)",
        color_discrete_sequence=CHART_COLORS,
        size_max=50,
        hover_name=COL_COUNTY,
    )
    fig.update_traces(
        marker=dict(line=dict(width=0.5, color=WHITE)),
        hovertemplate="<b>%{hovertext}</b><br>"
                      "Avg Depth: %{x:,.0f} ft<br>"
                      "Avg Yield: %{y:,.0f} GPM<br>"
                      "Wells: %{marker.size:,}<extra></extra>",
    )
    fig.update_layout(
        height=430,
        title_font_size=13,
        legend=dict(
            orientation="v", x=1.01,
            font=dict(size=9),
            bgcolor="rgba(255,255,255,0.8)",
            bordercolor=BORDER_LIGHT,
            borderwidth=1,
        ),
    )
    return _apply_base(fig)


# ============================================================================
# OUTLIER DETECTION
# ============================================================================

def detect_outliers(df: pd.DataFrame) -> pd.DataFrame:
    results = []
    for col, label in [(COL_YIELD, "High Yield"), (COL_COMPLETED, "Deep Well")]:
        s = df[col].dropna()
        if s.empty:
            continue
        q1, q3 = s.quantile(0.25), s.quantile(0.75)
        fence = q3 + 3 * (q3 - q1)
        out = df[df[col] > fence][[COL_COUNTY, col, COL_DATE_WORK]].copy()
        out["Flag"] = label
        out["Value"] = out[col].round(1)
        out["Fence"] = round(fence, 1)
        out.rename(columns={COL_COUNTY: "County", COL_DATE_WORK: "Date"}, inplace=True)
        results.append(out[["Flag", "County", "Value", "Fence", "Date"]])
    if not results:
        return pd.DataFrame()
    return pd.concat(results).sort_values("Value", ascending=False).head(50).reset_index(drop=True)


# ============================================================================
# INSIGHTS ENGINE
# ============================================================================

def compute_insights(df: pd.DataFrame) -> list[str]:
    insights = []
    if df.empty:
        return ["No data matches current filters."]

    cy = (df.groupby(COL_COUNTY, dropna=True)[COL_YIELD]
            .agg(["mean", "count"])
            .query("count >= 10")
            .sort_values("mean", ascending=False))
    if not cy.empty:
        top = cy.index[0]
        insights.append(f"<b>Highest-yielding county</b> (avg, ≥10 wells): "
                        f"<b>{top}</b> at {cy.iloc[0]['mean']:,.0f} GPM avg")

    cd = (df.groupby(COL_COUNTY, dropna=True)[COL_COMPLETED]
            .agg(["mean","count"])
            .query("count >= 10")
            .sort_values("mean", ascending=False))
    if not cd.empty:
        deep = cd.index[0]
        insights.append(f"<b>Deepest average wells</b> (≥10 wells): "
                        f"<b>{deep}</b> at {cd.iloc[0]['mean']:,.0f} ft avg completed depth")

    cur = datetime.now().year
    yr = df[(df["_YEAR"] >= 1950) & (df["_YEAR"] <= cur)].groupby("_YEAR").size()
    if not yr.empty:
        peak_yr = yr.idxmax()
        insights.append(f"<b>Peak drilling year</b>: <b>{int(peak_yr)}</b> "
                        f"with {yr.max():,} wells completed")

    use_counts = df[COL_USE].value_counts()
    if not use_counts.empty:
        insights.append(f"<b>Most common well use</b>: {use_counts.index[0]} "
                        f"({use_counts.iloc[0]:,} wells)")

    miss_yield = df[COL_YIELD].isna().mean() * 100
    insights.append(f"<b>Yield data completeness</b>: "
                    f"{100-miss_yield:.1f}% of filtered wells have a yield value")

    return insights


# ============================================================================
# SIDEBAR
# ============================================================================

def render_sidebar(df: pd.DataFrame) -> dict:
    with st.sidebar:
        # Logo / brand block
        st.markdown(f"""
        <div class="sidebar-logo">
          <div class="sidebar-logo-title">{APP_ICON} {APP_TITLE}</div>
          <div class="sidebar-logo-sub">California · Well Completion</div>
          <div class="sidebar-record-count"><strong>{len(df):,}</strong> records in dataset</div>
        </div>""", unsafe_allow_html=True)

        # County filter
        st.markdown("<span class='sidebar-section-label'>Geography</span>",
                    unsafe_allow_html=True)
        all_counties = sorted(df[COL_COUNTY].dropna().unique().tolist())
        county_search = st.text_input("Search county", placeholder="Type to filter…",
                                       label_visibility="collapsed")
        filtered_counties = ([c for c in all_counties
                               if county_search.lower() in c.lower()]
                              if county_search else all_counties)
        counties = st.multiselect("County", filtered_counties,
                                  default=[], placeholder="All counties")

        st.markdown("<hr>", unsafe_allow_html=True)

        # Date range
        st.markdown("<span class='sidebar-section-label'>Date Range</span>",
                    unsafe_allow_html=True)
        min_date = df[COL_DATE_RECV].dropna().min().date()
        max_date = df[COL_DATE_RECV].dropna().max().date()
        date_from = st.date_input("From", value=min_date,
                                  min_value=min_date, max_value=max_date)
        date_to   = st.date_input("To",   value=max_date,
                                  min_value=min_date, max_value=max_date)

        st.markdown("<hr>", unsafe_allow_html=True)

        # Numeric sliders
        st.markdown("<span class='sidebar-section-label'>Depth & Yield</span>",
                    unsafe_allow_html=True)

        def safe_slider(label, col, cap):
            lo = float(df[col].dropna().clip(upper=cap).min())
            hi = float(df[col].dropna().clip(upper=cap).max())
            if lo >= hi:
                hi = lo + 1.0
            return st.slider(label, lo, hi, (lo, hi), step=float(max(1.0, round((hi-lo)/100))))

        drill_r     = safe_slider("Drill Depth (ft)",          COL_DRILL,     DEPTH_CAP)
        completed_r = safe_slider("Completed Depth (ft)",      COL_COMPLETED, DEPTH_CAP)
        static_r    = safe_slider("Static Water Level (ft)",   COL_STATIC,    STATIC_CAP)
        yield_r     = safe_slider("Well Yield (GPM)",          COL_YIELD,     YIELD_CAP)

        st.markdown("<hr>", unsafe_allow_html=True)

        # Planned use keyword
        st.markdown("<span class='sidebar-section-label'>Well Use</span>",
                    unsafe_allow_html=True)
        use_kw = st.text_input("Keyword filter", placeholder="e.g. irrigation")

        st.markdown("<hr>", unsafe_allow_html=True)

        # Missing data toggle
        exclude_miss = st.toggle("Exclude rows missing key values", value=False)

        st.markdown(
            f"<div style='font-size:0.63rem;color:rgba(200,223,180,0.45);"
            f"margin-top:0.8rem;line-height:1.5'>"
            f"Filters apply across all charts and tables.</div>",
            unsafe_allow_html=True,
        )

    return dict(
        counties        = counties if counties else all_counties,
        date_range      = (date_from, date_to),
        drill_range     = drill_r,
        completed_range = completed_r,
        static_range    = static_r,
        yield_range     = yield_r,
        use_keyword     = use_kw,
        exclude_missing = exclude_miss,
    )


# ============================================================================
# KPI ROW
# ============================================================================

def render_kpis(df: pd.DataFrame, total: int) -> None:
    n   = len(df)
    pct = f"{n/total*100:.1f}% of dataset" if total else "—"

    kpis = [
        ("Total Wells",             f"{n:,}",                        pct,                         "🔵"),
        ("Counties",                str(df[COL_COUNTY].nunique()),    "represented",               "📍"),
        ("Avg Drill Depth",         fmt(df[COL_DRILL].mean()),        "feet",                      "⬇"),
        ("Avg Completed Depth",     fmt(df[COL_COMPLETED].mean()),    "feet",                      "📏"),
        ("Avg Static Water Level",  fmt(df[COL_STATIC].mean()),       "feet",                      "💧"),
        ("Avg Well Yield",          fmt(df[COL_YIELD].mean()),        "GPM",                       "⚡"),
    ]

    cols = st.columns(6)
    for col, (label, value, sub, icon) in zip(cols, kpis):
        with col:
            st.markdown(kpi_card(label, value, sub, icon), unsafe_allow_html=True)


# ============================================================================
# MAIN APP
# ============================================================================

def main() -> None:
    raw           = load_and_clean(CSV_PATH)
    total_records = len(raw)

    filters = render_sidebar(raw)

    df = apply_filters(
        raw,
        counties        = filters["counties"],
        date_range      = filters["date_range"],
        drill_range     = filters["drill_range"],
        completed_range = filters["completed_range"],
        static_range    = filters["static_range"],
        yield_range     = filters["yield_range"],
        use_keyword     = filters["use_keyword"],
        exclude_missing = filters["exclude_missing"],
    )

    # ── Header ───────────────────────────────────────────────────────────────
    hcol1, hcol2 = st.columns([4, 1])
    with hcol1:
        st.markdown(f"""
        <div class="dash-eyebrow">California Agriculture &amp; Animal Well Data</div>
        <div class="dash-title">Well Completion Analytics</div>
        <div class="dash-subtitle">
          Showing <strong style="color:{DARK_GREEN}">{len(df):,}</strong> filtered wells
          &nbsp;·&nbsp; {df[COL_COUNTY].nunique()} counties
          &nbsp;·&nbsp; Last updated {datetime.now():%B %Y}
        </div>
        """, unsafe_allow_html=True)
    with hcol2:
        st.markdown("<div style='height:1.5rem'></div>", unsafe_allow_html=True)
        csv_bytes = df.drop(columns=["_YEAR"], errors="ignore").to_csv(index=False).encode("utf-8")
        st.download_button(
            label="↓  Export CSV",
            data=csv_bytes,
            file_name=f"well_export_{datetime.now():%Y%m%d_%H%M}.csv",
            mime="text/csv",
            use_container_width=True,
        )

    st.markdown("<div style='height:0.6rem'></div>", unsafe_allow_html=True)
    st.markdown(f"<hr style='border:none;border-top:1px solid {BORDER_LIGHT};margin:0 0 1.8rem 0'>",
                unsafe_allow_html=True)

    if df.empty:
        st.warning("No records match the current filter combination. Adjust the sidebar controls.")
        return

    # ── KPI row ──────────────────────────────────────────────────────────────
    render_kpis(df, total_records)

    # ── Charts row 1 ─────────────────────────────────────────────────────────
    st.markdown(section_header("County &amp; Time Analysis"), unsafe_allow_html=True)
    c1, c2 = st.columns([1, 1], gap="medium")
    with c1:
        st.markdown("<div class='chart-card'>", unsafe_allow_html=True)
        st.plotly_chart(chart_top_counties(df), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)
    with c2:
        st.markdown("<div class='chart-card'>", unsafe_allow_html=True)
        st.plotly_chart(chart_time_trend(df), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # ── Charts row 2 ─────────────────────────────────────────────────────────
    st.markdown(section_header("Depth &amp; Yield Analysis"), unsafe_allow_html=True)
    c3, c4 = st.columns([1, 1], gap="medium")
    with c3:
        st.markdown("<div class='chart-card'>", unsafe_allow_html=True)
        st.plotly_chart(chart_scatter_depth_yield(df), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)
    with c4:
        st.markdown("<div class='chart-card'>", unsafe_allow_html=True)
        st.plotly_chart(chart_yield_histogram(df), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # ── Full-width charts ─────────────────────────────────────────────────────
    st.markdown("<div class='chart-card'>", unsafe_allow_html=True)
    st.plotly_chart(chart_depth_boxplot(df), use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown("<div style='height:0.5rem'></div>", unsafe_allow_html=True)

    st.markdown("<div class='chart-card'>", unsafe_allow_html=True)
    st.plotly_chart(chart_county_comparison(df), use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

    # ── Data Quality ──────────────────────────────────────────────────────────
    st.markdown(section_header("Data Quality"), unsafe_allow_html=True)
    qc1, qc2 = st.columns([3, 2], gap="medium")
    with qc1:
        st.markdown("<div class='chart-card'>", unsafe_allow_html=True)
        st.plotly_chart(chart_missing_data(df), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)
    with qc2:
        key_cols = [COL_COUNTY, COL_USE, COL_DATE_RECV,
                    COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD]
        q_rows = []
        for col in key_cols:
            if col not in df.columns:
                continue
            nulls = int(df[col].isna().sum())
            pct   = nulls / len(df) * 100
            badge = "badge-warn" if pct > 20 else "badge-ok"
            q_rows.append(
                f"<tr>"
                f"<td>{col}</td>"
                f"<td style='text-align:right'>{nulls:,}</td>"
                f"<td><span class='{badge}'>{pct:.1f}%</span></td>"
                f"</tr>"
            )
        dupes = int(df.duplicated().sum())
        st.markdown(
            f"<table class='quality-table'>"
            f"<thead><tr>"
            f"<th style='text-align:left'>Field</th>"
            f"<th style='text-align:right'>Nulls</th>"
            f"<th>Missing %</th>"
            f"</tr></thead><tbody>"
            + "".join(q_rows) +
            f"</tbody></table>"
            f"<div style='margin-top:0.8rem'></div>"
            f"<div class='insight-card'>Duplicate rows detected: <b>{dupes:,}</b></div>",
            unsafe_allow_html=True,
        )

    # ── Outlier Detection ─────────────────────────────────────────────────────
    st.markdown(section_header("Outlier Detection"), unsafe_allow_html=True)
    outliers = detect_outliers(df)
    if outliers.empty:
        st.info("No statistical outliers detected in current filtered dataset.")
    else:
        oc1, oc2 = st.columns([2, 1], gap="medium")
        with oc1:
            st.dataframe(outliers.head(20), use_container_width=True, hide_index=True)
        with oc2:
            q1y = df[COL_YIELD].quantile(0.25)
            q3y = df[COL_YIELD].quantile(0.75)
            q1d = df[COL_COMPLETED].quantile(0.25)
            q3d = df[COL_COMPLETED].quantile(0.75)
            st.markdown(
                f"<div class='insight-card'>"
                f"<b>{len(outliers)}</b> outlier records detected<br>"
                f"Values &gt; 3×IQR above Q3<br><br>"
                f"Yield fence: <b>{q3y + 3*(q3y-q1y):,.0f} GPM</b><br>"
                f"Depth fence: <b>{q3d + 3*(q3d-q1d):,.0f} ft</b>"
                f"</div>",
                unsafe_allow_html=True,
            )

    # ── Summary Insights ─────────────────────────────────────────────────────
    st.markdown(section_header("Summary Insights"), unsafe_allow_html=True)
    insights = compute_insights(df)
    icols = st.columns(min(len(insights), 3))
    for i, insight in enumerate(insights):
        with icols[i % len(icols)]:
            st.markdown(f"<div class='insight-card'>{insight}</div>",
                        unsafe_allow_html=True)

    # ── Raw Data Explorer ─────────────────────────────────────────────────────
    st.markdown(section_header("Data Explorer"), unsafe_allow_html=True)
    display_cols = [COL_COUNTY, COL_USE, COL_DATE_RECV,
                    COL_DRILL, COL_COMPLETED, COL_STATIC, COL_YIELD]
    display_cols = [c for c in display_cols if c in df.columns]
    with st.expander(f"Browse filtered records — {len(df):,} rows", expanded=False):
        st.dataframe(
            df[display_cols].rename(columns={
                COL_COUNTY:    "County",
                COL_USE:       "Planned Use",
                COL_DATE_RECV: "Received Date",
                COL_DRILL:     "Drill Depth (ft)",
                COL_COMPLETED: "Completed Depth (ft)",
                COL_STATIC:    "Static Water Level (ft)",
                COL_YIELD:     "Well Yield (GPM)",
            }),
            use_container_width=True,
            hide_index=True,
            height=400,
        )

    # ── Footer ────────────────────────────────────────────────────────────────
    st.markdown(
        f"<div class='dash-footer'>"
        f"<div><span class='dash-footer-brand'>Agriculture Well Analytics</span>"
        f" &nbsp;·&nbsp; California Well Completion Report</div>"
        f"<div>Generated {datetime.now():%Y-%m-%d %H:%M}</div>"
        f"</div>",
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
