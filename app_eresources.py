"""
Alliance University Central Library — Database Usage & E-Resource Expenditure Dashboard
Connected to the shared Google Drive folder (with local fallback), styled with
Google Jost, Alliance University brand accents, 3-zone sticky top navigation
with links to Usage Dashboard, Acquisitions Dashboard, E-Resources & Admin,
flush left filter panel, sticky Applied filters bar, Indian Rupee (₹) formatting,
native Light/Dark theme support, floating Page Up button, and full data exports.

Tailored for Central Library E-Resources workbooks:
1) Database Usage Sheet:
   Year | Month_Num | Month | Date | Subject_Name | Database | Searches |
   Downloads_Investigations | Total_Usage | Metric_Basis
2) E-Resource Expenditure & Procurement Workflow Sheet:
   SL. No | Resource_Name | Sub. Period | Indent | Indent Date | PO | PO Date |
   Proforma Invoice | Tax Invoice | Invoice Date | Payment Status |
   MOU/ Agreement | Receipt | Amount | Category | School_Name

Requires: streamlit>=1.36, plotly>=5.20, pandas>=2.2, openpyxl, Pillow
Recommended: python-calamine (much faster Excel loading)
"""
import base64
from datetime import datetime
import hmac
import html
from io import BytesIO
import os
from pathlib import Path
import re
import time
import urllib.request

import pandas as pd
from PIL import Image
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

# =====================================================================
# 0. PAGE CONFIG, DESIGN TOKENS & NATIVE THEME CSS
# =====================================================================
st.set_page_config(
    page_title="Central Library — E-Resources & Usage | Alliance University",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULT_LOGO_URL = "https://aulibrary.alliance.edu.in/web/sites/default/files/aulogonaac.png"
DEFAULT_USAGE_APP_URL = "https://aulibrary-dashboard-circulation.streamlit.app/"
DEFAULT_ACQUISITION_APP_URL = "https://aulibrary-dashboard-acquisition.streamlit.app/"
DEFAULT_ERESOURCES_APP_URL = "./"

AU_MAROON = "#8B1E24"
AU_NAVY = "#0F2744"
AU_GOLD = "#D49B27"

STD_BLUE = "#1F77B4"
STD_ORANGE = "#FF7F0E"
STD_GREEN = "#2CA02C"
STD_RED = "#D62728"
STD_PURPLE = "#9467BD"
STD_TEAL = "#17BECF"
STD_GOLD = "#EAB308"
STD_SLATE = "#64748B"

CAT_COLORS = [STD_BLUE, STD_ORANGE, STD_GREEN, STD_RED, STD_PURPLE, STD_TEAL, STD_GOLD, STD_SLATE]

HEADER_H = 74
FOOTER_SPACE = 90
SIDEBAR_W = 295
PAGE_PAD = "clamp(.75rem, 2.2vw, 2.4rem)"

FOOTER_COPYRIGHT = "Alliance University Central Library. All rights reserved."

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Jost:wght@400;500;600;700&display=swap');

html, body,
body *:not([data-testid="stIconMaterial"]):not([class*="material-symbols"]):not([class*="material-icons"]) {{
    font-family: 'Jost', sans-serif !important;
}}
.block-container, [data-testid="stMainBlockContainer"] {{
    padding: 0.65rem {PAGE_PAD} 2.5rem !important;
    max-width: 100% !important;
    width: 100%;
    overflow: visible !important;
}}

/* ---------- Hide Streamlit account, toolbar & "Hosted with" chrome ---------- */
#MainMenu, footer, header,
[data-testid="stHeader"],
header [data-testid="stToolbar"], [data-testid="stToolbar"],
[data-testid="stDecoration"], [data-testid="stStatusWidget"],
[data-testid="stAppDeployButton"], .stDeployButton,
[data-testid="manage-app-button"],
[class*="viewerBadge"], [class*="_profileContainer"], [class*="profileContainer"],
[class*="StyledThemeBadge"], [class*="streamlit-cloud"],
a[href*="streamlit.io"], a[href*="share.streamlit.io"],
iframe[title*="streamlit"], iframe[src*="streamlit.io"] {{
    display: none !important;
    visibility: hidden !important;
    height: 0 !important;
    width: 0 !important;
    pointer-events: none !important;
}}

/* ---------- Always-visible sticky top navigation header (Left | Center | Right) ---------- */
.site-header {{
    position: fixed !important;
    top: 0 !important;
    left: 0 !important;
    right: 0 !important;
    height: {HEADER_H}px !important;
    z-index: 999999 !important;
    display: grid !important;
    grid-template-columns: 1fr auto 1fr;
    align-items: center;
    gap: 12px;
    padding: 0 20px;
    margin: 0 !important;
    background-color: var(--background-color);
    border-bottom: 3px solid {AU_GOLD};
    box-shadow: 0 2px 10px rgba(0, 0, 0, 0.12);
}}
.site-brand {{ display: flex; align-items: center; gap: 12px; min-width: 0; justify-self: start; }}
.site-logo {{ display: flex; align-items: center; }}
.site-logo img {{ max-height: 48px; max-width: 220px; width: auto; object-fit: contain; display: block; }}
.site-name {{ border-left: 1px solid rgba(128, 128, 128, 0.3); padding-left: 12px; min-width: 0; }}
.site-name b {{ display: block; font-size: 1.02rem; line-height: 1.2; }}
.site-name span {{ display: block; opacity: 0.72; font-size: .75rem; }}

.site-center {{
    justify-self: center;
    text-align: center;
    font-weight: 700;
    font-size: 1.08rem;
    letter-spacing: 0.01em;
    white-space: nowrap;
}}

.site-nav {{ display: flex; gap: 6px; flex: 0 0 auto; justify-self: end; flex-wrap: nowrap; }}
.site-nav a, .site-nav a:visited {{
    color: inherit !important; text-decoration: none !important; font-weight: 600;
    font-size: .82rem; padding: 7px 11px; border-radius: 8px;
    border: 1px solid transparent; white-space: nowrap;
}}
.site-nav a:hover {{
    background: rgba(128, 128, 128, 0.12);
    border-color: rgba(128, 128, 128, 0.25);
}}
.site-nav a.active {{
    background: {AU_MAROON};
    color: #ffffff !important;
}}

[data-testid="stAppViewContainer"] {{
    position: fixed !important;
    top: {HEADER_H}px !important;
    left: 0 !important;
    right: 0 !important;
    bottom: 0 !important;
    padding: 0 !important;
    margin: 0 !important;
    overflow: hidden !important;
}}

/* ---------- Fixed left filter panel flush against header (zero gap) ---------- */
[data-testid="stSidebarCollapseButton"], [data-testid="stSidebarCollapsedControl"],
[data-testid="collapsedControl"], [data-testid="stExpandSidebarButton"],
[data-testid="stSidebarResizeHandle"], [data-testid="stSidebarHeader"] {{
    display: none !important;
    height: 0 !important;
    min-height: 0 !important;
    margin: 0 !important;
    padding: 0 !important;
}}
section[data-testid="stSidebar"] {{
    display: block !important;
    visibility: visible !important;
    transform: none !important;
    position: fixed !important;
    top: {HEADER_H}px !important;
    left: 0 !important;
    margin: 0 !important;
    padding: 0 !important;
    width: {SIDEBAR_W}px !important;
    min-width: {SIDEBAR_W}px !important;
    max-width: {SIDEBAR_W}px !important;
    height: calc(100vh - {HEADER_H}px) !important;
    border-right: 1px solid rgba(128, 128, 128, 0.25);
    z-index: 100 !important;
}}
section[data-testid="stSidebar"] > div {{ width: 100% !important; }}
[data-testid="stSidebarContent"] {{
    height: 100% !important;
    overflow-y: auto !important;
    overflow-x: hidden !important;
}}
[data-baseweb="popover"] {{ z-index: 1000001 !important; }}
section[data-testid="stSidebar"] [data-testid="stExpander"] summary {{ cursor: pointer; font-weight: 600; }}
[data-testid="stSidebarUserContent"] {{
    padding: 0.45rem 1rem 1.5rem !important;
    margin-top: 0 !important;
}}
.side-title {{ font-weight: 700; font-size: 1.02rem; padding-bottom: 8px; border-bottom: 2px solid {AU_GOLD}; }}

.admin-badge {{
    display:inline-block; background: rgba(212,155,39,.18); color: {AU_GOLD};
    border: 1px solid {AU_GOLD}; border-radius:999px;
    padding:2px 10px; font-size:.68rem; font-weight:700; letter-spacing:.08em; text-transform:uppercase; margin-top:6px;
}}

/* ---------- Sticky active-filter strip directly under header ---------- */
[data-testid="stElementContainer"]:has(.sticky-filters), .element-container:has(.sticky-filters) {{
    position: sticky; top: 0; z-index: 90;
}}
.sticky-filters {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
    padding: 10px 14px;
    margin-bottom: 14px;
    background-color: var(--background-color, Canvas);
    border: 1px solid rgba(128, 128, 128, 0.28);
    border-left: 4px solid {AU_MAROON};
    border-radius: 10px;
    box-shadow: 0 2px 8px rgba(0, 0, 0, 0.10);
}}
.sf-label {{
    font-size: .73rem; font-weight: 700; text-transform: uppercase;
    letter-spacing: .07em; opacity: 0.72; margin-right: 2px;
}}
.sf-chip {{
    display: inline-flex; align-items: center; gap: 5px;
    background: rgba(128, 128, 128, 0.10);
    border: 1px solid rgba(128, 128, 128, 0.25);
    border-radius: 999px;
    padding: 3px 11px; font-size: .79rem; font-weight: 500;
}}
.sf-chip b {{ color: {AU_MAROON}; font-weight: 700; }}

/* ---------- KPI & Insight cards ---------- */
.kpi {{
    background: rgba(128, 128, 128, 0.06);
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-left: 5px solid var(--accent);
    border-radius: 14px; padding: 15px 18px 13px; height: 100%;
}}
.kpi-label {{ opacity: 0.72; font-size: .73rem; font-weight: 600; letter-spacing: .06em; text-transform: uppercase; }}
.kpi-value {{ font-size: 1.72rem; font-weight: 700; line-height: 1.25; margin-top: 4px; }}
.kpi-note {{ opacity: 0.72; font-size: .79rem; margin-top: 2px; min-height: 1.1em; }}

.insight {{
    background: rgba(128, 128, 128, 0.06);
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-top: 3px solid {AU_GOLD};
    border-radius: 12px; padding: 13px 15px; height: 100%;
}}
.insight .i-label {{ color: {AU_GOLD}; font-size: .71rem; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; }}
.insight .i-value {{ font-size: 1.15rem; font-weight: 700; margin: 4px 0 2px; }}
.insight .i-note {{ opacity: 0.72; font-size: .8rem; }}

/* ---------- Panels, headings & tabs ---------- */
.panel-title {{ font-weight: 700; font-size: 1.02rem; margin: 0; }}
.panel-sub {{ opacity: 0.72; font-size: .81rem; margin: 0 0 6px; }}
.section-h {{ font-weight: 700; font-size: 1.12rem; margin: 18px 0 8px; }}
[data-testid="stVerticalBlockBorderWrapper"] {{ border-radius: 14px; }}

.stTabs [data-baseweb="tab-list"] {{ gap: 6px; border-bottom: 1px solid rgba(128, 128, 128, 0.25); overflow-x: auto; }}
.stTabs [data-baseweb="tab"] {{ height: 44px; padding: 0 16px; font-weight: 600; border-radius: 10px 10px 0 0; }}
.stTabs [aria-selected="true"] {{ color: {AU_MAROON} !important; border-bottom-color: {AU_MAROON} !important; }}

/* ---------- Page scrolling; the footer sits at the very end of the page ---------- */
[data-testid="stMain"] {{
    margin: 0 !important;
    padding: 0 !important;
    width: 100% !important;
    height: calc(100vh - {HEADER_H}px) !important;
    height: calc(100dvh - {HEADER_H}px) !important;
    overflow-y: auto !important;
    overflow-x: hidden !important;
}}
.block-container, [data-testid="stMainBlockContainer"] {{
    padding-left: calc({SIDEBAR_W}px + {PAGE_PAD}) !important;
    padding-bottom: 0 !important;
    box-sizing: border-box !important;
    min-height: 100% !important;
    height: auto !important;
    flex: 0 0 auto !important;
    display: flex;
    flex-direction: column;
}}
[data-testid="stMainBlockContainer"] > div {{ flex: 1 0 auto; }}
[data-testid="stElementContainer"]:has(.site-footer), .element-container:has(.site-footer) {{
    margin-top: auto;
}}
.site-footer {{
    position: relative !important;
    z-index: 101;
    margin: 28px calc(-1 * {PAGE_PAD}) 0 calc(-1 * ({SIDEBAR_W}px + {PAGE_PAD}));
    padding: 16px 24px;
    background: {AU_NAVY};
    color: #ffffff;
    border-top: 3px solid {AU_GOLD};
    text-align: center;
    font-size: .82rem;
}}
[data-testid="stSidebarUserContent"] {{ padding-bottom: {FOOTER_SPACE}px !important; }}

/* ---------- Floating Page Up button ---------- */
#page-up-btn {{
    position: fixed !important;
    right: 24px !important;
    bottom: 24px !important;
    z-index: 999995 !important;
    display: none;
    align-items: center;
    justify-content: center;
    gap: 6px;
    padding: 10px 14px;
    border-radius: 999px;
    border: 2px solid {AU_GOLD};
    background-color: {AU_MAROON};
    color: #ffffff;
    font-family: 'Jost', sans-serif !important;
    font-size: .82rem;
    font-weight: 700;
    cursor: pointer;
    box-shadow: 0 4px 14px rgba(0, 0, 0, 0.24);
}}
#page-up-btn:hover {{
    transform: translateY(-2px);
    background-color: {AU_NAVY};
}}
#page-up-btn.visible {{
    display: inline-flex !important;
}}

/* ---------- View switcher ---------- */
.stRadio [role="radiogroup"][aria-orientation="horizontal"], [data-testid="stMain"] .stRadio [role="radiogroup"] {{ gap: 8px; flex-wrap: wrap; }}
[data-testid="stMain"] .stRadio [role="radiogroup"] label {{
    border: 1px solid rgba(128, 128, 128, 0.3); border-radius: 999px; padding: 6px 14px; margin: 0; cursor: pointer;
}}
[data-testid="stMain"] .stRadio [role="radiogroup"] label:has(input:checked) {{ border-color: {AU_MAROON}; background: rgba(139, 30, 36, 0.14); font-weight: 600; }}
[data-stale="true"] {{ opacity: 1 !important; transition: none !important; }}

@media (max-width: 1120px) {{
    .site-header {{ display: flex !important; justify-content: space-between; padding: 0 14px; gap: 8px; }}
    .site-center {{ display: none; }}
}}

@media (max-width: 767px) {{
    .site-header {{ padding: 0 12px; gap: 6px; }}
    .site-name {{ display: none; }}
    .site-logo img {{ max-width: 140px; max-height: 40px; }}
    .site-nav a {{ padding: 6px 8px; font-size: .74rem; }}
    [data-testid="stAppViewContainer"] {{ flex-direction: column !important; overflow-y: auto !important; }}
    [data-testid="stMain"] {{ height: auto !important; flex: 0 0 auto !important; overflow: visible !important; }}
    .block-container, [data-testid="stMainBlockContainer"] {{ padding-left: {PAGE_PAD} !important; min-height: 0 !important; }}
    .site-footer {{ margin-left: calc(-1 * {PAGE_PAD}); }}
    [data-testid="stSidebarUserContent"] {{ padding-bottom: 1.5rem !important; }}
    section[data-testid="stSidebar"] {{
        position: relative !important; top: 0 !important; width: 100% !important; min-width: 100% !important;
        max-width: 100% !important; height: auto !important; flex: none !important;
        border-right: 0; border-bottom: 3px solid {AU_GOLD};
    }}
}}
</style>
""",
    unsafe_allow_html=True,
)


# =====================================================================
# 1. UI / CHART HELPERS & INDIAN RUPEE (₹) FORMATTING
# =====================================================================
def _version_tuple(v: str) -> tuple:
    parts = []
    for p in v.split(".")[:2]:
        digits = "".join(ch for ch in p if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts)


_NEW_WIDTH_API = _version_tuple(st.__version__) >= (1, 50)
PLOT_CONFIG = {"responsive": True, "displaylogo": False, "modeBarButtonsToRemove": ["lasso2d", "select2d"]}
GRID_RGBA = "rgba(128, 128, 128, 0.22)"


def n(x) -> str:
    return f"{int(round(float(x))):,}"


def fmt_inr(val: float, decimals: int = 0) -> str:
    if val is None or pd.isna(val):
        return "—"
    num = float(val)
    neg = num < 0
    num = abs(num)
    if decimals > 0:
        s = f"{num:,.{decimals}f}"
        int_raw, frac = s.split(".")
        int_clean = int_raw.replace(",", "")
        suffix = f".{frac}"
    else:
        int_clean = f"{int(round(num)):d}"
        suffix = ""
    if len(int_clean) <= 3:
        grouped = int_clean
    else:
        last3 = int_clean[-3:]
        rem = int_clean[:-3]
        parts = []
        while len(rem) > 2:
            parts.append(rem[-2:])
            rem = rem[:-2]
        if rem:
            parts.append(rem)
        parts.reverse()
        grouped = ",".join(parts) + "," + last3
    return f"{'-' if neg else ''}₹{grouped}{suffix}"


def dataframe_to_xlsx_bytes(df: pd.DataFrame, sheet_name: str = "EResources_Data") -> bytes:
    buf = BytesIO()
    safe_sheet = re.sub(r"[\\/*?:\[\]]", "_", sheet_name)[:31] or "Data"
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=safe_sheet)
    return buf.getvalue()


def chart_export_button(data_df: pd.DataFrame, file_stem: str, key: str, sheet_name: str = "EResources_Data") -> None:
    if data_df is None or data_df.empty:
        return
    clean_stem = re.sub(r"[^A-Za-z0-9_-]+", "_", file_stem).strip("_") or "eresources_data"
    c1, c2, _ = st.columns([1.35, 1.15, 4.5])
    c1.download_button(
        label="Export full data (.xlsx)",
        data=dataframe_to_xlsx_bytes(data_df, sheet_name=sheet_name),
        file_name=f"{clean_stem}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"dl_xlsx_{key}",
    )
    c2.download_button(
        label="Export (.csv)",
        data=data_df.to_csv(index=False).encode("utf-8-sig"),
        file_name=f"{clean_stem}.csv",
        mime="text/csv",
        key=f"dl_csv_{key}",
    )


def show_chart(fig: go.Figure, key: str, export_df: pd.DataFrame | None = None, export_name: str | None = None) -> None:
    if _NEW_WIDTH_API:
        st.plotly_chart(fig, width="stretch", key=key, config=PLOT_CONFIG)
    else:
        st.plotly_chart(fig, use_container_width=True, key=key, config=PLOT_CONFIG)
    if export_df is not None:
        chart_export_button(export_df, export_name or key, key=key, sheet_name=key[:31])


def show_df(df: pd.DataFrame, **kwargs) -> None:
    if _NEW_WIDTH_API:
        st.dataframe(df, width="stretch", **kwargs)
    else:
        st.dataframe(df, use_container_width=True, **kwargs)


def style_fig(fig: go.Figure, height: int = 360, legend: bool = True) -> go.Figure:
    fig.update_layout(
        height=height,
        margin=dict(l=8, r=8, t=28 if legend else 8, b=8),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Jost, sans-serif", size=12.5),
        showlegend=legend,
        legend=dict(orientation="h", yanchor="bottom", y=1.0, xanchor="left", x=0, title=None),
        hoverlabel=dict(font=dict(family="Jost, sans-serif", size=12.5)),
        bargap=0.28,
    )
    fig.update_xaxes(showgrid=False, linecolor=GRID_RGBA, ticks="outside", tickcolor=GRID_RGBA)
    fig.update_yaxes(gridcolor=GRID_RGBA, zeroline=False, automargin=True)
    return fig


def panel_header(title: str, subtitle: str = "") -> None:
    st.markdown(
        f'<p class="panel-title">{title}</p>' + (f'<p class="panel-sub">{subtitle}</p>' if subtitle else ""),
        unsafe_allow_html=True,
    )


def section_header(text: str) -> None:
    st.markdown(f'<div class="section-h">{text}</div>', unsafe_allow_html=True)


def kpi_card(label: str, value: str, note: str = "", accent: str = STD_BLUE) -> str:
    return (
        f'<div class="kpi" style="--accent:{accent}"><div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div><div class="kpi-note">{note}</div></div>'
    )


def insight_card(label: str, value: str, note: str) -> str:
    return (
        f'<div class="insight"><div class="i-label">{label}</div>'
        f'<div class="i-value">{value}</div><div class="i-note">{note}</div></div>'
    )


def kpi_row(items: list) -> None:
    cols = st.columns(len(items))
    for col, (label, value, note, accent) in zip(cols, items):
        col.markdown(kpi_card(label, value, note, accent), unsafe_allow_html=True)


LABEL_SIZE = 12


def labels_on() -> bool:
    return st.session_state.get("er_show_labels", True)


def fmt_labels(values, prefix: str = "", suffix: str = "", decimals: int = 0) -> list:
    out = []
    for v in values:
        if pd.isna(v) or v == 0:
            out.append("")
        elif prefix == "₹":
            out.append(fmt_inr(v, decimals=decimals))
        else:
            out.append(f"{v:,.{decimals}f}{suffix}")
    return out


def bar_labels(values, position: str = "outside", angle: int = 0, **fmt) -> dict:
    if not labels_on():
        return {}
    style = dict(text=fmt_labels(values, **fmt), textposition=position, textangle=angle,
                 cliponaxis=False, constraintext="none")
    if position == "inside":
        style.update(insidetextanchor="middle", insidetextfont=dict(color="white", size=LABEL_SIZE),
                     constraintext="both")
    else:
        style.update(textfont=dict(size=LABEL_SIZE))
    return style


def line_labels(values, position: str = "top center", every: int = 1, color=None, **fmt) -> dict:
    if not labels_on():
        return {"mode": "lines+markers"}
    text = fmt_labels(values, **fmt)
    last = len(text) - 1
    text = [t if (last - i) % every == 0 else "" for i, t in enumerate(text)]
    font = dict(size=LABEL_SIZE)
    if color:
        font["color"] = color
    return {"mode": "lines+markers+text", "text": text, "textposition": position, "textfont": font}


def headroom(values, factor: float = 1.25) -> list:
    vals = [float(v) for v in values if pd.notna(v)]
    top = max(vals, default=0)
    return [0, top * factor if top > 0 else 1]


def column_chart(labels, values, key, height=340, highlight_peak=True, color=STD_BLUE,
                 y_title=None, prefix: str = "", suffix: str = "", decimals: int = 0,
                 export_df: pd.DataFrame | None = None, export_name: str | None = None):
    lbls = list(labels)
    vals = list(values)
    peak = max(range(len(vals)), key=lambda i: vals[i]) if vals and max(vals) > 0 else -1
    colors = [STD_ORANGE if (highlight_peak and i == peak) else color for i in range(len(vals))]
    fig = go.Figure(
        go.Bar(
            x=lbls, y=vals, marker_color=colors,
            hovertemplate="<b>%{x}</b><br>" + ("₹" if prefix == "₹" else "") + "%{y:,.0f}<extra></extra>",
            **bar_labels(vals, angle=-90 if len(vals) > 8 else 0, prefix=prefix, suffix=suffix, decimals=decimals),
        )
    )
    style_fig(fig, height, legend=False)
    fig.update_yaxes(title=y_title, range=headroom(vals, 1.28))
    df_out = export_df if export_df is not None else pd.DataFrame({"Category": lbls, "Value": vals})
    show_chart(fig, key, export_df=df_out, export_name=export_name or key)


def hbar_chart(series: pd.Series, key, color=STD_BLUE, top_n=15, prefix: str = "",
               export_df: pd.DataFrame | None = None, export_name: str | None = None):
    s_all = series.sort_values(ascending=False)
    s = s_all.head(top_n).sort_values(ascending=True)
    fig = go.Figure(
        go.Bar(
            x=s.values, y=s.index.astype(str), orientation="h", marker_color=color,
            hovertemplate="<b>%{y}</b><br>" + ("₹" if prefix == "₹" else "") + "%{x:,.0f}<extra></extra>",
            **bar_labels(s.values, prefix=prefix),
        )
    )
    style_fig(fig, max(260, 36 * len(s) + 60), legend=False)
    fig.update_xaxes(range=[0, float(s.max()) * 1.18 if len(s) and s.max() > 0 else 1], showgrid=True, gridcolor=GRID_RGBA)
    fig.update_yaxes(showgrid=False)
    df_out = export_df if export_df is not None else s_all.reset_index()
    show_chart(fig, key, export_df=df_out, export_name=export_name or key)


def donut_chart(labels, values, key, center_text="", colors=None, height=340, prefix: str = "",
                export_df: pd.DataFrame | None = None, export_name: str | None = None):
    names = [str(x) for x in labels]
    vals = list(values)
    total = sum(vals) or 1
    shares = [v / total * 100 for v in vals]
    if labels_on():
        if prefix == "₹":
            legend_names = [f"{nm}: {fmt_inr(v)} ({p:.1f}%)" for nm, v, p in zip(names, vals, shares)]
        else:
            legend_names = [f"{nm}: {v:,.0f} ({p:.1f}%)" for nm, v, p in zip(names, vals, shares)]
    else:
        legend_names = names
    on_slice = [f"{p:.1f}%" if labels_on() and p >= 5 else "" for p in shares]
    fig = go.Figure(
        go.Pie(
            labels=legend_names, values=values, hole=0.62, sort=False, customdata=names,
            marker=dict(colors=colors or CAT_COLORS, line=dict(color="rgba(255,255,255,0.65)", width=1.5)),
            text=on_slice, textinfo="text", textposition="inside", insidetextorientation="horizontal",
            insidetextfont=dict(size=LABEL_SIZE, color="white"),
            hovertemplate="<b>%{customdata}</b><br>%{value:,.0f} (%{percent})<extra></extra>",
        )
    )
    legend_h = 24 * len(names) + 20
    ring_h = max(height - 60, legend_h)
    style_fig(fig, ring_h + legend_h + 20, legend=True)
    fig.update_layout(
        margin=dict(l=10, r=10, t=10, b=legend_h + 10),
        legend=dict(orientation="v", yanchor="top", y=-0.03, xanchor="center", x=0.5),
        annotations=[dict(text=center_text, x=0.5, y=0.5, showarrow=False, font=dict(size=15))],
    )
    df_out = export_df if export_df is not None else pd.DataFrame({
        "Category": names, "Value": vals, "Share (%)": [round(p, 2) for p in shares]
    })
    show_chart(fig, key, export_df=df_out, export_name=export_name or key)


def _secret(name: str, default=None):
    try:
        return st.secrets[name] if name in st.secrets else default
    except Exception:
        return default


def _remove_white_background_png(raw_bytes: bytes, threshold: int = 242) -> bytes:
    img = Image.open(BytesIO(raw_bytes)).convert("RGBA")
    pixels = img.getdata()
    new_pixels = [
        (r, g, b, 0) if (r >= threshold and g >= threshold and b >= threshold) else (r, g, b, a)
        for (r, g, b, a) in pixels
    ]
    img.putdata(new_pixels)
    out = BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


@st.cache_data(ttl=86400, show_spinner=False)
def _fetch_transparent_logo(url: str) -> str:
    try:
        req = urllib.request.Request(
            url,
            headers={"User-Agent": "Mozilla/5.0 (Alliance-Library-Dashboard)"},
        )
        with urllib.request.urlopen(req, timeout=8) as resp:
            raw = resp.read()
        cleaned = _remove_white_background_png(raw)
        return "data:image/png;base64," + base64.b64encode(cleaned).decode()
    except Exception:
        return url


@st.cache_data(ttl=86400, show_spinner=False)
def _resolve_logo_uri() -> str:
    configured_url = str(_secret("logo_url", "") or "").strip() or DEFAULT_LOGO_URL
    if configured_url.startswith(("http://", "https://")):
        return _fetch_transparent_logo(configured_url)
    try:
        base = Path(__file__).parent
    except NameError:
        base = Path.cwd()
    for path in (base / "assets" / "logo.png", base / "logo.png"):
        if path.is_file():
            cleaned = _remove_white_background_png(path.read_bytes())
            return "data:image/png;base64," + base64.b64encode(cleaned).decode()
    return DEFAULT_LOGO_URL


def logo_html(css_class: str = "site-logo") -> str:
    uri = html.escape(_resolve_logo_uri(), quote=True)
    return f'<div class="{css_class}"><img src="{uri}" alt="Alliance University NAAC A+ Logo"></div>'


def _app_link(secret_key: str, env_key: str, fallback: str) -> str:
    val = str(_secret(secret_key, "") or os.environ.get(env_key, "") or "").strip()
    return val if val else fallback


def site_header(active: str) -> None:
    usage_url = html.escape(_app_link("usage_app_url", "USAGE_APP_URL", DEFAULT_USAGE_APP_URL), quote=True)
    acq_url = html.escape(_app_link("acquisition_app_url", "ACQUISITION_APP_URL", DEFAULT_ACQUISITION_APP_URL), quote=True)
    er_url = html.escape(_app_link("eresources_app_url", "ERESOURCES_APP_URL", DEFAULT_ERESOURCES_APP_URL), quote=True)
    admin_url = "./admin" if active != "admin" else "./"
    admin_label = "Admin" if active != "admin" else "Dashboard"
    admin_active = ' class="active"' if active == "admin" else ""
    on = lambda key: ' class="active"' if key == active else ""

    st.markdown(
        f'<div class="site-header">'
        f'<div class="site-brand">{logo_html()}<div class="site-name"><b>CENTRAL LIBRARY</b></div></div>'
        f'<div class="site-center">Library Data Portal</div>'
        f'<div class="site-nav">'
        f'<a href="{usage_url}" target="_blank" rel="noopener noreferrer"{on("usage")}>Circulation</a>'
        f'<a href="{acq_url}" target="_blank" rel="noopener noreferrer"{on("acquisition")}>Acquisition</a>'
        f'<a href="{er_url}" target="_self"{on("eresources")}>E-Resources</a>'
        f'<a href="{admin_url}" target="_self"{admin_active}>{admin_label}</a>'
        f'</div>'
        f'</div>',
        unsafe_allow_html=True,
    )


def page_up_button() -> None:
    st.markdown(
        """
<button id="page-up-btn" type="button" title="Page Up" aria-label="Page Up">↑ Page Up</button>
<script>
(function() {
  const btn = document.getElementById("page-up-btn");
  if (!btn) return;
  const scrollTarget = () =>
    document.querySelector('[data-testid="stMain"]') || document.scrollingElement || document.documentElement;
  const toggleBtn = () => {
    const el = scrollTarget();
    const y = (el ? el.scrollTop : 0) || window.scrollY || document.documentElement.scrollTop || 0;
    if (y > 220) btn.classList.add("visible");
    else btn.classList.remove("visible");
  };
  btn.onclick = () => {
    const el = scrollTarget();
    if (el && el.scrollTo) el.scrollTo({ top: 0, behavior: "smooth" });
    window.scrollTo({ top: 0, behavior: "smooth" });
  };
  const mainEl = document.querySelector('[data-testid="stMain"]');
  if (mainEl) mainEl.addEventListener("scroll", toggleBtn, { passive: true });
  window.addEventListener("scroll", toggleBtn, { passive: true });
  setTimeout(toggleBtn, 150);
})();
</script>
""",
        unsafe_allow_html=True,
    )


try:
    from zoneinfo import ZoneInfo
    IST = ZoneInfo("Asia/Kolkata")
except Exception:
    IST = None


def site_footer() -> None:
    yr = datetime.now(IST).year if IST else datetime.now().year
    st.markdown(
        f'<div class="site-footer">© {yr} {html.escape(FOOTER_COPYRIGHT)}</div>',
        unsafe_allow_html=True,
    )
    page_up_button()


def render_sticky_filter_bar(slot, active_items: list[tuple[str, list[str]]]) -> None:
    chips = []
    for label, vals in active_items:
        if vals:
            joined = html.escape(", ".join(str(v) for v in vals))
            chips.append(f'<span class="sf-chip"><b>{html.escape(label)}:</b> {joined}</span>')
    if chips:
        slot.markdown(
            f'<div class="sticky-filters"><span class="sf-label">Applied filters</span>{"".join(chips)}</div>',
            unsafe_allow_html=True,
        )


def sidebar_title(text: str, admin: bool = False) -> None:
    badge = '<div class="admin-badge">Admin console</div>' if admin else ""
    st.sidebar.markdown(f'<div class="side-title">{text}</div>{badge}', unsafe_allow_html=True)


STRETCH = {"width": "stretch"} if _NEW_WIDTH_API else {"use_container_width": True}


# =====================================================================
# 2. DUAL-SCHEMA E-RESOURCES PARSER (USAGE LOGS + EXPENDITURE REGISTER)
# =====================================================================
# Schema A (Database Usage):
#   Year | Month_Num | Month | Date | Subject_Name | Database | Searches |
#   Downloads_Investigations | Total_Usage | Metric_Basis
#
# Schema B (E-Resource Expenditure & Procurement):
#   SL. No | Resource_Name | Sub. Period | Indent | Indent Date | PO | PO Date |
#   Proforma Invoice | Tax Invoice | Invoice Date | Payment Status |
#   MOU/ Agreement | Receipt | Amount | Category | School_Name

MONTH_NUM_TO_ABBR = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun",
    7: "Jul", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec",
}
MONTH_NAME_TO_NUM = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6,
    "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}


def _norm_key(col_name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(col_name).lower())


def _clean_col(s: pd.Series, default: str = "Not specified") -> pd.Series:
    out = s.fillna(default).astype(str).str.strip()
    return out.mask(out.str.lower().isin(["", "nan", "none", "nat", "-", "nil"]), default)


def _parse_numeric_series(s: pd.Series) -> pd.Series:
    cleaned = (
        s.astype(str)
        .str.replace("₹", "", regex=False)
        .str.replace("Rs.", "", regex=False)
        .str.replace("Rs", "", regex=False)
        .str.replace(",", "", regex=False)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce").fillna(0.0)


def _standardise_month_abbr(val) -> str:
    if pd.isna(val):
        return "Not specified"
    s = str(val).strip().lower()
    if s in MONTH_NAME_TO_NUM:
        return MONTH_NUM_TO_ABBR[MONTH_NAME_TO_NUM[s]]
    if len(s) >= 3 and s[:3] in MONTH_NAME_TO_NUM:
        return MONTH_NUM_TO_ABBR[MONTH_NAME_TO_NUM[s[:3]]]
    return "Not specified"


def _parse_usage_sheet(df: pd.DataFrame, col_lookup: dict) -> pd.DataFrame | None:
    """Parse Database Usage sheet:
    Year, Month_Num, Month, Date, Subject_Name, Database, Searches,
    Downloads_Investigations, Total_Usage, Metric_Basis
    """
    usage_signals = {"database", "searches", "downloadsinvestigations", "totalusage", "metricbasis"}
    if not (usage_signals & set(col_lookup.keys())):
        return None
    # Distinguish from expenditure sheet
    if "amount" in col_lookup or "taxinvoice" in col_lookup or "paymentstatus" in col_lookup:
        return None

    out = pd.DataFrame(index=df.index)

    db_col = next((col_lookup[k] for k in ("database", "databasename", "resourcename", "eresource") if k in col_lookup), None)
    subj_col = next((col_lookup[k] for k in ("subjectname", "subject", "discipline") if k in col_lookup), None)
    basis_col = next((col_lookup[k] for k in ("metricbasis", "basis", "metric", "usagetype") if k in col_lookup), None)

    out["Database"] = _clean_col(df[db_col]) if db_col else "Not specified"
    out["Subject_Name"] = _clean_col(df[subj_col]) if subj_col else "Not specified"
    out["Metric_Basis"] = _clean_col(df[basis_col]) if basis_col else "Not specified"

    srch_col = next((col_lookup[k] for k in ("searches", "search", "queries") if k in col_lookup), None)
    dl_col = next((col_lookup[k] for k in ("downloadsinvestigations", "downloads", "investigations", "fulltext") if k in col_lookup), None)
    tot_col = next((col_lookup[k] for k in ("totalusage", "usage", "total", "count") if k in col_lookup), None)

    out["Searches"] = _parse_numeric_series(df[srch_col]) if srch_col else 0.0
    out["Downloads_Investigations"] = _parse_numeric_series(df[dl_col]) if dl_col else 0.0
    if tot_col:
        tot_vals = _parse_numeric_series(df[tot_col])
        out["Total_Usage"] = tot_vals.where(tot_vals > 0, out["Searches"] + out["Downloads_Investigations"])
    else:
        out["Total_Usage"] = out["Searches"] + out["Downloads_Investigations"]

    # Date, Year, Month_Num, Month handling
    date_col = next((col_lookup[k] for k in ("date", "usagedate", "perioddate") if k in col_lookup), None)
    yr_col = next((col_lookup[k] for k in ("year", "calendaryear") if k in col_lookup), None)
    mnum_col = next((col_lookup[k] for k in ("monthnum", "monthnumber", "monthno") if k in col_lookup), None)
    mon_col = next((col_lookup[k] for k in ("month", "monthname") if k in col_lookup), None)

    parsed_date = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True) if date_col else pd.Series(pd.NaT, index=df.index)
    yr_num = pd.to_numeric(df[yr_col], errors="coerce") if yr_col else pd.Series(float("nan"), index=df.index)
    m_num = pd.to_numeric(df[mnum_col], errors="coerce") if mnum_col else pd.Series(float("nan"), index=df.index)

    if mon_col:
        m_from_name = df[mon_col].astype(str).str.strip().str.lower().map(MONTH_NAME_TO_NUM)
        m_num = m_num.fillna(m_from_name)

    # Synthesize Date where Date is NaT but Year & Month_Num are available
    synth_mask = parsed_date.isna() & yr_num.notna() & m_num.notna()
    if synth_mask.any():
        synth_dates = pd.to_datetime(
            dict(
                year=yr_num.loc[synth_mask].astype(int),
                month=m_num.loc[synth_mask].astype(int).clip(1, 12),
                day=1,
            ),
            errors="coerce",
        )
        parsed_date = parsed_date.where(~synth_mask, synth_dates)

    out["Date"] = parsed_date
    out["Year_Raw"] = yr_num.fillna(parsed_date.dt.year)
    out["Month_Num"] = m_num.fillna(parsed_date.dt.month)

    if mon_col:
        mon_abbr = df[mon_col].map(_standardise_month_abbr)
        fallback_abbr = out["Month_Num"].map(lambda x: MONTH_NUM_TO_ABBR.get(int(x), "Not specified") if pd.notna(x) else "Not specified")
        out["Month_Raw"] = mon_abbr.where(mon_abbr != "Not specified", fallback_abbr)
    else:
        out["Month_Raw"] = out["Month_Num"].map(lambda x: MONTH_NUM_TO_ABBR.get(int(x), "Not specified") if pd.notna(x) else "Not specified")

    # Drop completely empty rows
    valid = ~(
        (out["Database"] == "Not specified")
        & (out["Total_Usage"] == 0)
        & (out["Searches"] == 0)
        & (out["Downloads_Investigations"] == 0)
    )
    return out.loc[valid].reset_index(drop=True)


def _parse_expenditure_sheet(df: pd.DataFrame, col_lookup: dict) -> pd.DataFrame | None:
    """Parse E-Resource Expenditure & Procurement Workflow sheet:
    SL. No, Resource_Name, Sub. Period, Indent, Indent Date, PO, PO Date,
    Proforma Invoice, Tax Invoice, Invoice Date, Payment Status,
    MOU/ Agreement, Receipt, Amount, Category, School_Name
    """
    exp_signals = {
        "resourcename", "subperiod", "indent", "indentdate", "po", "podate",
        "proformainvoice", "taxinvoice", "paymentstatus", "mouagreement", "receipt", "amount",
    }
    if not (exp_signals & set(col_lookup.keys())):
        return None
    # Distinguish from usage sheet
    if {"searches", "downloadsinvestigations", "totalusage"} & set(col_lookup.keys()):
        return None

    out = pd.DataFrame(index=df.index)

    def _get_text(keys: tuple, default: str = "Not specified") -> pd.Series:
        c = next((col_lookup[k] for k in keys if k in col_lookup), None)
        return _clean_col(df[c], default=default) if c else pd.Series(default, index=df.index)

    def _get_date(keys: tuple) -> pd.Series:
        c = next((col_lookup[k] for k in keys if k in col_lookup), None)
        return pd.to_datetime(df[c], errors="coerce", dayfirst=True) if c else pd.Series(pd.NaT, index=df.index)

    out["SL_No"] = _get_text(("slno", "sno", "srno", "serialno"), default="—")
    out["Resource_Name"] = _get_text(("resourcename", "resource", "databasename", "database", "eresource"))
    out["Sub_Period"] = _get_text(("subperiod", "subscriptionperiod", "period", "validity"))
    out["Indent"] = _get_text(("indent", "indentno", "indentnumber"), default="Pending")
    out["Indent_Date"] = _get_date(("indentdate",))
    out["PO"] = _get_text(("po", "pono", "ponumber", "purchaseorder"), default="Pending")
    out["PO_Date"] = _get_date(("podate", "purchaseorderdate"))
    out["Proforma_Invoice"] = _get_text(("proformainvoice", "pi", "pino", "proforma"), default="Pending")
    out["Tax_Invoice"] = _get_text(("taxinvoice", "invoice", "invoiceno", "invoicenumber"), default="Pending")
    out["Invoice_Date"] = _get_date(("invoicedate", "billdate"))
    out["Payment_Status"] = _get_text(("paymentstatus", "status", "payment"), default="Pending")
    out["MOU_Agreement"] = _get_text(("mouagreement", "mou", "agreement", "contract"), default="Pending")
    out["Receipt"] = _get_text(("receipt", "receiptno", "acknowledgement", "voucher"), default="Pending")
    out["Category"] = _get_text(("category", "resourcetype", "type", "format"))
    out["School_Name"] = _get_text(("schoolname", "school", "schoolinstitute", "department", "dept"))

    amt_col = next((col_lookup[k] for k in ("amount", "expenditure", "expenditureinr", "totalamount", "cost", "inr") if k in col_lookup), None)
    out["Amount_INR"] = _parse_numeric_series(df[amt_col]) if amt_col else 0.0

    # Primary Date for period grouping: Invoice Date -> PO Date -> Indent Date -> parsed from Sub. Period
    primary_date = out["Invoice_Date"].fillna(out["PO_Date"]).fillna(out["Indent_Date"])
    out["Date"] = primary_date

    # Extract year hint from Sub. Period (e.g., "Jan 2026 - Dec 2026" or "2026-27")
    sub_yr = out["Sub_Period"].str.extract(r"(20\d{2}\s*[-–]\s*\d{2,4}|20\d{2})", expand=False).fillna("")
    out["Sub_Period_Year_Hint"] = sub_yr.str.replace(r"\s+", "", regex=True)

    # Drop completely empty rows
    valid = ~((out["Resource_Name"] == "Not specified") & (out["Amount_INR"] == 0))
    return out.loc[valid].reset_index(drop=True)


def classify_and_parse_eresources(files) -> dict:
    usage_frames, exp_frames, skipped = [], [], []
    for f in files:
        raw = f.getvalue()
        fname = f.name
        try:
            xl = pd.ExcelFile(BytesIO(raw), engine="calamine")
        except Exception:
            try:
                xl = pd.ExcelFile(BytesIO(raw))
            except Exception:
                skipped.append(f"{fname} (unreadable)")
                continue

        matched_any = False
        for sheet in xl.sheet_names:
            try:
                df_raw = xl.parse(sheet)
            except Exception:
                skipped.append(f"{fname} -> {sheet} (read error)")
                continue

            df_clean = df_raw.loc[:, ~df_raw.columns.astype(str).str.startswith("Unnamed:")].copy()
            df_clean.columns = [str(c).strip() for c in df_clean.columns]
            if df_clean.empty:
                continue

            col_lookup = {_norm_key(c): c for c in df_clean.columns}
            has_student_cols = {"membershipstatus", "faceregistrationstatus"}.issubset(col_lookup.keys())
            has_footfall_cols = {"footfall", "date"}.issubset(col_lookup.keys()) and "schoolname" in col_lookup
            has_circ_cols = {"checkout", "checkin", "renewal"}.issubset(col_lookup.keys())
            if has_student_cols or has_footfall_cols or has_circ_cols:
                continue

            u_parsed = _parse_usage_sheet(df_clean, col_lookup)
            if u_parsed is not None and not u_parsed.empty:
                u_parsed["_Source_File"] = fname
                u_parsed["_Source_Sheet"] = str(sheet)
                usage_frames.append(u_parsed)
                matched_any = True
                continue

            e_parsed = _parse_expenditure_sheet(df_clean, col_lookup)
            if e_parsed is not None and not e_parsed.empty:
                e_parsed["_Source_File"] = fname
                e_parsed["_Source_Sheet"] = str(sheet)
                exp_frames.append(e_parsed)
                matched_any = True
                continue

        if not matched_any:
            skipped.append(f"{fname} (no e-resource usage or expenditure columns detected)")

    usage_df = pd.concat(usage_frames, ignore_index=True) if usage_frames else pd.DataFrame()
    exp_df = pd.concat(exp_frames, ignore_index=True) if exp_frames else pd.DataFrame()
    return {"usage": usage_df, "expenditure": exp_df, "skipped": skipped}


CYCLES = {
    "Academic Year (Jul–Jun)": ("Academic_Year", 7),
    "Financial Year (Apr–Mar)": ("Financial_Year", 4),
    "Calendar Year (Jan–Dec)": ("Calendar_Year", 1),
}


def month_order_labels(cycle: str) -> list:
    if cycle.startswith("Academic"):
        order = [7, 8, 9, 10, 11, 12, 1, 2, 3, 4, 5, 6]
    elif cycle.startswith("Financial"):
        order = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]
    else:
        order = list(range(1, 13))
    return [pd.Timestamp(2026, m, 1).strftime("%b") for m in order]


def quarter_map(cycle: str) -> dict:
    months = month_order_labels(cycle)
    return {f"Q{i + 1} ({months[i * 3]}–{months[i * 3 + 2]})": months[i * 3:i * 3 + 3] for i in range(4)}


def enrich_periods(df: pd.DataFrame, is_usage: bool = False) -> pd.DataFrame:
    if df.empty:
        return df.copy()
    out = df.copy()
    has_dates = out["Date"].notna()
    out["Calendar_Year"] = "Not specified"
    out["Financial_Year"] = "Not specified"
    out["Academic_Year"] = "Not specified"
    out["MonthName"] = "Not specified"

    if has_dates.any():
        d_sub = out.loc[has_dates, "Date"]
        out.loc[has_dates, "Calendar_Year"] = d_sub.dt.year.astype(str)
        fy_start = d_sub.dt.year.where(d_sub.dt.month >= 4, d_sub.dt.year - 1)
        out.loc[has_dates, "Financial_Year"] = fy_start.astype(str) + "-" + ((fy_start + 1) % 100).astype(str).str.zfill(2)
        ay_start = d_sub.dt.year.where(d_sub.dt.month >= 7, d_sub.dt.year - 1)
        out.loc[has_dates, "Academic_Year"] = ay_start.astype(str) + "-" + ((ay_start + 1) % 100).astype(str).str.zfill(2)
        out.loc[has_dates, "MonthName"] = d_sub.dt.strftime("%b")

    if is_usage and "Month_Raw" in out.columns:
        out["MonthName"] = out["MonthName"].where(out["MonthName"] != "Not specified", out["Month_Raw"])

    for idx in out.index[~has_dates]:
        hint_parts = [str(out.at[idx, "_Source_Sheet"]), str(out.at[idx, "_Source_File"])]
        if not is_usage and "Sub_Period_Year_Hint" in out.columns:
            hint_parts.insert(0, str(out.at[idx, "Sub_Period_Year_Hint"]))
        if is_usage and "Year_Raw" in out.columns and pd.notna(out.at[idx, "Year_Raw"]):
            hint_parts.insert(0, str(int(out.at[idx, "Year_Raw"])))
        src_hint = " ".join(hint_parts)

        m_ay = re.search(r"(20\d{2}\s*[-–]\s*\d{2,4})", src_hint)
        m_yr = re.search(r"(20\d{2})", src_hint)
        if m_ay:
            yr_str = re.sub(r"\s+", "", m_ay.group(1))
            out.at[idx, "Academic_Year"] = yr_str
            out.at[idx, "Financial_Year"] = yr_str
            out.at[idx, "Calendar_Year"] = yr_str[:4]
        elif m_yr:
            yr = m_yr.group(1)
            out.at[idx, "Calendar_Year"] = yr
            out.at[idx, "Academic_Year"] = f"{yr}-{str((int(yr) + 1) % 100).zfill(2)}"
            out.at[idx, "Financial_Year"] = f"{yr}-{str((int(yr) + 1) % 100).zfill(2)}"

    return out


def reset_filters() -> None:
    for k in list(st.session_state.keys()):
        if str(k).startswith("er_chk|"):
            st.session_state[k] = False
    if "er_search_query" in st.session_state:
        st.session_state["er_search_query"] = ""


def set_group(group: str, options: list, value: bool) -> None:
    for o in options:
        st.session_state[f"er_chk|{group}|{o}"] = value


def check_filter(label: str, options: list, group: str, note: str = "") -> list:
    with st.sidebar.expander(label, expanded=False):
        if not options:
            st.caption("No options available.")
            return []
        left, right = st.columns(2)
        left.button("Select all", key=f"er_all|{group}", on_click=set_group, args=(group, options, True), **STRETCH)
        right.button("Clear", key=f"er_clear|{group}", on_click=set_group, args=(group, options, False), **STRETCH)
        box = st.container(height=260) if len(options) > 8 else st.container()
        with box:
            picked = [o for o in options if st.checkbox(str(o), key=f"er_chk|{group}|{o}")]
        if note:
            st.caption(note)
    return picked


# =====================================================================
# 3. SHARED GOOGLE DRIVE STORE & LOCAL FALLBACK
# =====================================================================
DATA_DIR = Path(os.environ.get("LIBRARY_DATA_DIR", "library_data"))
DATA_DIR.mkdir(parents=True, exist_ok=True)
ALLOWED_EXT = (".xlsx", ".xls")


class DiskFile:
    def __init__(self, path: Path):
        self.name = path.name
        self._path = path

    def getvalue(self) -> bytes:
        return self._path.read_bytes()


class MemFile:
    def __init__(self, name: str, raw: bytes):
        self.name = name
        self._raw = raw

    def getvalue(self) -> bytes:
        return self._raw


def _folder_id(raw) -> str:
    m = re.search(r"folders/([A-Za-z0-9_-]+)", str(raw))
    return m.group(1) if m else str(raw).strip()


GDRIVE_FOLDER_ID = _folder_id(_secret("gdrive_folder_id", "")) if _secret("gdrive_folder_id") else ""
GDRIVE_ENABLED = bool(GDRIVE_FOLDER_ID and _secret("gcp_service_account"))
DATA_SOURCE = "gdrive" if GDRIVE_ENABLED else "local"
DRIVE_TTL = max(60, int(float(_secret("drive_refresh_minutes", 10)) * 60))
MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MIME_XLS = "application/vnd.ms-excel"
MIME_GSHEET = "application/vnd.google-apps.spreadsheet"
MIME_FOLDER = "application/vnd.google-apps.folder"


def drive_service_email() -> str:
    try:
        return str(st.secrets["gcp_service_account"]["client_email"])
    except Exception:
        return "—"


def _drive_service():
    from google.oauth2 import service_account
    from googleapiclient.discovery import build

    info = dict(st.secrets["gcp_service_account"])
    info["private_key"] = str(info.get("private_key", "")).replace("\\n", "\n")
    creds = service_account.Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/drive.readonly"]
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def _list_subfolders(svc, root_id: str) -> list:
    folder_ids = [root_id]
    queue = [root_id]
    while queue:
        parent = queue.pop(0)
        token = None
        while True:
            resp = svc.files().list(
                q=f"'{parent}' in parents and mimeType = '{MIME_FOLDER}' and trashed = false",
                pageSize=100,
                pageToken=token,
                fields="nextPageToken, files(id, name)",
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            ).execute()
            for f in resp.get("files", []):
                folder_ids.append(f["id"])
                queue.append(f["id"])
            token = resp.get("nextPageToken")
            if not token:
                break
    return folder_ids


def _drive_list(folder_id: str) -> list:
    svc = _drive_service()
    all_folders = _list_subfolders(svc, folder_id)
    parents_clause = " or ".join(f"'{fid}' in parents" for fid in all_folders)
    q = (
        f"({parents_clause}) and trashed = false and "
        f"(mimeType = '{MIME_XLSX}' or mimeType = '{MIME_XLS}' or mimeType = '{MIME_GSHEET}')"
    )
    items, token = [], None
    while True:
        resp = svc.files().list(
            q=q,
            pageSize=100,
            pageToken=token,
            fields="nextPageToken, files(id, name, mimeType, modifiedTime, size)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        items += resp.get("files", [])
        token = resp.get("nextPageToken")
        if not token:
            break
    return sorted(items, key=lambda i: i["name"].lower())


def _drive_download(svc, item: dict, retries: int = 3) -> bytes:
    from googleapiclient.http import MediaIoBaseDownload

    for attempt in range(1, retries + 1):
        try:
            buf = BytesIO()
            if item["mimeType"] == MIME_GSHEET:
                req = svc.files().export_media(fileId=item["id"], mimeType=MIME_XLSX)
            else:
                req = svc.files().get_media(fileId=item["id"], supportsAllDrives=True)
            downloader = MediaIoBaseDownload(buf, req, chunksize=1024 * 1024)
            done = False
            while not done:
                _, done = downloader.next_chunk()
            return buf.getvalue()
        except Exception:
            if attempt == retries:
                raise
            time.sleep(attempt)


def _load_drive(signature: tuple) -> dict:
    svc = _drive_service()
    files = []
    for fid, _mod, name, mime in signature:
        raw = _drive_download(svc, {"id": fid, "mimeType": mime})
        if not name.lower().endswith(ALLOWED_EXT):
            name += ".xlsx"
        files.append(MemFile(name, raw))
    return classify_and_parse_eresources(files)


def stored_files() -> list:
    return sorted(p for p in DATA_DIR.iterdir() if p.is_file() and p.suffix.lower() in ALLOWED_EXT)


def data_signature() -> tuple:
    return tuple((p.name, p.stat().st_mtime_ns, p.stat().st_size) for p in stored_files())


def _load_local(signature: tuple) -> dict:
    return classify_and_parse_eresources([DiskFile(DATA_DIR / name) for name, _, _ in signature])


def _iso_ts(s: str) -> float:
    return datetime.fromisoformat(s.replace("Z", "+00:00")).timestamp()


def prepare_er_data(parsed: dict) -> dict:
    u_df = enrich_periods(parsed["usage"], is_usage=True)
    e_df = enrich_periods(parsed["expenditure"], is_usage=False)

    years_map = {}
    for col, _ in CYCLES.values():
        y_set = set()
        if not u_df.empty and col in u_df.columns:
            y_set.update(v for v in u_df[col].dropna().astype(str).unique() if v != "Not specified")
        if not e_df.empty and col in e_df.columns:
            y_set.update(v for v in e_df[col].dropna().astype(str).unique() if v != "Not specified")
        years_map[col] = sorted(y_set)

    # Combined Resource / Database names across both sheets
    res_set = set()
    if not u_df.empty and "Database" in u_df.columns:
        res_set.update(u_df["Database"].dropna().astype(str).unique())
    if not e_df.empty and "Resource_Name" in e_df.columns:
        res_set.update(e_df["Resource_Name"].dropna().astype(str).unique())

    options_map = {
        "Resource": sorted(res_set),
        "Subject_Name": sorted(u_df["Subject_Name"].dropna().astype(str).unique()) if not u_df.empty else [],
        "Metric_Basis": sorted(u_df["Metric_Basis"].dropna().astype(str).unique()) if not u_df.empty else [],
        "School_Name": sorted(e_df["School_Name"].dropna().astype(str).unique()) if not e_df.empty else [],
        "Category": sorted(e_df["Category"].dropna().astype(str).unique()) if not e_df.empty else [],
        "Payment_Status": sorted(e_df["Payment_Status"].dropna().astype(str).unique()) if not e_df.empty else [],
        "Sub_Period": sorted(e_df["Sub_Period"].dropna().astype(str).unique()) if not e_df.empty else [],
    }
    return {
        "usage_df": u_df,
        "exp_df": e_df,
        "years": years_map,
        "options": options_map,
        "skipped": parsed["skipped"],
    }


@st.cache_resource
def _er_store(scope: str = "eresources_shared_drive", version: int = 4) -> dict:
    return {"data": None, "signature": None, "files": [], "checked": 0.0, "error": None}


def refresh_er_store(store: dict, force: bool = False) -> None:
    try:
        if DATA_SOURCE == "gdrive":
            items = _drive_list(GDRIVE_FOLDER_ID)
            signature = tuple((i["id"], i["modifiedTime"], i["name"], i["mimeType"]) for i in items)
            files = [{"name": i["name"], "size": int(i.get("size") or 0), "ts": _iso_ts(i["modifiedTime"])}
                     for i in items]
            loader = _load_drive
        else:
            signature = data_signature()
            files = [{"name": p.name, "size": p.stat().st_size, "ts": p.stat().st_mtime} for p in stored_files()]
            loader = _load_local
        if force or signature != store["signature"]:
            prepared = prepare_er_data(loader(signature)) if signature else None
            store.update(data=prepared, signature=signature)
        store.update(files=files, error=None)
    except Exception as e:
        store["error"] = f"{type(e).__name__}: {e}"
    finally:
        store["checked"] = time.time()


def get_er_data():
    store = _er_store()
    age = time.time() - store["checked"]
    if DATA_SOURCE == "local":
        if data_signature() != store["signature"]:
            with st.spinner("Loading e-resource data…"):
                refresh_er_store(store)
    elif store["signature"] is None:
        if not store["error"] or age > 30:
            with st.spinner("Loading e-resource data from Source…"):
                refresh_er_store(store)
    elif age > DRIVE_TTL:
        refresh_er_store(store)
    if store["error"]:
        st.session_state["er_drive_error"] = store["error"]
    else:
        st.session_state.pop("er_drive_error", None)
    return store["data"]


def fmt_ts(ts: float) -> str:
    return datetime.fromtimestamp(ts, IST).strftime("%d %b %Y, %H:%M") if IST else datetime.fromtimestamp(ts).strftime("%d %b %Y, %H:%M")


def last_updated_text() -> str:
    try:
        infos = _er_store()["files"]
    except Exception:
        return "—"
    return fmt_ts(max(i["ts"] for i in infos)) if infos else "—"


def safe_name(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9._ -]", "_", Path(name).name)


def save_uploads(uploads) -> tuple:
    saved, rejected = [], []
    for f in uploads:
        raw = f.getvalue()
        name = safe_name(f.name)
        if not name.lower().endswith(ALLOWED_EXT):
            rejected.append(f"{f.name} (not an Excel file)")
            continue
        try:
            pd.ExcelFile(BytesIO(raw))
        except Exception:
            rejected.append(f"{f.name} (could not be read)")
            continue
        (DATA_DIR / name).write_bytes(raw)
        saved.append(name)
    return saved, rejected


def format_usage_display(u_df: pd.DataFrame) -> pd.DataFrame:
    if u_df.empty:
        return pd.DataFrame()
    out = pd.DataFrame()
    out["Year"] = u_df["Year_Raw"].fillna(0).astype(int).replace(0, "—")
    out["Month_Num"] = u_df["Month_Num"].fillna(0).astype(int).replace(0, "—")
    out["Month"] = u_df["Month_Raw"]
    out["Date"] = u_df["Date"].dt.strftime("%d-%b-%Y").fillna("—")
    out["Subject_Name"] = u_df["Subject_Name"]
    out["Database"] = u_df["Database"]
    out["Searches"] = u_df["Searches"].astype(int)
    out["Downloads_Investigations"] = u_df["Downloads_Investigations"].astype(int)
    out["Total_Usage"] = u_df["Total_Usage"].astype(int)
    out["Metric_Basis"] = u_df["Metric_Basis"]
    return out


def format_expenditure_display(e_df: pd.DataFrame) -> pd.DataFrame:
    if e_df.empty:
        return pd.DataFrame()
    out = pd.DataFrame()
    out["SL. No"] = e_df["SL_No"]
    out["Resource_Name"] = e_df["Resource_Name"]
    out["Sub. Period"] = e_df["Sub_Period"]
    out["Indent"] = e_df["Indent"]
    out["Indent Date"] = e_df["Indent_Date"].dt.strftime("%d-%b-%Y").fillna("—")
    out["PO"] = e_df["PO"]
    out["PO Date"] = e_df["PO_Date"].dt.strftime("%d-%b-%Y").fillna("—")
    out["Proforma Invoice"] = e_df["Proforma_Invoice"]
    out["Tax Invoice"] = e_df["Tax_Invoice"]
    out["Invoice Date"] = e_df["Invoice_Date"].dt.strftime("%d-%b-%Y").fillna("—")
    out["Payment Status"] = e_df["Payment_Status"]
    out["MOU/ Agreement"] = e_df["MOU_Agreement"]
    out["Receipt"] = e_df["Receipt"]
    out["Amount (₹)"] = e_df["Amount_INR"]
    out["Category"] = e_df["Category"]
    out["School_Name"] = e_df["School_Name"]
    return out


def build_cost_per_use_df(u_df: pd.DataFrame, e_df: pd.DataFrame) -> pd.DataFrame:
    """Join Usage and Expenditure by normalized Database / Resource_Name for Cost-Per-Use ROI."""
    if u_df.empty and e_df.empty:
        return pd.DataFrame()

    u_grp = pd.DataFrame(columns=["_key", "Database", "Searches", "Downloads_Investigations", "Total_Usage"])
    if not u_df.empty:
        tmp_u = u_df.copy()
        tmp_u["_key"] = tmp_u["Database"].astype(str).str.strip().str.lower()
        u_grp = tmp_u.groupby("_key", as_index=False).agg(
            Database=("Database", "first"),
            Searches=("Searches", "sum"),
            Downloads_Investigations=("Downloads_Investigations", "sum"),
            Total_Usage=("Total_Usage", "sum"),
        )

    e_grp = pd.DataFrame(columns=["_key", "Resource_Name", "Category", "School_Name", "Amount_INR"])
    if not e_df.empty:
        tmp_e = e_df.copy()
        tmp_e["_key"] = tmp_e["Resource_Name"].astype(str).str.strip().str.lower()
        e_grp = tmp_e.groupby("_key", as_index=False).agg(
            Resource_Name=("Resource_Name", "first"),
            Category=("Category", "first"),
            School_Name=("School_Name", "first"),
            Amount_INR=("Amount_INR", "sum"),
        )

    merged = pd.merge(u_grp, e_grp, on="_key", how="outer")
    merged["Resource"] = merged["Resource_Name"].fillna(merged["Database"])
    merged["Category"] = merged["Category"].fillna("—")
    merged["School_Name"] = merged["School_Name"].fillna("—")
    merged["Searches"] = merged["Searches"].fillna(0.0)
    merged["Downloads_Investigations"] = merged["Downloads_Investigations"].fillna(0.0)
    merged["Total_Usage"] = merged["Total_Usage"].fillna(0.0)
    merged["Amount_INR"] = merged["Amount_INR"].fillna(0.0)
    merged["Cost_Per_Use_INR"] = merged.apply(
        lambda r: round(r["Amount_INR"] / r["Total_Usage"], 2) if (r["Amount_INR"] > 0 and r["Total_Usage"] > 0) else 0.0,
        axis=1,
    )
    merged["Cost_Per_Download_INR"] = merged.apply(
        lambda r: round(r["Amount_INR"] / r["Downloads_Investigations"], 2)
        if (r["Amount_INR"] > 0 and r["Downloads_Investigations"] > 0)
        else 0.0,
        axis=1,
    )
    return merged[[
        "Resource", "Category", "School_Name", "Searches", "Downloads_Investigations",
        "Total_Usage", "Amount_INR", "Cost_Per_Use_INR", "Cost_Per_Download_INR"
    ]].sort_values(["Amount_INR", "Total_Usage"], ascending=False)


def build_er_export_workbook(u_df: pd.DataFrame, e_df: pd.DataFrame) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if u_df.empty and e_df.empty:
            pd.DataFrame({"Note": ["No e-resource data available"]}).to_excel(writer, index=False, sheet_name="Empty")
            return buf.getvalue()

        if not u_df.empty:
            u_df.groupby("Database", as_index=False)[["Searches", "Downloads_Investigations", "Total_Usage"]].sum().sort_values(
                "Total_Usage", ascending=False
            ).to_excel(writer, index=False, sheet_name="Usage_By_Database")

            u_df.groupby("Subject_Name", as_index=False)[["Searches", "Downloads_Investigations", "Total_Usage"]].sum().sort_values(
                "Total_Usage", ascending=False
            ).to_excel(writer, index=False, sheet_name="Usage_By_Subject")

        if not e_df.empty:
            e_df.groupby("Resource_Name", as_index=False)[["Amount_INR"]].sum().sort_values(
                "Amount_INR", ascending=False
            ).to_excel(writer, index=False, sheet_name="Spend_By_Resource")

            e_df.groupby("School_Name", as_index=False)[["Amount_INR"]].sum().sort_values(
                "Amount_INR", ascending=False
            ).to_excel(writer, index=False, sheet_name="Spend_By_School")

            e_df.groupby("Category", as_index=False)[["Amount_INR"]].sum().sort_values(
                "Amount_INR", ascending=False
            ).to_excel(writer, index=False, sheet_name="Spend_By_Category")

            e_df.groupby("Payment_Status", as_index=False).agg(
                Subscriptions=("Resource_Name", "count"),
                Amount_INR=("Amount_INR", "sum"),
            ).sort_values("Amount_INR", ascending=False).to_excel(writer, index=False, sheet_name="By_Payment_Status")

        cpu = build_cost_per_use_df(u_df, e_df)
        if not cpu.empty:
            cpu.to_excel(writer, index=False, sheet_name="Cost_Per_Use_ROI")

        if not u_df.empty:
            format_usage_display(u_df).to_excel(writer, index=False, sheet_name="Raw_Usage_Log")
        if not e_df.empty:
            format_expenditure_display(e_df).to_excel(writer, index=False, sheet_name="Raw_Expenditure_Register")
    return buf.getvalue()


# =====================================================================
# 4. ADMIN AUTH
# =====================================================================
if "er_is_admin" not in st.session_state:
    st.session_state["er_is_admin"] = False


def get_admin_password() -> str:
    try:
        if "admin_password" in st.secrets:
            return str(st.secrets["admin_password"]).strip()
        for key in st.secrets:
            section = st.secrets[key]
            if hasattr(section, "keys") and "admin_password" in section:
                return str(section["admin_password"]).strip()
    except Exception:
        pass
    return os.environ.get("ADMIN_PASSWORD", "").strip()


# =====================================================================
# 5. E-RESOURCES & DATABASE USAGE DASHBOARD
# =====================================================================
def dashboard_page():
    site_header("eresources")
    payload = get_er_data()
    if not payload or (payload["usage_df"].empty and payload["exp_df"].empty):
        st.info("No database usage or e-resource expenditure records found yet in the source.")
        st.sidebar.page_link(ADMIN_PAGE, label="Administrator login")
        return

    raw_u = payload["usage_df"]
    raw_e = payload["exp_df"]

    sidebar_title("Filters")
    st.sidebar.caption("Nothing ticked means all.")
    st.sidebar.toggle("Show data labels", value=True, key="er_show_labels")

    search_q = st.sidebar.text_input(
        "Quick search",
        placeholder="Database, Resource, PO, Invoice, Indent…",
        key="er_search_query",
    ).strip()

    with st.sidebar.expander("Year type", expanded=False):
        cycle = st.radio("Year type", list(CYCLES), key="er_year_type", label_visibility="collapsed")
    cycle_col = CYCLES[cycle][0]
    cycle_name = cycle.split(" (")[0]

    available_years = payload["years"].get(cycle_col, [])
    selected_years = check_filter("Year", available_years, f"year_{cycle_col}")

    quarters = quarter_map(cycle)
    selected_quarters = check_filter("Quarter", list(quarters), f"quarter_{cycle_col}")
    month_options = [m for q, ms in quarters.items() if not selected_quarters or q in selected_quarters for m in ms]
    selected_months = check_filter("Month", month_options, f"month_{cycle_col}")
    months = [m for m in month_options if not selected_months or m in selected_months]

    u_df = raw_u.copy()
    e_df = raw_e.copy()

    # Apply temporal filters to both Usage and Expenditure DataFrames
    if selected_years:
        if not u_df.empty and cycle_col in u_df.columns:
            u_df = u_df[u_df[cycle_col].isin(selected_years)]
        if not e_df.empty and cycle_col in e_df.columns:
            e_df = e_df[e_df[cycle_col].isin(selected_years)]

    if selected_months:
        if not u_df.empty and "MonthName" in u_df.columns:
            u_df = u_df[u_df["MonthName"].isin(months)]
        if not e_df.empty and "MonthName" in e_df.columns:
            e_df = e_df[e_df["MonthName"].isin(months)]

    # Unified Resource / Database filter (applies to both Usage & Expenditure)
    res_opts = payload["options"].get("Resource", [])
    picked_res = check_filter("Database / Resource", res_opts, "resource") if res_opts else []
    if picked_res:
        if not u_df.empty:
            u_df = u_df[u_df["Database"].isin(picked_res)]
        if not e_df.empty:
            e_df = e_df[e_df["Resource_Name"].isin(picked_res)]

    # Usage-specific filters
    subj_opts = payload["options"].get("Subject_Name", [])
    picked_subj = check_filter("Subject_Name (Usage)", subj_opts, "subject") if subj_opts else []
    if picked_subj and not u_df.empty:
        u_df = u_df[u_df["Subject_Name"].isin(picked_subj)]

    basis_opts = payload["options"].get("Metric_Basis", [])
    picked_basis = check_filter("Metric_Basis (Usage)", basis_opts, "basis") if basis_opts else []
    if picked_basis and not u_df.empty:
        u_df = u_df[u_df["Metric_Basis"].isin(picked_basis)]

    # Expenditure-specific filters
    sch_opts = payload["options"].get("School_Name", [])
    picked_sch = check_filter("School_Name (Expenditure)", sch_opts, "school") if sch_opts else []
    if picked_sch and not e_df.empty:
        e_df = e_df[e_df["School_Name"].isin(picked_sch)]

    cat_opts = payload["options"].get("Category", [])
    picked_cat = check_filter("Category (Expenditure)", cat_opts, "category") if cat_opts else []
    if picked_cat and not e_df.empty:
        e_df = e_df[e_df["Category"].isin(picked_cat)]

    pay_opts = payload["options"].get("Payment_Status", [])
    picked_pay = check_filter("Payment Status", pay_opts, "payment") if pay_opts else []
    if picked_pay and not e_df.empty:
        e_df = e_df[e_df["Payment_Status"].isin(picked_pay)]

    subp_opts = payload["options"].get("Sub_Period", [])
    picked_subp = check_filter("Sub. Period", subp_opts, "subperiod") if subp_opts else []
    if picked_subp and not e_df.empty:
        e_df = e_df[e_df["Sub_Period"].isin(picked_subp)]

    if search_q:
        q_low = search_q.lower()
        if not u_df.empty:
            u_mask = (
                u_df["Database"].astype(str).str.lower().str.contains(re.escape(q_low), na=False)
                | u_df["Subject_Name"].astype(str).str.lower().str.contains(re.escape(q_low), na=False)
                | u_df["Metric_Basis"].astype(str).str.lower().str.contains(re.escape(q_low), na=False)
            )
            u_df = u_df[u_mask]
        if not e_df.empty:
            e_search_cols = ["Resource_Name", "Sub_Period", "Indent", "PO", "Proforma_Invoice", "Tax_Invoice", "Receipt", "School_Name"]
            e_mask = pd.Series(False, index=e_df.index)
            for sc in e_search_cols:
                if sc in e_df.columns:
                    e_mask = e_mask | e_df[sc].astype(str).str.lower().str.contains(re.escape(q_low), na=False)
            e_df = e_df[e_mask]

    st.sidebar.button("Reset filters", on_click=reset_filters, **STRETCH)
    st.sidebar.divider()
    st.sidebar.caption(f"Last updated: {last_updated_text()}")
    st.sidebar.page_link(ADMIN_PAGE, label="Administrator login")

    active_filters = [
        ("Search", [search_q] if search_q else []),
        (cycle_name, selected_years),
        ("Quarter", selected_quarters),
        ("Month", selected_months),
        ("Database / Resource", picked_res),
        ("Subject", picked_subj),
        ("Metric Basis", picked_basis),
        ("School", picked_sch),
        ("Category", picked_cat),
        ("Payment Status", picked_pay),
        ("Sub. Period", picked_subp),
    ]
    render_sticky_filter_bar(st.empty(), active_filters)

    if u_df.empty and e_df.empty:
        st.info("No database usage or e-resource expenditure records match the active filter selection.")
        return

    # KPI Calculations
    total_usage = float(u_df["Total_Usage"].sum()) if not u_df.empty else 0.0
    total_searches = float(u_df["Searches"].sum()) if not u_df.empty else 0.0
    total_downloads = float(u_df["Downloads_Investigations"].sum()) if not u_df.empty else 0.0

    total_exp = float(e_df["Amount_INR"].sum()) if not e_df.empty else 0.0
    paid_mask = e_df["Payment_Status"].str.lower().str.contains(r"paid|settled|completed|cleared", na=False) if not e_df.empty else pd.Series(dtype=bool)
    paid_amt = float(e_df.loc[paid_mask, "Amount_INR"].sum()) if not e_df.empty else 0.0
    pending_amt = total_exp - paid_amt

    active_dbs = u_df.loc[u_df["Database"] != "Not specified", "Database"].nunique() if not u_df.empty else 0
    sub_resources = e_df.loc[e_df["Resource_Name"] != "Not specified", "Resource_Name"].nunique() if not e_df.empty else 0
    avg_cpu = (total_exp / total_usage) if (total_exp > 0 and total_usage > 0) else 0.0

    kpi_row(
        [
            ("Total database usage", n(total_usage), f"{n(total_searches)} searches · {n(total_downloads)} downloads", STD_BLUE),
            ("E-resource expenditure", fmt_inr(total_exp), f"Paid {fmt_inr(paid_amt)} · Pending {fmt_inr(pending_amt)}", STD_GREEN),
            ("Avg. cost per use", fmt_inr(avg_cpu, decimals=2) if avg_cpu > 0 else "—", "Total spend ÷ total usage", STD_ORANGE),
            ("Tracked resources", f"{n(active_dbs)} / {n(sub_resources)}", "Usage databases / subscribed items", STD_PURPLE),
        ]
    )
    st.write("")

    views = ["Overview", "Database Usage Analytics", "Expenditure & Schools", "Procurement Tracker & Cost/Use"]
    view = st.radio("View", views, horizontal=True, key="er_view", label_visibility="collapsed")

    if view == views[0]:
        insights = []
        if total_usage > 0 and not u_df.empty:
            r_top = u_df.groupby("Database")["Total_Usage"].sum().sort_values(ascending=False)
            if not r_top.empty and r_top.iloc[0] > 0:
                insights.append(("Most used database", str(r_top.index[0]), f"{r_top.iloc[0] / total_usage * 100:.1f}% · {n(r_top.iloc[0])} usage"))
        if total_exp > 0 and not e_df.empty:
            e_top = e_df.groupby("Resource_Name")["Amount_INR"].sum().sort_values(ascending=False)
            if not e_top.empty and e_top.iloc[0] > 0:
                insights.append(("Highest spend resource", str(e_top.index[0]), fmt_inr(e_top.iloc[0])))
        if total_usage > 0 and not u_df.empty:
            s_top = u_df[u_df["Subject_Name"] != "Not specified"].groupby("Subject_Name")["Total_Usage"].sum().sort_values(ascending=False)
            if not s_top.empty and s_top.iloc[0] > 0:
                insights.append(("Top subject area", str(s_top.index[0]), f"{n(s_top.iloc[0])} total usage"))
        if not u_df.empty and u_df["MonthName"].ne("Not specified").any():
            m_u = u_df[u_df["MonthName"] != "Not specified"].groupby("MonthName")["Total_Usage"].sum()
            if not m_u.empty and m_u.max() > 0:
                insights.append(("Peak usage month", str(m_u.idxmax()), f"{n(m_u.max())} interactions"))

        if insights:
            cols = st.columns(len(insights))
            for col, (lab, val, note) in zip(cols, insights):
                col.markdown(insight_card(lab, val, note), unsafe_allow_html=True)
            st.write("")

        with st.container(border=True):
            panel_header(
                "Monthly usage breakdown (Searches vs. Downloads_Investigations)",
                f"Stacked monthly usage against total usage trend — {cycle_name.lower()} order",
            )
            if u_df.empty or not u_df["MonthName"].ne("Not specified").any():
                st.info("Month data not present in database usage records.")
            else:
                u_valid = u_df[u_df["MonthName"] != "Not specified"].copy()
                m_srch = u_valid.groupby("MonthName")["Searches"].sum().reindex(months, fill_value=0)
                m_dl = u_valid.groupby("MonthName")["Downloads_Investigations"].sum().reindex(months, fill_value=0)
                m_tot = u_valid.groupby("MonthName")["Total_Usage"].sum().reindex(months, fill_value=0)

                fig = go.Figure()
                fig.add_bar(
                    x=months, y=m_srch.values, name="Searches", marker_color=STD_BLUE,
                    hovertemplate="<b>%{x}</b><br>Searches: %{y:,.0f}<extra></extra>",
                    **bar_labels(m_srch.values, position="inside"),
                )
                fig.add_bar(
                    x=months, y=m_dl.values, name="Downloads & Investigations", marker_color=STD_TEAL,
                    hovertemplate="<b>%{x}</b><br>Downloads/Investigations: %{y:,.0f}<extra></extra>",
                    **bar_labels(m_dl.values, position="inside"),
                )
                fig.add_trace(
                    go.Scatter(
                        x=months, y=m_tot.values, name="Total_Usage",
                        line=dict(color=STD_ORANGE, width=3), marker=dict(size=8),
                        hovertemplate="<b>%{x}</b><br>Total Usage: %{y:,.0f}<extra></extra>",
                        cliponaxis=False, **line_labels(m_tot.values),
                    )
                )
                style_fig(fig, 430)
                fig.update_layout(barmode="stack")
                fig.update_yaxes(title_text="Interactions", range=headroom(m_tot.values, 1.25))
                m_exp_df = pd.DataFrame({
                    "Month": months,
                    "Searches": m_srch.values,
                    "Downloads_Investigations": m_dl.values,
                    "Total_Usage": m_tot.values,
                })
                show_chart(fig, "er_monthly_overview", export_df=m_exp_df, export_name="eresources_monthly_usage")

    if view == views[1]:
        if u_df.empty:
            st.info("No database usage records available for the current filter selection.")
        else:
            col_l, col_r = st.columns([3, 2])
            with col_l:
                with st.container(border=True):
                    panel_header("Searches vs. Downloads_Investigations by Database", "Top 15 databases by Total_Usage")
                    db_agg = (
                        u_df.groupby("Database", as_index=False)[["Searches", "Downloads_Investigations", "Total_Usage"]]
                        .sum()
                        .sort_values("Total_Usage", ascending=False)
                    )
                    top_db = db_agg.head(15).iloc[::-1]
                    fig = go.Figure()
                    fig.add_bar(
                        y=top_db["Database"].astype(str), x=top_db["Searches"],
                        name="Searches", orientation="h", marker_color=STD_BLUE,
                        hovertemplate="<b>%{y}</b><br>Searches: %{x:,.0f}<extra></extra>",
                        **bar_labels(top_db["Searches"], position="inside"),
                    )
                    fig.add_bar(
                        y=top_db["Database"].astype(str), x=top_db["Downloads_Investigations"],
                        name="Downloads & Investigations", orientation="h", marker_color=STD_TEAL,
                        hovertemplate="<b>%{y}</b><br>Downloads/Investigations: %{x:,.0f}<extra></extra>",
                        **bar_labels(top_db["Downloads_Investigations"], position="inside"),
                    )
                    style_fig(fig, max(320, 42 * len(top_db) + 80))
                    fig.update_layout(barmode="stack")
                    fig.update_xaxes(range=[0, float(top_db["Total_Usage"].max()) * 1.15 if len(top_db) else 1], showgrid=True, gridcolor=GRID_RGBA)
                    fig.update_yaxes(type="category", showgrid=False)
                    show_chart(fig, "er_usage_by_database", export_df=db_agg, export_name="eresources_usage_by_database")

            with col_r:
                with st.container(border=True):
                    panel_header("Usage share by Metric_Basis", "COUNTER / platform reporting basis")
                    mb_u = u_df.groupby("Metric_Basis")["Total_Usage"].sum().sort_values(ascending=False)
                    mb_exp = u_df.groupby("Metric_Basis", as_index=False)[["Searches", "Downloads_Investigations", "Total_Usage"]].sum().sort_values("Total_Usage", ascending=False)
                    donut_chart(mb_u.index, mb_u.values, "er_basis_donut", center_text=n(mb_u.sum()),
                                export_df=mb_exp, export_name="eresources_usage_by_metric_basis")

            with st.container(border=True):
                panel_header("Total_Usage by Subject_Name", "Top 15 academic subjects / disciplines")
                subj_u = u_df.groupby("Subject_Name")["Total_Usage"].sum().sort_values(ascending=False)
                subj_exp = u_df.groupby("Subject_Name", as_index=False)[["Searches", "Downloads_Investigations", "Total_Usage"]].sum().sort_values("Total_Usage", ascending=False)
                hbar_chart(subj_u, "er_usage_by_subject", color=STD_GREEN, export_df=subj_exp, export_name="eresources_usage_by_subject")

    if view == views[2]:
        if e_df.empty:
            st.info("No e-resource expenditure records available for the current filter selection.")
        else:
            col_l, col_r = st.columns([3, 2])
            with col_l:
                with st.container(border=True):
                    panel_header("Expenditure (₹) by Resource_Name", "Top 15 subscribed e-resources by Amount (₹)")
                    res_e = e_df.groupby("Resource_Name")["Amount_INR"].sum().sort_values(ascending=False)
                    res_e_exp = e_df.groupby("Resource_Name", as_index=False)[["Amount_INR"]].sum().sort_values("Amount_INR", ascending=False)
                    hbar_chart(res_e, "er_spend_by_resource", color=AU_MAROON, prefix="₹", export_df=res_e_exp, export_name="eresources_spend_by_resource")
            with col_r:
                with st.container(border=True):
                    panel_header("Expenditure share by Category", "Spend distribution across resource categories")
                    cat_e = e_df.groupby("Category")["Amount_INR"].sum().sort_values(ascending=False)
                    cat_e_exp = e_df.groupby("Category", as_index=False)[["Amount_INR"]].sum().sort_values("Amount_INR", ascending=False)
                    donut_chart(cat_e.index, cat_e.values, "er_cat_spend_donut", center_text=fmt_inr(cat_e.sum()),
                                prefix="₹", export_df=cat_e_exp, export_name="eresources_spend_by_category")

            col_b1, col_b2 = st.columns(2)
            with col_b1:
                with st.container(border=True):
                    panel_header("Expenditure (₹) by School_Name", "Sorted by Amount (₹)")
                    sch_e = e_df.groupby("School_Name")["Amount_INR"].sum().sort_values(ascending=False)
                    sch_exp = e_df.groupby("School_Name", as_index=False)[["Amount_INR"]].sum().sort_values("Amount_INR", ascending=False)
                    hbar_chart(sch_e, "er_school_spend", color=STD_GREEN, prefix="₹", export_df=sch_exp, export_name="eresources_spend_by_school")
            with col_b2:
                with st.container(border=True):
                    panel_header("Expenditure (₹) by Payment Status", "Paid vs. pending / in-process subscriptions")
                    pay_e = e_df.groupby("Payment_Status")["Amount_INR"].sum().sort_values(ascending=False)
                    pay_exp = e_df.groupby("Payment_Status", as_index=False).agg(
                        Subscriptions=("Resource_Name", "count"),
                        Amount_INR=("Amount_INR", "sum"),
                    ).sort_values("Amount_INR", ascending=False)
                    donut_chart(pay_e.index, pay_e.values, "er_payment_status_donut", center_text=n(len(e_df)) + " items",
                                prefix="₹", export_df=pay_exp, export_name="eresources_by_payment_status")

    if view == views[3]:
        # 1. Cost-Per-Use ROI Table
        with st.container(border=True):
            panel_header("Cost-Per-Use (ROI) Analysis", "Cross-matched expenditure (Amount ₹) against Database Total_Usage")
            cpu_df = build_cost_per_use_df(u_df, e_df)
            if cpu_df.empty:
                st.info("No records available to compute Cost-Per-Use.")
            else:
                cpu_disp = cpu_df.copy()
                cpu_disp["Searches"] = cpu_disp["Searches"].astype(int)
                cpu_disp["Downloads_Investigations"] = cpu_disp["Downloads_Investigations"].astype(int)
                cpu_disp["Total_Usage"] = cpu_disp["Total_Usage"].astype(int)
                cpu_disp["Amount (₹)"] = cpu_disp["Amount_INR"].map(fmt_inr)
                cpu_disp["Cost / Use (₹)"] = cpu_disp["Cost_Per_Use_INR"].map(lambda x: fmt_inr(x, decimals=2) if x > 0 else "—")
                cpu_disp["Cost / Download (₹)"] = cpu_disp["Cost_Per_Download_INR"].map(lambda x: fmt_inr(x, decimals=2) if x > 0 else "—")
                cpu_disp = cpu_disp[[
                    "Resource", "Category", "School_Name", "Searches", "Downloads_Investigations",
                    "Total_Usage", "Amount (₹)", "Cost / Use (₹)", "Cost / Download (₹)"
                ]]
                show_df(cpu_disp, hide_index=True, height=320)
                chart_export_button(cpu_df, "eresources_cost_per_use_roi", key="er_cpu_tbl", sheet_name="Cost_Per_Use")

        # 2. Procurement & Payment Workflow Tracker
        with st.container(border=True):
            panel_header(
                "E-Resource Procurement & Payment Tracker",
                f"Indent → PO → Proforma/Tax Invoice → Payment Status → MOU/Agreement → Receipt ({n(len(e_df))} records)",
            )
            if e_df.empty:
                st.info("No expenditure & procurement records in active selection.")
            else:
                exp_disp = format_expenditure_display(e_df)
                exp_disp["Amount (₹)"] = exp_disp["Amount (₹)"].map(fmt_inr)
                show_df(exp_disp, hide_index=True, height=380)
                chart_export_button(format_expenditure_display(e_df), "eresources_procurement_tracker", key="er_proc_tbl", sheet_name="Procurement_Tracker")

        # 3. Database Usage Log Table
        with st.container(border=True):
            panel_header("Database Usage Log", f"Detailed monthly usage metrics ({n(len(u_df))} records)")
            if u_df.empty:
                st.info("No database usage records in active selection.")
            else:
                usg_disp = format_usage_display(u_df)
                show_df(usg_disp, hide_index=True, height=340)
                chart_export_button(usg_disp, "eresources_database_usage_log", key="er_usg_tbl", sheet_name="Usage_Log")


# =====================================================================
# 6. ADMIN CONSOLE
# =====================================================================
def admin_login_view():
    sidebar_title("Administration", admin=True)
    st.sidebar.page_link(DASH_PAGE, label="← Back to e-resources dashboard")
    _, mid, _ = st.columns([1, 1.3, 1])
    with mid:
        with st.container(border=True):
            panel_header("Administrator sign-in", "Enter the administrator password to continue.")
            with st.form("er_admin_login"):
                pwd = st.text_input("Admin password", type="password")
                ok = st.form_submit_button("Sign in", type="primary", **STRETCH)
            if ok:
                expected = get_admin_password()
                if pwd and expected and hmac.compare_digest(pwd.strip().encode(), expected.encode()):
                    st.session_state["er_is_admin"] = True
                    st.rerun()
                else:
                    time.sleep(1)
                    st.error("Incorrect password." if expected else "Sign-in is not set up yet. Configure `admin_password` in secrets.")


def admin_page():
    site_header("admin")
    if not st.session_state.get("er_is_admin"):
        admin_login_view()
        return

    sidebar_title("Administration", admin=True)
    st.sidebar.page_link(DASH_PAGE, label="View e-resources dashboard →")
    if st.sidebar.button("Log out", **STRETCH):
        st.session_state["er_is_admin"] = False
        st.rerun()

    payload = get_er_data()
    store = _er_store()
    files = store.get("files", [])
    u_df = payload["usage_df"] if payload else pd.DataFrame()
    e_df = payload["exp_df"] if payload else pd.DataFrame()

    kpi_row(
        [
            ("Files in shared store", n(len(files)), "Google Drive folder" if DATA_SOURCE == "gdrive" else "Local folder", STD_BLUE),
            ("Usage / Spend rows", f"{n(len(u_df))} / {n(len(e_df))}", "Database usage / expenditure rows", STD_GREEN),
            ("Total expenditure", fmt_inr(e_df["Amount_INR"].sum()) if not e_df.empty else "₹0", f"Total usage: {n(u_df['Total_Usage'].sum()) if not u_df.empty else 0}", STD_ORANGE),
            ("Last updated", last_updated_text().split(",")[0], last_updated_text().split(", ")[-1] if files else "", STD_PURPLE),
        ]
    )
    st.write("")

    t_src, t_health, t_exp = st.tabs(["Data source & sync", "Data health", "Export workbook"])

    with t_src:
        if st.session_state.get("er_flash"):
            st.success(st.session_state.pop("er_flash"))
        if st.session_state.get("er_drive_error"):
            st.error("Google Drive error — " + st.session_state["er_drive_error"])

        c1, c2 = st.columns([2, 3])
        with c1:
            with st.container(border=True):
                if DATA_SOURCE == "gdrive":
                    panel_header("Shared Google Drive sync", "Reads workbooks recursively from the shared folder")
                    st.markdown(
                        f"- **Status:** {'Connected' if not st.session_state.get('er_drive_error') else 'Check error above'}\n"
                        f"- **Service account:** `{drive_service_email()}`\n"
                        f"- **Auto-refresh:** every {DRIVE_TTL // 60} min"
                    )
                    if st.button("Refresh now", type="primary", **STRETCH):
                        with st.spinner("Refreshing from Google Drive…"):
                            refresh_er_store(store, force=True)
                        st.session_state["er_flash"] = "Refreshed from Google Drive." if not store.get("error") else "Refresh failed."
                        st.rerun()
                else:
                    panel_header("Upload e-resource workbooks", "Local storage fallback")
                    with st.form("er_upload_form", clear_on_submit=True):
                        ups = st.file_uploader("Excel files (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True)
                        submit = st.form_submit_button("Save files", type="primary", **STRETCH)
                    if submit and ups:
                        saved, rejected = save_uploads(ups)
                        refresh_er_store(store, force=True)
                        st.session_state["er_flash"] = f"Saved: {', '.join(saved)}" if saved else "Nothing saved."
                        st.rerun()
        with c2:
            with st.container(border=True):
                panel_header("Files detected in folder")
                if files:
                    rows = [{
                        "File": f["name"],
                        "Size (KB)": round(f["size"] / 1024, 1) if f.get("size") else None,
                        "Modified": fmt_ts(f["ts"]),
                    } for f in files]
                    show_df(pd.DataFrame(rows), hide_index=True)
                else:
                    st.info("No Excel files found yet.")

    with t_health:
        if payload and payload.get("skipped"):
            st.warning("Non-e-resource or skipped sheets/files in shared folder: " + ", ".join(payload["skipped"]))
        st.markdown("**Database Usage Sample (top 30 rows)**")
        if not u_df.empty:
            show_df(format_usage_display(u_df.head(30)), hide_index=True)
        else:
            st.info("No database usage rows parsed yet.")

        st.markdown("**E-Resource Expenditure & Procurement Sample (top 30 rows)**")
        if not e_df.empty:
            show_df(format_expenditure_display(e_df.head(30)), hide_index=True)
        else:
            st.info("No expenditure rows parsed yet.")

    with t_exp:
        st.download_button(
            "Download E-Resources Summary (.xlsx)",
            data=build_er_export_workbook(u_df, e_df),
            file_name="Alliance_Library_EResources_Summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )


# =====================================================================
# 7. NAVIGATION
# =====================================================================
DASH_PAGE = st.Page(dashboard_page, title="E-Resources Dashboard", default=True)
ADMIN_PAGE = st.Page(admin_page, title="Admin Console", url_path="admin")
try:
    pg = st.navigation([DASH_PAGE, ADMIN_PAGE], position="hidden")
except TypeError:
    pg = st.navigation([DASH_PAGE, ADMIN_PAGE])
pg.run()
site_footer()
