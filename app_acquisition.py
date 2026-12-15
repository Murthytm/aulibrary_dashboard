"""
Alliance University Central Library — Acquisition & Procurement Dashboard
Connected to the shared Google Drive folder (with local fallback), styled with
Google Jost, Alliance University brand accents, 3-zone sticky top navigation,
flush left filter panel, sticky Applied filters bar, Indian Rupee (₹) formatting,
native Light/Dark theme support, floating Page Up button, and full data exports.

Tailored for Central Library Accession Register schema:
Date, Accession No., School_Name, Item_Type, Author, Title, Edition,
Year of Publication, Pages, Name of Publisher / Distributor, etc.,
Place of Publication, Source, Invoice No., Invoice Date, Amount (Gross),
Discount, Amount (Net), ISBN, Full Call Number, Collection Code,
Withdrawal No. and Date, Remarks.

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
    page_title="Central Library — Acquisitions | Alliance University",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULT_LOGO_URL = "https://aulibrary.alliance.edu.in/web/sites/default/files/aulogonaac.png"
DEFAULT_USAGE_APP_URL = "https://aulibrary-dashboard-circulation.streamlit.app/"
DEFAULT_ACQUISITION_APP_URL = "./"
DEFAULT_ERESOURCES_APP_URL = "https://aulibrary-dashboard-eresources.streamlit.app/"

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


def dataframe_to_xlsx_bytes(df: pd.DataFrame, sheet_name: str = "Acquisition_Data") -> bytes:
    buf = BytesIO()
    safe_sheet = re.sub(r"[\\/*?:\[\]]", "_", sheet_name)[:31] or "Data"
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=safe_sheet)
    return buf.getvalue()


def chart_export_button(data_df: pd.DataFrame, file_stem: str, key: str, sheet_name: str = "Acquisition_Data") -> None:
    if data_df is None or data_df.empty:
        return
    clean_stem = re.sub(r"[^A-Za-z0-9_-]+", "_", file_stem).strip("_") or "acquisition_data"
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
    return st.session_state.get("acq_show_labels", True)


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
    hover_tpl = "<b>%{x}</b><br>₹%{y:,.0f}<extra></extra>" if prefix == "₹" else "<b>%{x}</b><br>%{y:,.0f}<extra></extra>"
    fig = go.Figure(
        go.Bar(
            x=lbls, y=vals, marker_color=colors,
            hovertemplate=hover_tpl,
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
    hover_tpl = "<b>%{y}</b><br>₹%{x:,.0f}<extra></extra>" if prefix == "₹" else "<b>%{y}</b><br>%{x:,.0f}<extra></extra>"
    fig = go.Figure(
        go.Bar(
            x=s.values, y=s.index.astype(str), orientation="h", marker_color=color,
            hovertemplate=hover_tpl,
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


def _link_target(url: str, is_self: bool) -> str:
    if is_self or url.startswith(("./", "/")):
        return 'target="_self"'
    return 'target="_blank" rel="noopener noreferrer"'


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
        f'<a href="{usage_url}" {_link_target(usage_url, False)}{on("usage")}>Circulation</a>'
        f'<a href="{acq_url}" {_link_target(acq_url, True)}{on("acquisition")}>Acquisitions</a>'
        f'<a href="{er_url}" {_link_target(er_url, False)}{on("eresources")}>E-Resources</a>'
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
# 2. ACCESSION REGISTER PARSING & PERIOD HELPERS
# =====================================================================
# Exact Excel schema:
# Date | Accession No. | School_Name | Item_Type | Author | Title | Edition |
# Year of Publication | Pages | Name of Publisher / Distributor, etc. |
# Place of Publication | Source | Invoice No. | Invoice Date | Amount |
# Discount | Amount | ISBN | Full Call Number | Collection Code |
# Withdrawal No. and Date | Remarks

ACQ_ALIASES = {
    "Accession_No": ("accessionno", "accessionnumber", "accno", "accession"),
    "School_Name": ("schoolname", "school", "schoolinstitute", "institute", "institutename", "department", "dept"),
    "Item_Type": ("itemtype", "casetype", "materialtype", "acquisitiontype", "resourceformat", "type", "category"),
    "Author": ("author", "authors", "editor", "creator"),
    "Title": ("title", "booktitle", "casename", "itemname", "publicationtitle", "name"),
    "Edition": ("edition", "ed"),
    "Year_of_Publication": ("yearofpublication", "pubyear", "publicationyear", "year"),
    "Pages": ("pages", "pagination", "noofpages"),
    "Publisher_Distributor": (
        "nameofpublisherdistributoretc",
        "nameofpublisherdistributor",
        "publisherdistributor",
        "publisher",
        "publishername",
        "distributor",
        "vendor",
        "vendorname",
        "supplier",
    ),
    "Place_of_Publication": ("placeofpublication", "publicationplace", "place", "city"),
    "Source": ("source", "acquisitionsource", "modeofacquisition", "procurementmode", "fundsource"),
    "Invoice_No": ("invoiceno", "invoicenumber", "billno", "billnumber", "voucher"),
    "ISBN": ("isbn", "isbn13", "isbn10", "issn"),
    "Full_Call_Number": ("fullcallnumber", "callnumber", "callno", "classno"),
    "Collection_Code": ("collectioncode", "collection", "ccode", "locationcode"),
    "Withdrawal_Info": ("withdrawalnoanddate", "withdrawalno", "withdrawal", "weededinfo"),
    "Remarks": ("remarks", "remark", "notes", "note"),
}

EXPENDITURE_KEYS = ("expenditure", "expenditureinr", "amount", "totalamount", "cost", "price", "inr", "totalcost", "value")
DISCOUNT_KEYS = ("discount", "discountamount", "disc")
QUANTITY_KEYS = ("quantity", "qty", "count", "copies", "noofcases", "cases", "items", "volume", "volumes")
DATE_KEYS = ("date", "acquisitiondate", "accessiondate", "podate", "orderdate", "purchasedate", "entrydate")
INVOICE_DATE_KEYS = ("invoicedate", "billdate")


def _clean_col(s: pd.Series) -> pd.Series:
    out = s.fillna("Not specified").astype(str).str.strip()
    return out.mask(out.str.lower().isin(["", "nan", "none", "nat", "-", "nil"]), "Not specified")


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


def _norm_key(col_name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(col_name).lower())


def _dedup_raw_columns(raw_cols) -> list[str]:
    """Handle duplicate 'Amount' headers (first = Gross Amount, second = Net Amount)."""
    seen: dict[str, int] = {}
    unique_cols: list[str] = []
    for c in raw_cols:
        base = str(c).strip()
        key = _norm_key(base)
        count = seen.get(key, 0) + 1
        seen[key] = count
        if count == 1:
            unique_cols.append(base)
        else:
            unique_cols.append(f"{base}__dup{count}")
    return unique_cols


def _ddc_broad_class(call_no: str) -> str:
    if not call_no or call_no == "Not specified":
        return "Unclassified"
    m = re.search(r"\b(\d{3})(?:\.\d+)?\b", str(call_no))
    if not m:
        return "Other / Non-DDC"
    hundreds = int(m.group(1)) // 100
    ddc_map = {
        0: "000 – Computer Science, Info & General",
        1: "100 – Philosophy & Psychology",
        2: "200 – Religion",
        3: "300 – Social Sciences, Law & Management",
        4: "400 – Language",
        5: "500 – Pure Sciences & Mathematics",
        6: "600 – Technology & Applied Sciences",
        7: "700 – Arts & Recreation",
        8: "800 – Literature",
        9: "900 – History & Geography",
    }
    return ddc_map.get(hundreds, "Other / Non-DDC")


def normalise_acquisition_df(df: pd.DataFrame) -> pd.DataFrame | None:
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")].copy()
    if df.empty:
        return None

    df.columns = _dedup_raw_columns(df.columns)

    # Map normalized header -> list of actual column names in appearance order
    col_groups: dict[str, list[str]] = {}
    for c in df.columns:
        base_norm = _norm_key(re.sub(r"__dup\d+$", "", c))
        col_groups.setdefault(base_norm, []).append(c)

    has_acq_signal = any(k in col_groups for k in (
        EXPENDITURE_KEYS + QUANTITY_KEYS + (
            "accessionno", "accessionnumber", "invoiceno", "invoicedate",
            "nameofpublisherdistributoretc", "publisher", "vendor",
            "casetype", "itemtype", "fullcallnumber", "collectioncode",
        )
    ))
    has_student_cols = {"membershipstatus", "faceregistrationstatus"}.issubset(col_groups.keys())
    has_footfall_cols = {"footfall", "date"}.issubset(col_groups.keys()) and "schoolname" in col_groups
    has_circ_cols = {"checkout", "checkin", "renewal"}.issubset(col_groups.keys())
    if has_student_cols or has_footfall_cols or has_circ_cols or not has_acq_signal:
        return None

    out = pd.DataFrame(index=df.index)

    # 1. Text / descriptive fields
    for target, aliases in ACQ_ALIASES.items():
        match = next((col_groups[a][0] for a in aliases if a in col_groups), None)
        out[target] = _clean_col(df[match]) if match else "Not specified"

    # Clean Year of Publication (e.g., 2024.0 -> 2024)
    out["Year_of_Publication"] = (
        out["Year_of_Publication"]
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )

    # 2. Financial columns: Gross Amount, Discount, Net Amount (Expenditure_INR)
    # In your register: [..., Invoice Date, Amount (Gross), Discount, Amount (Net), ...]
    amount_cols = col_groups.get("amount", [])
    disc_col = next((col_groups[k][0] for k in DISCOUNT_KEYS if k in col_groups), None)

    if len(amount_cols) >= 2:
        gross_series = _parse_numeric_series(df[amount_cols[0]])
        net_series = _parse_numeric_series(df[amount_cols[-1]])
        disc_series = _parse_numeric_series(df[disc_col]) if disc_col else (gross_series - net_series).clip(lower=0.0)
        # Fallback if net column is blank on rows where gross is populated
        net_series = net_series.where(net_series > 0, (gross_series - disc_series).clip(lower=0.0))
    else:
        exp_col = next((col_groups[k][0] for k in EXPENDITURE_KEYS if k in col_groups), None)
        raw_amt = _parse_numeric_series(df[exp_col]) if exp_col else pd.Series(0.0, index=df.index)
        disc_series = _parse_numeric_series(df[disc_col]) if disc_col else pd.Series(0.0, index=df.index)
        gross_series = raw_amt
        net_series = (raw_amt - disc_series).clip(lower=0.0) if disc_col else raw_amt

    out["Gross_Amount_INR"] = gross_series
    out["Discount_INR"] = disc_series
    out["Expenditure_INR"] = net_series

    # 3. Quantity (1 accession row = 1 volume/unit unless explicit Quantity column exists)
    qty_col = next((col_groups[k][0] for k in QUANTITY_KEYS if k in col_groups), None)
    if qty_col:
        qty_vals = _parse_numeric_series(df[qty_col])
        out["Items_Count"] = qty_vals.where(qty_vals > 0, 1.0)
    else:
        out["Items_Count"] = 1.0

    # 4. Accession Date & Invoice Date
    date_col = next((col_groups[k][0] for k in DATE_KEYS if k in col_groups), None)
    inv_date_col = next((col_groups[k][0] for k in INVOICE_DATE_KEYS if k in col_groups), None)

    out["Date"] = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True) if date_col else pd.NaT
    out["Invoice_Date"] = pd.to_datetime(df[inv_date_col], errors="coerce", dayfirst=True) if inv_date_col else pd.NaT
    # Fallback to Invoice_Date if Accession Date is missing on a row
    out["Date"] = out["Date"].fillna(out["Invoice_Date"])

    # 5. Derived library classifications
    out["DDC_Broad_Class"] = out["Full_Call_Number"].map(_ddc_broad_class)
    out["Stock_Status"] = out["Withdrawal_Info"].apply(
        lambda x: "Withdrawn" if x != "Not specified" else "Active Collection"
    )

    # Drop completely empty trailing rows (no accession no, no title, and zero amount)
    valid_mask = ~(
        (out["Accession_No"] == "Not specified")
        & (out["Title"] == "Not specified")
        & (out["Expenditure_INR"] == 0)
        & (out["Gross_Amount_INR"] == 0)
    )
    out = out.loc[valid_mask].reset_index(drop=True)
    return out


def classify_and_parse_acquisitions(files) -> dict:
    acq_frames, skipped = [], []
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
            parsed = normalise_acquisition_df(df_raw)
            if parsed is not None and not parsed.empty:
                parsed["_Source_File"] = fname
                parsed["_Source_Sheet"] = str(sheet)
                acq_frames.append(parsed)
                matched_any = True
        if not matched_any:
            skipped.append(f"{fname} (no acquisition columns detected)")

    combined = pd.concat(acq_frames, ignore_index=True) if acq_frames else pd.DataFrame()
    return {"acquisitions": combined, "skipped": skipped}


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


def enrich_acquisition_periods(df: pd.DataFrame) -> pd.DataFrame:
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

    for idx in out.index[~has_dates]:
        src_hint = f"{out.at[idx, '_Source_Sheet']} {out.at[idx, '_Source_File']}"
        m_ay = re.search(r"(20\d{2}\s*[-–]\s*\d{2,4})", src_hint)
        m_yr = re.search(r"\b(20\d{2})\b", src_hint)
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
        if str(k).startswith("acq_chk|"):
            st.session_state[k] = False
    if "acq_search_query" in st.session_state:
        st.session_state["acq_search_query"] = ""


def set_group(group: str, options: list, value: bool) -> None:
    for o in options:
        st.session_state[f"acq_chk|{group}|{o}"] = value


def check_filter(label: str, options: list, group: str, note: str = "") -> list:
    with st.sidebar.expander(label, expanded=False):
        if not options:
            st.caption("No options available.")
            return []
        left, right = st.columns(2)
        left.button("Select all", key=f"acq_all|{group}", on_click=set_group, args=(group, options, True), **STRETCH)
        right.button("Clear", key=f"acq_clear|{group}", on_click=set_group, args=(group, options, False), **STRETCH)
        box = st.container(height=260) if len(options) > 8 else st.container()
        with box:
            picked = [o for o in options if st.checkbox(str(o), key=f"acq_chk|{group}|{o}")]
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
    return classify_and_parse_acquisitions(files)


def stored_files() -> list:
    return sorted(p for p in DATA_DIR.iterdir() if p.is_file() and p.suffix.lower() in ALLOWED_EXT)


def data_signature() -> tuple:
    return tuple((p.name, p.stat().st_mtime_ns, p.stat().st_size) for p in stored_files())


def _load_local(signature: tuple) -> dict:
    return classify_and_parse_acquisitions([DiskFile(DATA_DIR / name) for name, _, _ in signature])


def _iso_ts(s: str) -> float:
    return datetime.fromisoformat(s.replace("Z", "+00:00")).timestamp()


FILTER_COLUMNS = (
    "School_Name",
    "Item_Type",
    "Publisher_Distributor",
    "Source",
    "Collection_Code",
    "DDC_Broad_Class",
    "Stock_Status",
)


def prepare_acq_data(parsed: dict) -> dict:
    df = enrich_acquisition_periods(parsed["acquisitions"])
    years_map = {}
    for col, _ in CYCLES.values():
        if not df.empty and col in df.columns:
            vals = sorted(v for v in df[col].dropna().astype(str).unique() if v != "Not specified")
        else:
            vals = []
        years_map[col] = vals
    options_map = {}
    for col in FILTER_COLUMNS:
        if not df.empty and col in df.columns:
            options_map[col] = sorted(df[col].dropna().astype(str).unique())
        else:
            options_map[col] = []
    return {"df": df, "years": years_map, "options": options_map, "skipped": parsed["skipped"]}


@st.cache_resource
def _acq_store(scope: str = "acquisition_shared_drive", version: int = 3) -> dict:
    return {"data": None, "signature": None, "files": [], "checked": 0.0, "error": None}


def refresh_acq_store(store: dict, force: bool = False) -> None:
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
            prepared = prepare_acq_data(loader(signature)) if signature else None
            store.update(data=prepared, signature=signature)
        store.update(files=files, error=None)
    except Exception as e:
        store["error"] = f"{type(e).__name__}: {e}"
    finally:
        store["checked"] = time.time()


def get_acq_data():
    store = _acq_store()
    age = time.time() - store["checked"]
    if DATA_SOURCE == "local":
        if data_signature() != store["signature"]:
            with st.spinner("Loading acquisition data…"):
                refresh_acq_store(store)
    elif store["signature"] is None:
        if not store["error"] or age > 30:
            with st.spinner("Loading acquisition data from Source…"):
                refresh_acq_store(store)
    elif age > DRIVE_TTL:
        refresh_acq_store(store)
    if store["error"]:
        st.session_state["acq_drive_error"] = store["error"]
    else:
        st.session_state.pop("acq_drive_error", None)
    return store["data"]


def fmt_ts(ts: float) -> str:
    return datetime.fromtimestamp(ts, IST).strftime("%d %b %Y, %H:%M") if IST else datetime.fromtimestamp(ts).strftime("%d %b %Y, %H:%M")


def last_updated_text() -> str:
    try:
        infos = _acq_store()["files"]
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


def format_register_display(df: pd.DataFrame) -> pd.DataFrame:
    """Format DataFrame back into clean accession register column names for UI & exports."""
    if df.empty:
        return pd.DataFrame()
    out = pd.DataFrame()
    out["Date"] = df["Date"].dt.strftime("%d-%b-%Y").fillna("—")
    out["Accession No."] = df["Accession_No"]
    out["School_Name"] = df["School_Name"]
    out["Item_Type"] = df["Item_Type"]
    out["Author"] = df["Author"]
    out["Title"] = df["Title"]
    out["Edition"] = df["Edition"]
    out["Year of Publication"] = df["Year_of_Publication"]
    out["Pages"] = df["Pages"]
    out["Publisher / Distributor"] = df["Publisher_Distributor"]
    out["Place of Publication"] = df["Place_of_Publication"]
    out["Source"] = df["Source"]
    out["Invoice No."] = df["Invoice_No"]
    out["Invoice Date"] = df["Invoice_Date"].dt.strftime("%d-%b-%Y").fillna("—")
    out["Gross Amount (₹)"] = df["Gross_Amount_INR"]
    out["Discount (₹)"] = df["Discount_INR"]
    out["Net Amount (₹)"] = df["Expenditure_INR"]
    out["ISBN"] = df["ISBN"]
    out["Full Call Number"] = df["Full_Call_Number"]
    out["Collection Code"] = df["Collection_Code"]
    out["Withdrawal No. and Date"] = df["Withdrawal_Info"]
    out["Remarks"] = df["Remarks"]
    return out


def build_acq_export_workbook(df: pd.DataFrame) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if df.empty:
            pd.DataFrame({"Note": ["No acquisition data available"]}).to_excel(writer, index=False, sheet_name="Empty")
            return buf.getvalue()

        df.groupby("School_Name", as_index=False)[["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]].sum().sort_values(
            "Expenditure_INR", ascending=False
        ).to_excel(writer, index=False, sheet_name="By_School")

        df.groupby("Publisher_Distributor", as_index=False)[["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]].sum().sort_values(
            "Expenditure_INR", ascending=False
        ).to_excel(writer, index=False, sheet_name="By_Publisher_Vendor")

        df.groupby("Item_Type", as_index=False)[["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]].sum().sort_values(
            "Expenditure_INR", ascending=False
        ).to_excel(writer, index=False, sheet_name="By_Item_Type")

        df.groupby("Source", as_index=False)[["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]].sum().sort_values(
            "Expenditure_INR", ascending=False
        ).to_excel(writer, index=False, sheet_name="By_Source")

        df.groupby("Collection_Code", as_index=False)[["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]].sum().sort_values(
            "Expenditure_INR", ascending=False
        ).to_excel(writer, index=False, sheet_name="By_Collection_Code")

        df.groupby(["Invoice_No", "Publisher_Distributor", "Source"], as_index=False).agg(
            Invoice_Date=("Invoice_Date", "first"),
            Items_Count=("Items_Count", "sum"),
            Gross_Amount_INR=("Gross_Amount_INR", "sum"),
            Discount_INR=("Discount_INR", "sum"),
            Net_Expenditure_INR=("Expenditure_INR", "sum"),
        ).sort_values("Net_Expenditure_INR", ascending=False).to_excel(writer, index=False, sheet_name="By_Invoice")

        format_register_display(df).to_excel(writer, index=False, sheet_name="Full_Accession_Register")
    return buf.getvalue()


# =====================================================================
# 4. ADMIN AUTH
# =====================================================================
if "acq_is_admin" not in st.session_state:
    st.session_state["acq_is_admin"] = False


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
# 5. ACQUISITIONS DASHBOARD
# =====================================================================
def dashboard_page():
    site_header("acquisition")
    payload = get_acq_data()
    if not payload or payload["df"].empty:
        st.info("No acquisition records found yet in the connected Source. Upload or refresh acquisition data in Admin.")
        st.sidebar.page_link(ADMIN_PAGE, label="Administrator login")
        return

    raw_df = payload["df"]
    sidebar_title("Filters")
    st.sidebar.caption("Nothing ticked means all.")
    st.sidebar.toggle("Show data labels", value=True, key="acq_show_labels")

    search_q = st.sidebar.text_input(
        "Quick search",
        placeholder="Accession No., Title, Author, ISBN, Invoice…",
        key="acq_search_query",
    ).strip()

    with st.sidebar.expander("Year type", expanded=False):
        cycle = st.radio("Year type", list(CYCLES), key="acq_year_type", label_visibility="collapsed")
    cycle_col = CYCLES[cycle][0]
    cycle_name = cycle.split(" (")[0]

    available_years = payload["years"].get(cycle_col, [])
    selected_years = check_filter("Year", available_years, f"year_{cycle_col}")

    quarters = quarter_map(cycle)
    selected_quarters = check_filter("Quarter", list(quarters), f"quarter_{cycle_col}")
    month_options = [m for q, ms in quarters.items() if not selected_quarters or q in selected_quarters for m in ms]
    selected_months = check_filter("Month", month_options, f"month_{cycle_col}")
    months = [m for m in month_options if not selected_months or m in selected_months]

    df = raw_df.copy()
    if selected_years and cycle_col in df.columns:
        df = df[df[cycle_col].isin(selected_years)]
    if selected_months and "MonthName" in df.columns:
        df = df[df["MonthName"].isin(months)]

    picks = {}
    for col, label, grp in [
        ("School_Name", "School / Institute", "school"),
        ("Item_Type", "Item Type", "item_type"),
        ("Publisher_Distributor", "Publisher / Distributor", "publisher"),
        ("Source", "Acquisition Source", "source"),
        ("Collection_Code", "Collection Code", "collection"),
        ("DDC_Broad_Class", "Subject Class (DDC)", "ddc"),
        ("Stock_Status", "Stock Status", "status"),
    ]:
        opts = payload["options"].get(col, [])
        if opts:
            picks[col] = check_filter(label, opts, grp)
            if picks[col]:
                df = df[df[col].isin(picks[col])]

    if search_q:
        q_low = search_q.lower()
        search_cols = ["Accession_No", "Title", "Author", "ISBN", "Invoice_No", "Full_Call_Number", "Publisher_Distributor"]
        mask = pd.Series(False, index=df.index)
        for sc in search_cols:
            if sc in df.columns:
                mask = mask | df[sc].astype(str).str.lower().str.contains(re.escape(q_low), na=False)
        df = df[mask]

    st.sidebar.button("Reset filters", on_click=reset_filters, **STRETCH)
    st.sidebar.divider()
    st.sidebar.caption(f"Last updated: {last_updated_text()}")
    st.sidebar.page_link(ADMIN_PAGE, label="Administrator login")

    active_filters = [
        ("Search", [search_q] if search_q else []),
        (cycle_name, selected_years),
        ("Quarter", selected_quarters),
        ("Month", selected_months),
        ("School", picks.get("School_Name", [])),
        ("Item Type", picks.get("Item_Type", [])),
        ("Publisher / Distributor", picks.get("Publisher_Distributor", [])),
        ("Source", picks.get("Source", [])),
        ("Collection Code", picks.get("Collection_Code", [])),
        ("DDC Class", picks.get("DDC_Broad_Class", [])),
        ("Status", picks.get("Stock_Status", [])),
    ]
    render_sticky_filter_bar(st.empty(), active_filters)

    if df.empty:
        st.info("No acquisition records match the active filter selection.")
        return

    total_net = float(df["Expenditure_INR"].sum())
    total_gross = float(df["Gross_Amount_INR"].sum())
    total_disc = float(df["Discount_INR"].sum())
    disc_pct = (total_disc / total_gross * 100) if total_gross > 0 else 0.0
    total_items = float(df["Items_Count"].sum())
    unique_titles = df.loc[df["Title"] != "Not specified", "Title"].nunique()
    avg_cost = (total_net / total_items) if total_items > 0 else 0.0
    pub_count = df.loc[df["Publisher_Distributor"] != "Not specified", "Publisher_Distributor"].nunique()
    inv_count = df.loc[df["Invoice_No"] != "Not specified", "Invoice_No"].nunique()

    kpi_row(
        [
            ("Net expenditure", fmt_inr(total_net), f"Gross {fmt_inr(total_gross)} · Avg {fmt_inr(avg_cost)}/vol", STD_BLUE),
            ("Total discount saved", fmt_inr(total_disc), f"{disc_pct:.1f}% effective discount on gross", STD_TEAL),
            ("Volumes acquired", n(total_items), f"{n(unique_titles)} unique titles accessioned", STD_GREEN),
            ("Publishers & invoices", f"{n(pub_count)} / {n(inv_count)}", "Distinct suppliers / billed invoices", STD_PURPLE),
        ]
    )
    st.write("")

    views = ["Overview", "By School & Subject (DDC)", "By Publisher, Source & Collection", "Accession Register & Invoices"]
    view = st.radio("View", views, horizontal=True, key="acq_view", label_visibility="collapsed")

    if view == views[0]:
        insights = []
        if total_net > 0 and "School_Name" in df.columns:
            s_top = df.groupby("School_Name")["Expenditure_INR"].sum().sort_values(ascending=False)
            if not s_top.empty and s_top.iloc[0] > 0:
                insights.append(("Top spending school", str(s_top.index[0]), f"{s_top.iloc[0] / total_net * 100:.1f}% · {fmt_inr(s_top.iloc[0])}"))
        if total_net > 0 and "Publisher_Distributor" in df.columns:
            v_top = df[df["Publisher_Distributor"] != "Not specified"].groupby("Publisher_Distributor")["Expenditure_INR"].sum().sort_values(ascending=False)
            if not v_top.empty and v_top.iloc[0] > 0:
                insights.append(("Leading publisher / vendor", str(v_top.index[0]), fmt_inr(v_top.iloc[0])))
        if total_net > 0 and "Item_Type" in df.columns:
            t_top = df.groupby("Item_Type")["Expenditure_INR"].sum().sort_values(ascending=False)
            if not t_top.empty and t_top.iloc[0] > 0:
                insights.append(("Primary item type", str(t_top.index[0]), f"{t_top.iloc[0] / total_net * 100:.1f}% of net spend"))
        if df["Date"].notna().any():
            m_exp = df.dropna(subset=["Date"]).groupby(df.loc[df["Date"].notna(), "Date"].dt.strftime("%b"))["Expenditure_INR"].sum()
            if not m_exp.empty and m_exp.max() > 0:
                insights.append(("Peak spend month", str(m_exp.idxmax()), fmt_inr(m_exp.max())))

        if insights:
            cols = st.columns(len(insights))
            for col, (lab, val, note) in zip(cols, insights):
                col.markdown(insight_card(lab, val, note), unsafe_allow_html=True)
            st.write("")

        with st.container(border=True):
            panel_header("Monthly net expenditure vs. volumes accessioned", f"Net spend in ₹ (bars) against volume count (line) — {cycle_name.lower()} order")
            if not df["Date"].notna().any():
                st.info("Date column not present in acquisition records; monthly trend requires dates.")
            else:
                d_valid = df.dropna(subset=["Date"]).copy()
                d_valid["_m"] = d_valid["Date"].dt.strftime("%b")
                m_spend = d_valid.groupby("_m")["Expenditure_INR"].sum().reindex(months, fill_value=0)
                m_gross = d_valid.groupby("_m")["Gross_Amount_INR"].sum().reindex(months, fill_value=0)
                m_disc = d_valid.groupby("_m")["Discount_INR"].sum().reindex(months, fill_value=0)
                m_cnt = d_valid.groupby("_m")["Items_Count"].sum().reindex(months, fill_value=0)

                fig = make_subplots(specs=[[{"secondary_y": True}]])
                fig.add_bar(
                    x=months, y=m_spend.values, name="Net Expenditure (₹)", marker_color=STD_BLUE, opacity=0.9,
                    hovertemplate="<b>%{x}</b><br>Net Expenditure: ₹%{y:,.0f}<extra></extra>",
                    **bar_labels(m_spend.values, position="inside", angle=-90, prefix="₹"),
                )
                fig.add_trace(
                    go.Scatter(
                        x=months, y=m_cnt.values, name="Volumes Accessioned",
                        line=dict(color=STD_ORANGE, width=3), marker=dict(size=8),
                        hovertemplate="<b>%{x}</b><br>Volumes: %{y:,.0f}<extra></extra>",
                        cliponaxis=False, **line_labels(m_cnt.values),
                    ),
                    secondary_y=True,
                )
                style_fig(fig, 430)
                fig.update_yaxes(title_text="Net Expenditure (₹)", secondary_y=False, rangemode="tozero")
                fig.update_yaxes(title_text="Volumes Accessioned", secondary_y=True, showgrid=False, rangemode="tozero")
                top_s = float(m_spend.max()) or 1.0
                top_c = float(m_cnt.max()) or 1.0
                fig.update_yaxes(secondary_y=False, range=[0, top_s * 1.9], tickvals=[top_s * i / 4 for i in range(5)], tickformat="~s")
                fig.update_yaxes(secondary_y=True, range=[-top_c * 1.1, top_c * 1.2], tickvals=[top_c * i / 4 for i in range(5)], tickformat="~s")
                m_exp_df = pd.DataFrame({
                    "Month": months,
                    "Gross_Amount_INR": m_gross.values,
                    "Discount_INR": m_disc.values,
                    "Net_Expenditure_INR": m_spend.values,
                    "Volumes_Accessioned": m_cnt.values,
                })
                show_chart(fig, "acq_monthly_trend", export_df=m_exp_df, export_name="acquisitions_monthly_trend")

    if view == views[1]:
        col_l, col_r = st.columns(2)
        with col_l:
            with st.container(border=True):
                panel_header("Net expenditure (₹) by School_Name", "Sorted by total net spend in ₹")
                s_spend = df.groupby("School_Name")["Expenditure_INR"].sum().sort_values(ascending=False)
                s_exp_df = df.groupby("School_Name", as_index=False)[
                    ["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]
                ].sum().sort_values("Expenditure_INR", ascending=False)
                hbar_chart(s_spend, "acq_school_spend", color=STD_BLUE, prefix="₹", export_df=s_exp_df, export_name="acquisitions_by_school")
        with col_r:
            with st.container(border=True):
                panel_header("Net expenditure (₹) by Subject Class (DDC)", "Derived from Full Call Number")
                ddc_spend = df.groupby("DDC_Broad_Class")["Expenditure_INR"].sum().sort_values(ascending=False)
                ddc_exp_df = df.groupby("DDC_Broad_Class", as_index=False)[
                    ["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]
                ].sum().sort_values("Expenditure_INR", ascending=False)
                hbar_chart(ddc_spend, "acq_ddc_spend", color=STD_GREEN, prefix="₹", export_df=ddc_exp_df, export_name="acquisitions_by_ddc_subject")

        with st.container(border=True):
            panel_header("Volumes acquired by Publication Year", "Distribution by Year of Publication (top 15 recent years)")
            pub_yr = (
                df[df["Year_of_Publication"] != "Not specified"]
                .groupby("Year_of_Publication")["Items_Count"]
                .sum()
                .sort_index(ascending=False)
                .head(15)
                .sort_index(ascending=True)
            )
            if not pub_yr.empty:
                pub_yr_df = (
                    df.groupby("Year_of_Publication", as_index=False)[["Items_Count", "Expenditure_INR"]]
                    .sum()
                    .sort_values("Year_of_Publication", ascending=False)
                )
                column_chart(pub_yr.index, pub_yr.values, "acq_pub_year_col", height=310, color=STD_TEAL,
                             y_title="Volumes", export_df=pub_yr_df, export_name="acquisitions_by_pub_year")
            else:
                st.info("Year of Publication values not available in active selection.")

    if view == views[2]:
        col_l, col_r = st.columns([3, 2])
        with col_l:
            with st.container(border=True):
                panel_header("Net expenditure (₹) by Publisher / Distributor", "Top 15 suppliers by net spend")
                v_spend = df.groupby("Publisher_Distributor")["Expenditure_INR"].sum().sort_values(ascending=False)
                v_exp_df = df.groupby("Publisher_Distributor", as_index=False)[
                    ["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]
                ].sum().sort_values("Expenditure_INR", ascending=False)
                hbar_chart(v_spend, "acq_vendor_spend", color=STD_PURPLE, prefix="₹", export_df=v_exp_df, export_name="acquisitions_by_publisher_distributor")
        with col_r:
            with st.container(border=True):
                panel_header("Share by Item_Type", "Net expenditure (₹) share across material types")
                t_spend = df.groupby("Item_Type")["Expenditure_INR"].sum().sort_values(ascending=False)
                t_exp_df = df.groupby("Item_Type", as_index=False)[
                    ["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]
                ].sum().sort_values("Expenditure_INR", ascending=False)
                donut_chart(t_spend.index, t_spend.values, "acq_type_donut", center_text=fmt_inr(t_spend.sum()),
                            prefix="₹", export_df=t_exp_df, export_name="acquisitions_by_item_type")

        col_b1, col_b2 = st.columns(2)
        with col_b1:
            with st.container(border=True):
                panel_header("Acquisition Source breakdown", "Purchase, Gift/Donation, Specimen, etc.")
                src_spend = df.groupby("Source")["Expenditure_INR"].sum().sort_values(ascending=False)
                src_exp_df = df.groupby("Source", as_index=False)[
                    ["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]
                ].sum().sort_values("Expenditure_INR", ascending=False)
                donut_chart(src_spend.index, src_spend.values, "acq_source_donut", center_text=n(df["Items_Count"].sum()) + " vols",
                            prefix="₹", export_df=src_exp_df, export_name="acquisitions_by_source")
        with col_b2:
            with st.container(border=True):
                panel_header("Volumes by Collection Code", "General, Reference, Textbook, Book Bank, etc.")
                cc_cnt = df.groupby("Collection_Code")["Items_Count"].sum().sort_values(ascending=False)
                cc_exp_df = df.groupby("Collection_Code", as_index=False)[
                    ["Items_Count", "Gross_Amount_INR", "Discount_INR", "Expenditure_INR"]
                ].sum().sort_values("Items_Count", ascending=False)
                hbar_chart(cc_cnt, "acq_collection_code", color=STD_ORANGE, export_df=cc_exp_df, export_name="acquisitions_by_collection_code")

    if view == views[3]:
        with st.container(border=True):
            panel_header("Invoice summary", "Consolidated billing by Invoice No., Publisher / Distributor, and Source")
            inv_df = (
                df[df["Invoice_No"] != "Not specified"]
                .groupby(["Invoice_No", "Publisher_Distributor", "Source"], as_index=False)
                .agg(
                    Invoice_Date=("Invoice_Date", "first"),
                    Volumes=("Items_Count", "sum"),
                    Gross_INR=("Gross_Amount_INR", "sum"),
                    Discount_INR=("Discount_INR", "sum"),
                    Net_INR=("Expenditure_INR", "sum"),
                )
                .sort_values("Net_INR", ascending=False)
            )
            if inv_df.empty:
                st.info("No Invoice No. entries found in the selected records.")
            else:
                inv_disp = inv_df.copy()
                inv_disp["Invoice Date"] = inv_disp["Invoice_Date"].dt.strftime("%d-%b-%Y").fillna("—")
                inv_disp["Volumes"] = inv_disp["Volumes"].astype(int)
                inv_disp["Gross Amount"] = inv_disp["Gross_INR"].map(fmt_inr)
                inv_disp["Discount"] = inv_disp["Discount_INR"].map(fmt_inr)
                inv_disp["Net Amount"] = inv_disp["Net_INR"].map(fmt_inr)
                inv_disp = inv_disp.rename(columns={
                    "Invoice_No": "Invoice No.",
                    "Publisher_Distributor": "Publisher / Distributor",
                })[["Invoice No.", "Invoice Date", "Publisher / Distributor", "Source", "Volumes", "Gross Amount", "Discount", "Net Amount"]]
                show_df(inv_disp, hide_index=True, height=300)
                chart_export_button(inv_df.drop(columns=["Invoice_Date"]).assign(Invoice_Date=inv_disp["Invoice Date"]),
                                    "acquisitions_invoice_summary", key="acq_inv_tbl", sheet_name="Invoices")

        with st.container(border=True):
            panel_header("Filtered Accession Register", f"Showing {n(len(df))} matching accession entries")
            reg_df = format_register_display(df)
            show_df(reg_df, hide_index=True, height=440)
            chart_export_button(reg_df, "filtered_accession_register", key="acq_reg_tbl", sheet_name="Accession_Register")


# =====================================================================
# 6. ADMIN CONSOLE
# =====================================================================
def admin_login_view():
    sidebar_title("Administration", admin=True)
    st.sidebar.page_link(DASH_PAGE, label="← Back to acquisitions dashboard")
    _, mid, _ = st.columns([1, 1.3, 1])
    with mid:
        with st.container(border=True):
            panel_header("Administrator sign-in", "Enter the administrator password to continue.")
            with st.form("acq_admin_login"):
                pwd = st.text_input("Admin password", type="password")
                ok = st.form_submit_button("Sign in", type="primary", **STRETCH)
            if ok:
                expected = get_admin_password()
                if pwd and expected and hmac.compare_digest(pwd.strip().encode(), expected.encode()):
                    st.session_state["acq_is_admin"] = True
                    st.rerun()
                else:
                    time.sleep(1)
                    st.error("Incorrect password." if expected else "Sign-in is not set up yet. Configure `admin_password` in secrets.")


def admin_page():
    site_header("admin")
    if not st.session_state.get("acq_is_admin"):
        admin_login_view()
        return

    sidebar_title("Administration", admin=True)
    st.sidebar.page_link(DASH_PAGE, label="View acquisitions dashboard →")
    if st.sidebar.button("Log out", **STRETCH):
        st.session_state["acq_is_admin"] = False
        st.rerun()

    payload = get_acq_data()
    store = _acq_store()
    files = store.get("files", [])
    df = payload["df"] if payload else pd.DataFrame()

    kpi_row(
        [
            ("Files in shared store", n(len(files)), "Google Drive folder" if DATA_SOURCE == "gdrive" else "Local folder", STD_BLUE),
            ("Accession records", n(len(df)), "Matched rows", STD_GREEN),
            ("Net expenditure", fmt_inr(df["Expenditure_INR"].sum()) if not df.empty else "₹0", f"Discount: {fmt_inr(df['Discount_INR'].sum())}" if not df.empty else "₹0", STD_ORANGE),
            ("Last updated", last_updated_text().split(",")[0], last_updated_text().split(", ")[-1] if files else "", STD_PURPLE),
        ]
    )
    st.write("")

    t_src, t_health, t_exp = st.tabs(["Data source & sync", "Data health", "Export workbook"])

    with t_src:
        if st.session_state.get("acq_flash"):
            st.success(st.session_state.pop("acq_flash"))
        if st.session_state.get("acq_drive_error"):
            st.error("Google Drive error — " + st.session_state["acq_drive_error"])

        c1, c2 = st.columns([2, 3])
        with c1:
            with st.container(border=True):
                if DATA_SOURCE == "gdrive":
                    panel_header("Shared Google Drive sync", "Reads workbooks recursively from the shared folder")
                    st.markdown(
                        f"- **Status:** {'Connected' if not st.session_state.get('acq_drive_error') else 'Check error above'}\n"
                        f"- **Service account:** `{drive_service_email()}`\n"
                        f"- **Auto-refresh:** every {DRIVE_TTL // 60} min"
                    )
                    if st.button("Refresh now", type="primary", **STRETCH):
                        with st.spinner("Refreshing from Google Drive…"):
                            refresh_acq_store(store, force=True)
                        st.session_state["acq_flash"] = "Refreshed from Google Drive." if not store.get("error") else "Refresh failed."
                        st.rerun()
                else:
                    panel_header("Upload acquisition workbooks", "Local storage fallback")
                    with st.form("acq_upload_form", clear_on_submit=True):
                        ups = st.file_uploader("Excel files (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True)
                        submit = st.form_submit_button("Save files", type="primary", **STRETCH)
                    if submit and ups:
                        saved, rejected = save_uploads(ups)
                        refresh_acq_store(store, force=True)
                        st.session_state["acq_flash"] = f"Saved: {', '.join(saved)}" if saved else "Nothing saved."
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
            st.warning("Non-acquisition or skipped sheets/files in shared folder: " + ", ".join(payload["skipped"]))
        if not df.empty:
            show_df(format_register_display(df.head(50)), hide_index=True)
        else:
            st.info("No acquisition rows parsed yet.")

    with t_exp:
        st.download_button(
            "Download Acquisitions Summary (.xlsx)",
            data=build_acq_export_workbook(df),
            file_name="Alliance_Library_Acquisitions_Summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )


# =====================================================================
# 7. NAVIGATION
# =====================================================================
DASH_PAGE = st.Page(dashboard_page, title="Acquisitions Dashboard", default=True)
ADMIN_PAGE = st.Page(admin_page, title="Admin Console", url_path="admin")
try:
    pg = st.navigation([DASH_PAGE, ADMIN_PAGE], position="hidden")
except TypeError:
    pg = st.navigation([DASH_PAGE, ADMIN_PAGE])
pg.run()
site_footer()
