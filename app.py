"""
Alliance University Central Library — Usage Statistics Dashboard
Brand design aligned with alliance.edu.in, Google Jost font family,
transparent header logo, 3-zone sticky top navigation bar
(Logo + Central Library | Library Data Portal | Usage Dashboard & Admin),
flush left filter panel, sticky Applied filters bar, chart-only public dashboard,
native Light/Dark theme support, and recursive Google Drive sync.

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
    page_title="Central Library — Usage Statistics | Alliance University",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULT_LOGO_URL = "https://aulibrary.alliance.edu.in/web/sites/default/files/aulogonaac.png"

# Alliance University structural accent colors (alliance.edu.in)
AU_MAROON = "#8B1E24"
AU_NAVY = "#0F2744"
AU_GOLD = "#D49B27"

# Standard high-clarity chart palette
STD_BLUE = "#1F77B4"
STD_ORANGE = "#FF7F0E"
STD_GREEN = "#2CA02C"
STD_RED = "#D62728"
STD_PURPLE = "#9467BD"
STD_TEAL = "#17BECF"
STD_GOLD = "#EAB308"
STD_SLATE = "#64748B"

CAT_COLORS = [STD_BLUE, STD_ORANGE, STD_GREEN, STD_RED, STD_PURPLE, STD_TEAL, STD_GOLD, STD_SLATE]
ONLINE_PHYSICAL = {"Online Usage": STD_BLUE, "Physical Usage": STD_ORANGE}
CIRC_COLORS = {"Checkout": STD_BLUE, "Checkin": STD_GREEN, "Renewal": STD_ORANGE}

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

/* ---------- Hide Streamlit chrome ---------- */
#MainMenu, footer, header [data-testid="stToolbar"], [data-testid="stToolbar"],
[data-testid="stDecoration"], [data-testid="stStatusWidget"], [data-testid="stAppDeployButton"],
.stDeployButton, [data-testid="manage-app-button"], [class*="viewerBadge"], [class*="_profileContainer"],
[class*="StyledThemeBadge"], a[href*="streamlit.io/cloud"], iframe[title*="streamlit_badge"],
[data-testid="stHeader"] {{
    display: none !important; visibility: hidden !important; height: 0 !important;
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
    gap: 16px;
    padding: 0 24px;
    margin: 0 !important;
    background-color: var(--background-color);
    border-bottom: 3px solid {AU_GOLD};
    box-shadow: 0 2px 10px rgba(0, 0, 0, 0.12);
}}
.site-brand {{ display: flex; align-items: center; gap: 14px; min-width: 0; justify-self: start; }}
.site-logo {{ display: flex; align-items: center; }}
.site-logo img {{ max-height: 50px; max-width: 260px; width: auto; object-fit: contain; display: block; }}
.site-name {{ border-left: 1px solid rgba(128, 128, 128, 0.3); padding-left: 14px; min-width: 0; }}
.site-name b {{ display: block; font-size: 1.05rem; line-height: 1.25; }}
.site-name span {{ display: block; opacity: 0.72; font-size: .78rem; }}

.site-center {{
    justify-self: center;
    text-align: center;
    font-weight: 700;
    font-size: 1.15rem;
    letter-spacing: 0.01em;
    white-space: nowrap;
}}

.site-nav {{ display: flex; gap: 8px; flex: 0 0 auto; justify-self: end; }}
.site-nav a, .site-nav a:visited {{
    color: inherit !important; text-decoration: none !important; font-weight: 600;
    font-size: .88rem; padding: 8px 15px; border-radius: 8px;
    border: 1px solid transparent;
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

/* ---------- KPI & Insight cards (inherit native Light/Dark surface) ---------- */
.kpi {{
    background: rgba(128, 128, 128, 0.06);
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-left: 5px solid var(--accent);
    border-radius: 14px; padding: 15px 18px 13px; height: 100%;
}}
.kpi-label {{ opacity: 0.72; font-size: .73rem; font-weight: 600; letter-spacing: .06em; text-transform: uppercase; }}
.kpi-value {{ font-size: 1.8rem; font-weight: 700; line-height: 1.25; margin-top: 4px; }}
.kpi-note {{ opacity: 0.72; font-size: .79rem; margin-top: 2px; min-height: 1.1em; }}

.insight {{
    background: rgba(128, 128, 128, 0.06);
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-top: 3px solid {AU_GOLD};
    border-radius: 12px; padding: 13px 15px; height: 100%;
}}
.insight .i-label {{ color: {AU_GOLD}; font-size: .71rem; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; }}
.insight .i-value {{ font-size: 1.2rem; font-weight: 700; margin: 4px 0 2px; }}
.insight .i-note {{ opacity: 0.72; font-size: .8rem; }}

/* ---------- Panels, headings & tabs ---------- */
.panel-title {{ font-weight: 700; font-size: 1.02rem; margin: 0; }}
.panel-sub {{ opacity: 0.72; font-size: .81rem; margin: 0 0 6px; }}
.section-h {{ font-weight: 700; font-size: 1.12rem; margin: 18px 0 8px; }}
[data-testid="stVerticalBlockBorderWrapper"] {{ border-radius: 14px; }}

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

/* ---------- Membership register & pivot tables ---------- */
.m-wrap {{ overflow: auto; max-height: 620px; border: 1px solid rgba(128,128,128,.35); border-radius: 10px; margin-bottom: 10px; }}
table.m-table {{ border-collapse: separate; border-spacing: 0; width: 100%; font-size: .84rem; margin: 0; }}
.m-table th, .m-table td {{ border: 0; border-right: 1px solid rgba(128,128,128,.3); border-bottom: 1px solid rgba(128,128,128,.3); padding: 6px 10px; text-align: right; white-space: nowrap; }}
.m-table th {{ background: {AU_NAVY}; color: #fff; text-align: center; font-weight: 600; position: sticky; top: 0; z-index: 2; }}
.m-table thead tr:first-child th {{ height: 34px; box-sizing: border-box; }}
.m-table thead tr:nth-child(2) th {{ top: 34px; }}
.m-table th.alt {{ background: {AU_MAROON}; }}
.m-table td:first-child {{ text-align: left; white-space: normal; min-width: 230px; }}
.m-table tr.m-school td {{ text-align: center; font-weight: 700; color: #111; text-transform: uppercase; }}
.m-table th.teal {{ background: #0B7285; }}
.m-table.m-reg td:first-child {{ min-width: 0; }}
.m-table.m-reg td.m-prog {{ text-align: left; white-space: normal; min-width: 220px; }}
.m-table.m-reg td.m-sch {{ text-align: center; vertical-align: middle; white-space: normal; min-width: 130px; max-width: 160px; font-weight: 700; text-transform: uppercase; color: #111; }}
.m-table .m-pct {{ display: block; font-size: .72rem; opacity: .75; }}
.m-table td.m-tcol {{ border-right: 2px solid rgba(128,128,128,.6); }}
.m-table tr.m-phd td {{ background: rgba(255,192,0,.14); }}
.m-table tr.m-sub td {{ font-weight: 700; background: rgba(128,128,128,.16); }}
.m-table tr.m-total td {{ font-weight: 700; background: {AU_NAVY}; color: #fff; }}

/* ---------- View switcher & instant feel ---------- */
.stRadio [role="radiogroup"][aria-orientation="horizontal"], [data-testid="stMain"] .stRadio [role="radiogroup"] {{ gap: 8px; flex-wrap: wrap; }}
[data-testid="stMain"] .stRadio [role="radiogroup"] label {{
    border: 1px solid rgba(128, 128, 128, 0.3); border-radius: 999px; padding: 6px 14px; margin: 0; cursor: pointer;
}}
[data-testid="stMain"] .stRadio [role="radiogroup"] label:has(input:checked) {{ border-color: {AU_MAROON}; background: rgba(139, 30, 36, 0.14); font-weight: 600; }}
[data-stale="true"] {{ opacity: 1 !important; transition: none !important; }}

@media (max-width: 960px) {{
    .site-header {{ display: flex !important; justify-content: space-between; padding: 0 14px; gap: 8px; }}
    .site-center {{ font-size: .95rem; }}
}}

@media (max-width: 767px) {{
    .site-header {{ padding: 0 12px; gap: 8px; }}
    .site-name, .site-center {{ display: none; }}
    .site-logo img {{ max-width: 170px; max-height: 44px; }}
    .site-nav a {{ padding: 7px 9px; font-size: .78rem; }}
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
# 1. UI / CHART HELPERS & FULL DATA EXPORT BUTTONS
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


def dataframe_to_xlsx_bytes(df: pd.DataFrame, sheet_name: str = "Chart_Data") -> bytes:
    buf = BytesIO()
    safe_sheet = re.sub(r"[\\/*?:\[\]]", "_", sheet_name)[:31] or "Data"
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=isinstance(df.index, pd.MultiIndex) or df.index.name is not None, sheet_name=safe_sheet)
    return buf.getvalue()


def chart_export_button(data_df: pd.DataFrame, file_stem: str, key: str, sheet_name: str = "Chart_Data") -> None:
    """Renders compact Excel (.xlsx) and CSV (.csv) export buttons for the full chart dataset."""
    if data_df is None or data_df.empty:
        return
    clean_stem = re.sub(r"[^A-Za-z0-9_-]+", "_", file_stem).strip("_") or "chart_data"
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


def n(x) -> str:
    return f"{int(x):,}"


def empty_state(raw_df: pd.DataFrame, what: str) -> None:
    if raw_df.empty:
        st.info(f"{what.capitalize()} data is not available yet.")
    else:
        st.info(f"No {what} records match the current filter selection.")


# ---------- Data label helpers ----------
LABEL_SIZE = 12
MIN_LABEL_SIZE = 9


def labels_on() -> bool:
    return st.session_state.get("show_labels", True)


def fmt_labels(values, suffix: str = "", decimals: int = 0) -> list:
    return [f"{v:,.{decimals}f}{suffix}" if pd.notna(v) and v != 0 else "" for v in values]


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


def line_labels(values, position: str = "top center", every: int = 1, color=None) -> dict:
    if not labels_on():
      
