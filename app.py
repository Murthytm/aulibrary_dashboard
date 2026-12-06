"""
Alliance University Central Library — Usage Statistics Dashboard
Brand design aligned with alliance.edu.in, Google Jost font family,
transparent header logo, 3-zone sticky top navigation bar
(Logo + Central Library | Library Data Portal | Usage Dashboard, Acquisitions Das, E-Resources & Admin),
flush left filter panel, sticky Applied filters bar, chart-only public dashboard,
native Light/Dark theme support, recursive Google Drive sync,
hidden Streamlit account/hosted-with chrome, and floating Page Up button.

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
DEFAULT_USAGE_APP_URL = "https://aulibrary-dashboard-circulation.streamlit.app/"
DEFAULT_ACQUISITION_APP_URL = "https://aulibrary-dashboard-acquisition.streamlit.app/"
DEFAULT_ERESOURCES_APP_URL = "https://aulibrary-dashboard-eresources.streamlit.app/"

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

/* ---------- Membership register & full-view tables (no scrollbars) ---------- */
.m-wrap {{ overflow: auto; max-height: 620px; border: 1px solid rgba(128,128,128,.35); border-radius: 10px; margin-bottom: 10px; }}
.m-wrap-full {{ overflow: visible !important; max-height: none !important; width: 100% !important; border: 1px solid rgba(128,128,128,.35); border-radius: 10px; margin-bottom: 12px; }}
table.m-table {{ border-collapse: separate; border-spacing: 0; width: 100%; font-size: .84rem; margin: 0; }}
table.m-table-full {{ border-collapse: collapse; width: 100%; table-layout: fixed; font-size: .71rem; margin: 0; }}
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
.m-table-full th, .m-table-full td {{ border: 1px solid rgba(128,128,128,.3); padding: 4px 3px; text-align: right; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
.m-table-full th {{ background: {AU_NAVY}; color: #fff; text-align: center; font-weight: 600; white-space: normal; }}
.m-table-full th.alt {{ background: {AU_MAROON}; }}
.m-table-full th.teal {{ background: #0B7285; }}
.m-table-full th.m-col-school, .m-table-full td.m-col-school {{ width: 13%; text-align: left; white-space: normal; overflow-wrap: anywhere; text-overflow: clip; }}
.m-table-full th.m-col-prog, .m-table-full td.m-col-prog {{ width: 14%; text-align: left; white-space: normal; overflow-wrap: anywhere; text-overflow: clip; }}
.m-table-full th.m-col-course, .m-table-full td.m-col-course {{ width: 17%; max-width: 190px; text-align: left; white-space: normal; overflow-wrap: anywhere; text-overflow: clip; }}
.m-table-full td.m-tcol {{ border-right: 2px solid rgba(128,128,128,.65); font-weight: 700; }}
.m-table-full tr.m-total td {{ font-weight: 700; background: {AU_NAVY}; color: #fff; white-space: normal; overflow: visible; text-overflow: clip; }}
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
        return {"mode": "lines+markers"}
    text = fmt_labels(values)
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


def hide_crowded_labels(fig: go.Figure) -> None:
    fig.update_layout(uniformtext=dict(minsize=MIN_LABEL_SIZE, mode="hide"))


# ---------- Chart builders ----------
def column_chart(labels, values, key, height=340, highlight_peak=True, color=STD_BLUE, y_title=None,
                 export_df: pd.DataFrame | None = None, export_name: str | None = None):
    lbls = list(labels)
    vals = list(values)
    peak = max(range(len(vals)), key=lambda i: vals[i]) if vals and max(vals) > 0 else -1
    colors = [STD_ORANGE if (highlight_peak and i == peak) else color for i in range(len(vals))]
    fig = go.Figure(
        go.Bar(
            x=lbls, y=vals, marker_color=colors,
            hovertemplate="<b>%{x}</b><br>%{y:,.0f}<extra></extra>",
            **bar_labels(vals, angle=-90 if len(vals) > 8 else 0),
        )
    )
    style_fig(fig, height, legend=False)
    fig.update_yaxes(title=y_title, range=headroom(vals, 1.28))
    df_out = export_df if export_df is not None else pd.DataFrame({"Category": lbls, "Value": vals})
    show_chart(fig, key, export_df=df_out, export_name=export_name or key)


def hbar_chart(series: pd.Series, key, color=STD_BLUE, top_n=15,
               export_df: pd.DataFrame | None = None, export_name: str | None = None):
    s_all = series.sort_values(ascending=False)
    s = s_all.head(top_n).sort_values(ascending=True)
    fig = go.Figure(
        go.Bar(
            x=s.values, y=s.index.astype(str), orientation="h", marker_color=color,
            hovertemplate="<b>%{y}</b><br>%{x:,.0f}<extra></extra>",
            **bar_labels(s.values),
        )
    )
    style_fig(fig, max(260, 36 * len(s) + 60), legend=False)
    fig.update_xaxes(range=[0, float(s.max()) * 1.18 if len(s) and s.max() > 0 else 1], showgrid=True, gridcolor=GRID_RGBA)
    fig.update_yaxes(showgrid=False)
    df_out = export_df if export_df is not None else s_all.reset_index().rename(columns={
        "index": series.index.name or "Category", 0: "Value"
    })
    show_chart(fig, key, export_df=df_out, export_name=export_name or key)


def donut_chart(labels, values, key, center_text="", colors=None, height=340,
                export_df: pd.DataFrame | None = None, export_name: str | None = None):
    names = [str(x) for x in labels]
    vals = list(values)
    total = sum(vals) or 1
    shares = [v / total * 100 for v in vals]
    if labels_on():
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
        annotations=[dict(text=center_text, x=0.5, y=0.5, showarrow=False, font=dict(size=16))],
    )
    df_out = export_df if export_df is not None else pd.DataFrame({
        "Category": names, "Value": vals, "Share (%)": [round(p, 2) for p in shares]
    })
    show_chart(fig, key, export_df=df_out, export_name=export_name or key)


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
        f'<div class="site-brand">{logo_html()}<div class="site-name"><b>Central Library</b><span>Usage Statistics Portal</span></div></div>'
        f'<div class="site-center">Library Data Portal</div>'
        f'<div class="site-nav">'
        f'<a href="{usage_url}" target="_self"{on("dashboard")}>Circulation</a>'
        f'<a href="{acq_url}" target="_blank" rel="noopener noreferrer"{on("acquisition")}>Acquisition</a>'
        f'<a href="{er_url}" target="_blank" rel="noopener noreferrer"{on("eresources")}>E-Resources</a>'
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


def site_footer() -> None:
    st.markdown(
        f'<div class="site-footer">© {datetime.now(IST).year} {html.escape(FOOTER_COPYRIGHT)}</div>',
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
# 3. FILE CLASSIFICATION, PARSING & PERIOD HELPERS
# =====================================================================
COLUMN_ALIASES = {
    "School_Name": ("schoolname", "school", "schoolinstitute", "institute", "institutename"),
    "Patron_Category": ("patroncategory", "patrontype", "patroncategorytype"),
    "Gender": ("gender", "sex"),
    "program name": ("programname", "programmename", "programgroup", "programmegroup", "progamgroup"),
    "course name": ("coursename", "program", "programme", "course"),
}


def normalise_columns(df: pd.DataFrame) -> pd.DataFrame:
    for target, aliases in COLUMN_ALIASES.items():
        if target not in df.columns:
            for c in df.columns:
                if re.sub(r"[^a-z]", "", c.lower()) in aliases:
                    df = df.rename(columns={c: target})
                    break
    for col in COLUMN_ALIASES:
        if col in df.columns:
            v = df[col].fillna("").astype(str).str.strip()
            v = v.mask(v.str.lower().isin(["", "nan", "none", "-"]), "Not specified")
            if col == "Gender":
                v = v.str.title().replace({"M": "Male", "F": "Female", "O": "Other", "Not Specified": "Not specified"})
            df[col] = v
    return df


def open_excel(raw: bytes) -> pd.ExcelFile:
    try:
        return pd.ExcelFile(BytesIO(raw), engine="calamine")
    except Exception:
        return pd.ExcelFile(BytesIO(raw))


MEMBERSHIP_MEASURES = {"student": "Total_Students", "member": "Members", "face": "Face_Registered"}


def _is_program_name_header(label: str) -> bool:
    key = re.sub(r"[^a-z]", "", label.lower())
    return key in COLUMN_ALIASES["program name"]


def parse_membership_sheet(raw: pd.DataFrame):
    if raw.shape[1] < 4:
        return None
    text = lambda v: "" if pd.isna(v) else str(v).strip()
    head = next((i for i in range(min(10, len(raw) - 1))
                 if re.sub(r"[^a-z]", "", text(raw.iat[i, 0]).lower()) in ("school", "schoolname")
                 and _is_program_name_header(text(raw.iat[i, 1]))), None)
    if head is None:
        return None
    columns, group, level_col = [], "", None
    for j in range(2, raw.shape[1]):
        title = text(raw.iat[head, j]).lower()
        if title == "level":
            level_col, group = j, ""
            continue
        if title:
            group = next((m for word, m in [("face", "Face_Registered"), ("member", "Members"),
                                            ("student", "Total_Students")] if word in title), "")
        year = parse_batch_year(raw.iat[head + 1, j])
        if group and year != "Not specified":
            columns.append((j, group, year))
    if {c[1] for c in columns} != set(MEMBERSHIP_MEASURES.values()):
        return None
    records = []
    for order, i in enumerate(range(head + 2, len(raw))):
        school, prog_name = text(raw.iat[i, 0]), text(raw.iat[i, 1])
        if not school or not prog_name:
            continue
        level = text(raw.iat[i, level_col]) if level_col is not None else ""
        years = {}
        for j, measure, year in columns:
            value = pd.to_numeric(raw.iat[i, j], errors="coerce")
            years.setdefault(year, {m: 0 for m in MEMBERSHIP_MEASURES.values()})[measure] += 0 if pd.isna(value) else value
        for year, values in years.items():
            records.append({"School_Name": school, "program name": prog_name, "Level": level or "Not specified",
                            "Batch_Year": year, "_Order": order, "_Has_Face": True, **values})
    return pd.DataFrame(records) if records else None


def program_level(prog_name: str) -> str:
    p = re.sub(r"[^a-z]", "", prog_name.lower())
    if p.startswith("phd"):
        return "Ph.D."
    if p.startswith("m"):
        return "PG"
    if p.startswith("b"):
        return "UG"
    return "Other"


def tidy_school(name: str) -> str:
    words = re.sub(r"\s+", " ", name.strip()).title().split(" ")
    text = " ".join(w.lower() if w.lower() in ("of", "and") else w for w in words)
    return re.sub(r"^Allianc\b", "Alliance", text)


def parse_register_sheet(raw: pd.DataFrame):
    if raw.shape[1] < 3:
        return None
    text = lambda v: "" if pd.isna(v) else str(v).strip()
    head = None
    for i in range(min(8, len(raw) - 1)):
        titles = " | ".join(text(v).lower() for v in raw.iloc[i, 1:])
        if "membership" in titles and "students per" in titles:
            head = i
            break
    if head is None:
        return None

    col_headers = [re.sub(r"[^a-z]", "", text(raw.iat[head, j]).lower()) for j in range(min(4, raw.shape[1]))]
    pg_col = next((j for j, h in enumerate(col_headers) if h in COLUMN_ALIASES["program name"]), 0)
    data_start_col = max(1, pg_col + 1)

    columns, group = [], ""
    for j in range(data_start_col, raw.shape[1]):
        title = text(raw.iat[head, j]).lower()
        if "face" in title:
            group = "Face_Registered"
        elif "membership" in title:
            group = "Members"
        elif "student" in title:
            group = "Total_Students"
        year = parse_batch_year(raw.iat[head + 1, j])
        if group and year != "Not specified":
            columns.append((j, group, year))
    if not {"Members", "Total_Students"}.issubset(c[1] for c in columns):
        return None
    has_face = any(c[1] == "Face_Registered" for c in columns)
    years_all = list(dict.fromkeys(c[2] for c in columns))

    def is_heading(value: str) -> bool:
        return value.isupper() and ("SCHOOL" in value or "COLLEGE" in value)

    first = text(raw.iat[head, 0])
    school = tidy_school(first) if is_heading(first) else None
    records = []
    for order, i in enumerate(range(head + 2, len(raw))):
        col0 = re.sub(r"\s+", " ", text(raw.iat[i, 0]))
        prog_name = re.sub(r"\s+", " ", text(raw.iat[i, pg_col]))
        if not col0 and not prog_name:
            school = None
            continue
        if is_heading(col0):
            school = tidy_school(col0)
            continue
        if re.fullmatch(r"(grand |sub )?total", (prog_name or col0).lower()):
            continue
        label_val = prog_name or col0
        years = {y: {m: 0 for m in MEMBERSHIP_MEASURES.values()} for y in years_all}
        for j, measure, year in columns:
            value = pd.to_numeric(raw.iat[i, j], errors="coerce")
            years[year][measure] += 0 if pd.isna(value) else value
        for year, values in years.items():
            records.append({"School_Name": school or "Other Programmes", "program name": label_val,
                            "Level": program_level(label_val), "Batch_Year": year,
                            "_Order": order, "_Has_Face": has_face, **values})
    return pd.DataFrame(records) if records else None


def classify_and_parse(uploaded_files) -> dict:
    footfall_list, trans_list, usage_list, student_list, unrecognized = [], [], [], [], []
    membership_list = []

    for f in uploaded_files:
        raw = f.getvalue()
        fname = f.name
        try:
            xl = open_excel(raw)
        except Exception:
            unrecognized.append(f"{fname} -> (unreadable file)")
            continue

        found = False
        for sheet in xl.sheet_names:
            raw_sheet = xl.parse(sheet, header=None)
            parsed = parse_register_sheet(raw_sheet)
            if parsed is None:
                parsed = parse_membership_sheet(raw_sheet)
            if parsed is not None:
                parsed["_Source_File"], parsed["_Source_Sheet"] = fname, str(sheet)
                membership_list.append(parsed)
                found = True
        if found:
            continue

        for sheet in xl.sheet_names:
            df = xl.parse(sheet)
            df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")]
            df.columns = [c.strip() for c in df.columns.astype(str)]
            df = normalise_columns(df)
            df = normalise_student_columns(df)
            cols = set(df.columns)
            df["_Source_File"] = fname
            df["_Source_Sheet"] = str(sheet)

            if {"Date", "Footfall", "School_Name"}.issubset(cols):
                df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
                df["Footfall"] = pd.to_numeric(df["Footfall"], errors="coerce").fillna(0)
                if "Library_Location" in df.columns:
                    df["Library_Location"] = (
                        df["Library_Location"].astype(str).str.replace(r"^CL-", "", regex=True).str.strip()
                    )
                footfall_list.append(df)

            elif {"Date", "Checkout", "Checkin", "Renewal"}.issubset(cols):
                df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
                for c in ["Checkout", "Checkin", "Renewal", "TOTAL"]:
                    if c in df.columns:
                        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
                if "TOTAL" not in df.columns:
                    df["TOTAL"] = df["Checkout"] + df["Checkin"] + df["Renewal"]
                trans_list.append(df)

            elif {"Date", "Usage_Type", "Total_Usage", "Usage Category"}.issubset(cols):
                df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
                df["Total_Usage"] = pd.to_numeric(df["Total_Usage"], errors="coerce").fillna(0)
                usage_list.append(df)

            elif {"Membership Status", "Face Registration Status"}.issubset(cols) and cols & {"School_Name", "program name"}:
                if "School_Name" not in df.columns:
                    df["School_Name"] = "Not specified"
                student_list.append(add_batch_year(df))

            elif cols in ({"Library_no"}, {"Face Registration"}):
                continue
            else:
                unrecognized.append(f"{fname} -> {sheet}")

    def cat(lst):
        if not lst:
            return pd.DataFrame()
        out = pd.concat(lst, ignore_index=True)
        for col in COLUMN_ALIASES:
            if col in out.columns:
                out[col] = out[col].fillna("Not specified")
        return out

    return {
        "footfall": cat(footfall_list),
        "transactions": cat(trans_list),
        "total_usage": cat(usage_list),
        "students": cat(student_list),
        "membership": cat(membership_list),
        "unrecognized": unrecognized,
    }


def add_cycle_columns(df: pd.DataFrame, date_col: str = "Date") -> pd.DataFrame:
    out = df.dropna(subset=[date_col]).copy()
    out["Calendar_Year"] = out[date_col].dt.year.astype(str)
    fy_start = out[date_col].dt.year.where(out[date_col].dt.month >= 4, out[date_col].dt.year - 1)
    out["Financial_Year"] = fy_start.astype(str) + "-" + ((fy_start + 1) % 100).astype(str).str.zfill(2)
    ay_start = out[date_col].dt.year.where(out[date_col].dt.month >= 7, out[date_col].dt.year - 1)
    out["Academic_Year"] = ay_start.astype(str) + "-" + ((ay_start + 1) % 100).astype(str).str.zfill(2)
    out["MonthNum"] = out[date_col].dt.month
    out["MonthName"] = out[date_col].dt.strftime("%b")
    out["Weekday"] = out[date_col].dt.strftime("%a")
    return out


def month_order_labels(cycle: str) -> list:
    if cycle.startswith("Academic"):
        order = [7, 8, 9, 10, 11, 12, 1, 2, 3, 4, 5, 6]
    elif cycle.startswith("Financial"):
        order = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]
    else:
        order = list(range(1, 13))
    return [pd.Timestamp(2026, m, 1).strftime("%b") for m in order]


CYCLES = {
    "Academic Year (Jul–Jun)": ("Academic_Year", 7),
    "Financial Year (Apr–Mar)": ("Financial_Year", 4),
    "Calendar Year (Jan–Dec)": ("Calendar_Year", 1),
}


def quarter_map(cycle: str) -> dict:
    months = month_order_labels(cycle)
    return {f"Q{i + 1} ({months[i * 3]}–{months[i * 3 + 2]})": months[i * 3:i * 3 + 3] for i in range(4)}


def filter_time(df: pd.DataFrame, cycle_col: str, years: list, months: list) -> pd.DataFrame:
    if df.empty:
        return df
    if years:
        df = df[df[cycle_col].isin(years)]
    if len(months) < 12:
        df = df[df["MonthName"].isin(months)]
    return df


def filter_values(df: pd.DataFrame, column: str, selected: list) -> pd.DataFrame:
    if selected and column in df.columns:
        return df[df[column].isin(selected)]
    return df


def reset_filters() -> None:
    for k in list(st.session_state.keys()):
        if str(k).startswith("f_chk|"):
            st.session_state[k] = False


def set_group(group: str, options: list, value: bool) -> None:
    for o in options:
        st.session_state[f"f_chk|{group}|{o}"] = value


def check_filter(label: str, options: list, group: str, note: str = "") -> list:
    with st.sidebar.expander(label, expanded=False):
        if not options:
            st.caption("No options available.")
            return []
        left, right = st.columns(2)
        left.button("Select all", key=f"all|{group}", on_click=set_group, args=(group, options, True), **STRETCH)
        right.button("Clear", key=f"clear|{group}", on_click=set_group, args=(group, options, False), **STRETCH)
        box = st.container(height=260) if len(options) > 8 else st.container()
        with box:
            picked = [o for o in options if st.checkbox(str(o), key=f"f_chk|{group}|{o}")]
        if note:
            st.caption(note)
    return picked


def summarise_students(df: pd.DataFrame, by) -> pd.DataFrame:
    g = (
        df.groupby(by, dropna=False)
        .agg(
            Total_Students=("Membership Status", "size"),
            Members=("Membership Status", lambda x: (x == "Member").sum()),
            Face_Registered=("Face Registration Status", lambda x: (x == "Registered").sum()),
        )
        .reset_index()
    )
    g["Membership %"] = (g["Members"] / g["Total_Students"] * 100).round(1)
    g["Face Reg %"] = (g["Face_Registered"] / g["Total_Students"] * 100).round(1)
    return g.sort_values("Total_Students", ascending=False)


BATCH_ALIASES = ("batchyear", "batch", "yearofbatch", "batchname", "admissionyear",
                 "yearofadmission", "joiningyear", "yearofjoining", "membershipyear",
                 "academicyear", "year", "years")


def parse_batch_year(value) -> str:
    if pd.isna(value):
        return "Not specified"
    if hasattr(value, "year"):
        return str(value.year)
    text = str(value).strip()
    m = re.search(r"(?<!\d)((?:19|20)\d{2})(?!\d)", text)
    if m:
        return m.group(1)
    m = re.search(r"(?<!\d)(\d{2})\s*[-–/]\s*\d{2}(?!\d)", text)
    return f"20{m.group(1)}" if m else "Not specified"


def add_batch_year(df: pd.DataFrame) -> pd.DataFrame:
    names = {c: re.sub(r"[^a-z]", "", str(c).lower()) for c in df.columns}
    column = next((c for alias in BATCH_ALIASES for c, v in names.items() if v == alias), None)
    if column is None:
        column = next((c for c, v in names.items() if "batch" in v), None)
    if column is not None:
        df["Batch_Year"] = df[column].map(parse_batch_year)
    else:
        sheet = df["_Source_Sheet"].iloc[0] if "_Source_Sheet" in df.columns and len(df) else ""
        df["Batch_Year"] = parse_batch_year(sheet)
    return df


STUDENT_ALIASES = {
    "Membership Status": ("membershipstatus", "membership", "memberstatus", "librarymembership",
                          "librarymembershipstatus"),
    "Face Registration Status": ("faceregistrationstatus", "faceregistration", "faceregstatus", "facereg",
                                 "faceregistered"),
    "Degree": ("degree", "degreelevel", "level"),
}


def normalise_student_columns(df: pd.DataFrame) -> pd.DataFrame:
    keys = {c: re.sub(r"[^a-z]", "", str(c).lower()) for c in df.columns}
    found = {}
    for target, aliases in STUDENT_ALIASES.items():
        match = target if target in df.columns else next((c for c, v in keys.items() if v in aliases), None)
        if match is not None:
            found[match] = target
    if not {"Membership Status", "Face Registration Status"}.issubset(found.values()):
        return df
    df = df.rename(columns=found)
    for col, positive in [("Membership Status", "Member"), ("Face Registration Status", "Registered")]:
        v = df[col].fillna("").astype(str).str.strip()
        yes = v.str.lower().isin([positive.lower(), "yes", "y", "active", "done", "completed"])
        df[col] = v.mask(yes, positive)
    if "Degree" in df.columns:
        df["Degree"] = df["Degree"].fillna("Not specified").astype(str).str.strip().replace("", "Not specified")
    return df


def batch_membership_section(df: pd.DataFrame) -> None:
    known = df[df["Batch_Year"] != "Not specified"] if "Batch_Year" in df.columns else df.iloc[0:0]
    with st.container(border=True):
        panel_header("Batch-wise students, membership and face registration", "Totals for each batch in the student sheet")
        if known.empty:
            st.info("No batch year found. Add a 'Batch' column to the student list (e.g. 2023 or 2023-27).")
            return
        by = summarise_students(known, "Batch_Year").sort_values("Batch_Year")
        years = by["Batch_Year"].tolist()
        counts = [("Total_Students", "Enrolled", STD_BLUE), ("Members", "Library members", STD_GREEN),
                  ("Face_Registered", "Face registered", STD_TEAL)]
        fig = go.Figure()
        for col, name, color in counts:
            fig.add_bar(x=years, y=by[col], name=name, marker_color=color,
                        hovertemplate=f"<b>Batch %{{x}}</b><br>{name}: %{{y:,.0f}}<extra></extra>",
                        **bar_labels(by[col], angle=-90 if len(years) > 5 else 0))
        style_fig(fig, 420)
        fig.update_layout(barmode="group", bargap=0.18, bargroupgap=0.05)
        fig.update_xaxes(type="category", title_text="Batch")
        fig.update_yaxes(range=headroom(by["Total_Students"], 1.25))
        show_chart(fig, "st_batch_counts", export_df=by, export_name="batch_membership_counts")
        missing = len(df) - len(known)
        if missing:
            st.caption(f"{missing:,} student(s) without a readable batch year are not shown in the batch-wise charts.")

    with st.container(border=True):
        panel_header("Batch-wise adoption rate", "Membership % and face registration %")
        fig = go.Figure()
        for col, name, color in [("Membership %", "Membership %", STD_BLUE), ("Face Reg %", "Face Reg %", STD_TEAL)]:
            fig.add_bar(x=years, y=by[col], name=name, marker_color=color,
                        hovertemplate=f"<b>Batch %{{x}}</b><br>{name}: %{{y:.1f}}%<extra></extra>",
                        **bar_labels(by[col], angle=-90 if len(years) > 7 else 0, suffix="%", decimals=1))
        style_fig(fig, 380)
        fig.update_layout(barmode="group", bargap=0.22, bargroupgap=0.05)
        fig.update_xaxes(type="category", title_text="Batch")
        fig.update_yaxes(range=[0, 125], ticksuffix="%")
        show_chart(fig, "st_batch_rates", export_df=by, export_name="batch_adoption_rates")


STUDENT_MEASURES = [("Total_Students", "Total students", STD_BLUE),
                    ("Members", "Library members", STD_GREEN),
                    ("Face_Registered", "Face registered", STD_TEAL)]


def student_breakdown_chart(df: pd.DataFrame, by: str, title: str, key: str, top_n: int | None = None) -> None:
    with st.container(border=True):
        subtitle = f"Top {top_n} by total students, with percentage of that group's total" if top_n else "Counts, with percentage of that group's total students"
        panel_header(f"{title}-wise students, membership and face registration", subtitle)
        if by not in df.columns or (df[by] == "Not specified").all():
            st.info(f"No {title} details found in the student sheet.")
            return
        g_all = summarise_students(df, by)
        g = g_all.head(top_n) if top_n else g_all
        if by == "_With_School":
            g = g.sort_values(by)
            g_all = g_all.sort_values(by)
        count_bars(g, by, key, export_df=g_all)


def count_bars(g: pd.DataFrame, by: str, key: str, has_face: bool = True, export_df: pd.DataFrame | None = None) -> None:
    rows = g[by].astype(str).tolist()
    fig = go.Figure()
    for col, name, color in STUDENT_MEASURES[:3 if has_face else 2]:
        style = bar_labels(g[col])
        if style and col != "Total_Students":
            style["text"] = [f"{v:,.0f} ({v / t * 100:.1f}%)" if t and v else "" for v, t in zip(g[col], g["Total_Students"])]
        fig.add_bar(y=rows, x=g[col], name=name, orientation="h", marker_color=color,
                    hovertemplate=f"<b>%{{y}}</b><br>{name}: %{{x:,.0f}}<extra></extra>", **style)
    style_fig(fig, max(320, 74 * len(g) + 90))
    fig.update_layout(barmode="group", bargap=0.2, bargroupgap=0.04, legend_traceorder="normal")
    fig.update_xaxes(range=headroom(g["Total_Students"], 1.3), showgrid=True, gridcolor=GRID_RGBA)
    fig.update_yaxes(type="category", showgrid=False, autorange="reversed")
    show_chart(fig, key, export_df=export_df if export_df is not None else g, export_name=key)


def program_column(df: pd.DataFrame) -> tuple:
    """Use 'program name' for program breakdowns."""
    if "program name" in df.columns and (df["program name"].fillna("Not specified") != "Not specified").any():
        return "program name", "program name"
    return None, "program name"


def with_school(df: pd.DataFrame, col: str, sep: str = " — ") -> pd.DataFrame:
    name = df[col].fillna("Not specified").astype(str)
    school = df["School_Name"].fillna("Not specified").astype(str)
    return df.assign(_With_School=(school + sep + name).where(school != "Not specified", name))


def _build_student_pivot_frames(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str], list[tuple], pd.DataFrame]:
    work = df.copy()
    work["school_name"] = work["School_Name"].fillna("Not specified").astype(str).str.strip()
    work["program name"] = (
        work["program name"].fillna("Not specified").astype(str).str.strip()
        if "program name" in work.columns else "Not specified"
    )
    work["course name"] = (
        work["course name"].fillna("Not specified").astype(str).str.strip()
        if "course name" in work.columns else "Not specified"
    )
    work["Year"] = (
        work["Batch_Year"].fillna("Not specified").astype(str).str.strip()
        if "Batch_Year" in work.columns else "Not specified"
    )
    work["Total No of Students"] = 1
    work["Library Membership"] = (work["Membership Status"].astype(str).str.strip() == "Member").astype(int)
    work["Face Registration"] = (work["Face Registration Status"].astype(str).str.strip() == "Registered").astype(int)

    years = sorted(work["Year"].unique(), reverse=True)
    grouped = (
        work.groupby(["school_name", "program name", "course name", "Year"], dropna=False)[
            ["Total No of Students", "Library Membership", "Face Registration"]
        ]
        .sum()
    )
    row_keys = (
        work.groupby(["school_name", "program name", "course name"], dropna=False)["Total No of Students"]
        .sum()
        .sort_values(ascending=False)
        .index.tolist()
    )
    return grouped, years, row_keys, work


def _pivot_export_table(grouped: pd.DataFrame, years: list[str], row_keys: list[tuple], work: pd.DataFrame) -> pd.DataFrame:
    metrics = ["Total No of Students", "Library Membership", "Face Registration"]
    records = []
    for sch, prog, crs in row_keys:
        row_dict = {"school_name": sch, "program name": prog, "course name": crs}
        for metric in metrics:
            tot = 0
            for y in years:
                v = int(grouped.loc[(sch, prog, crs, y), metric]) if (sch, prog, crs, y) in grouped.index else 0
                tot += v
                row_dict[f"{metric} ({y})"] = v
            row_dict[f"{metric} (Total)"] = tot
        records.append(row_dict)

    grand_dict = {"school_name": "GRAND TOTAL", "program name": "", "course name": ""}
    for metric in metrics:
        g_tot = 0
        for y in years:
            v = int(work.loc[work["Year"] == y, metric].sum())
            g_tot += v
            grand_dict[f"{metric} ({y})"] = v
        grand_dict[f"{metric} (Total)"] = g_tot
    records.append(grand_dict)
    return pd.DataFrame(records)


def student_pivot_table_view(df: pd.DataFrame) -> None:
    """Membership status table (rows: school_name, program name, course name; columns: Year;
    values: Total No of Students, Library Membership, Face Registration), rendered in full with no scrollbars."""
    with st.container(border=True):
        panel_header(
            "Membership status",
            "Rows: school_name, program name, course name · Columns: Year · Values: Total No of Students, Library Membership, Face Registration",
        )
        grouped, years, row_keys, work = _build_student_pivot_frames(df)

        val_cols = [
            ("Total No of Students", "Students", ""),
            ("Library Membership", "Membership", "alt"),
            ("Face Registration", "Face Reg", "teal"),
        ]
        width = len(years) + 1
        num_cols = len(val_cols) * width
        remaining_pct = max(36.0, 100.0 - 44.0)
        sub_col_pct = remaining_pct / max(1, num_cols)

        top = (
            '<tr>'
            '<th rowspan="2" class="m-col-school">school_name</th>'
            '<th rowspan="2" class="m-col-prog">program name</th>'
            '<th rowspan="2" class="m-col-course">course name</th>'
            + "".join(f'<th colspan="{width}" class="{cls}">{html.escape(label)}</th>' for _, label, cls in val_cols)
            + "</tr><tr>"
            + "".join(
                "".join(
                    f'<th class="{cls}" style="width:{sub_col_pct:.2f}%">{html.escape(y)}</th>'
                    for y in years + ["Total"]
                )
                for _, _, cls in val_cols
            )
            + "</tr>"
        )

        body = []
        for sch, prog, crs in row_keys:
            cells_html = []
            for metric, _, _ in val_cols:
                row_total = 0
                for y in years:
                    v = int(grouped.loc[(sch, prog, crs, y), metric]) if (sch, prog, crs, y) in grouped.index else 0
                    row_total += v
                    cells_html.append(f"<td>{f'{v:,}' if v else '-'}</td>")
                cells_html.append(f'<td class="m-tcol">{f"{row_total:,}" if row_total else "-"}</td>')
            body.append(
                f"<tr>"
                f'<td class="m-col-school">{html.escape(sch)}</td>'
                f'<td class="m-col-prog">{html.escape(prog)}</td>'
                f'<td class="m-col-course">{html.escape(crs)}</td>'
                f'{"".join(cells_html)}'
                f"</tr>"
            )

        grand_cells = []
        for metric, _, _ in val_cols:
            g_tot = 0
            for y in years:
                v = int(work.loc[work["Year"] == y, metric].sum())
                g_tot += v
                grand_cells.append(f"<td>{f'{v:,}' if v else '-'}</td>")
            grand_cells.append(f'<td class="m-tcol">{f"{g_tot:,}" if g_tot else "-"}</td>')

        body.append(
            f'<tr class="m-total"><td class="m-col-school" colspan="3">GRAND TOTAL</td>{"".join(grand_cells)}</tr>'
        )

        st.markdown(
            f'<div class="m-wrap-full"><table class="m-table-full"><thead>{top}</thead><tbody>{"".join(body)}</tbody></table></div>',
            unsafe_allow_html=True,
        )

        export_piv_df = _pivot_export_table(grouped, years, row_keys, work)
        chart_export_button(export_piv_df, "membership_status_pivot", key="pivot_table_export", sheet_name="Membership_Status")


def student_year_matrix(df: pd.DataFrame) -> None:
    with st.container(border=True):
        panel_header("Batch-wise cross view", "Choose a measure and compare batches across program name (with their school) or schools")
        group_col, group_label = program_column(df)
        dims = {label: col for label, col in [(group_label, group_col), ("School", "School_Name"), ("Degree", "Degree")]
                if col in df.columns and (df[col] != "Not specified").any()}
        if not dims or "Batch_Year" not in df.columns:
            st.info("Batch and program name / school details are needed for this view.")
            return
        c1, c2 = st.columns(2)
        dim = c1.radio("Compare by", list(dims), horizontal=True, key="st_matrix_dim")
        measure = c2.radio("Measure", [m[1] for m in STUDENT_MEASURES], horizontal=True, key="st_matrix_measure")
        value = next(m[0] for m in STUDENT_MEASURES if m[1] == measure)
        row_col = dims[dim]
        data = df.assign(**{row_col: df[row_col].fillna("Not specified")})
        if row_col == group_col:
            data, row_col = with_school(data, row_col), "_With_School"
        g = summarise_students(data, [row_col, "Batch_Year"])
        table = g.pivot_table(index=row_col, columns="Batch_Year", values=value, aggfunc="sum", fill_value=0)
        if row_col == "_With_School":
            table = table.loc[sorted(table.index), sorted(table.columns)]
        else:
            table = table.loc[table.sum(axis=1).sort_values(ascending=False).index, sorted(table.columns)]
        ylab = [f"{i}  (total {t:,.0f})" for i, t in zip(table.index, table.sum(axis=1))]
        xlab = [f"{c}<br>total {t:,.0f}" for c, t in zip(table.columns, table.sum(axis=0))]
        fig = go.Figure(
            go.Heatmap(
                z=table.values, x=xlab, y=ylab, xgap=3, ygap=3, showscale=False,
                colorscale=[[0, "#EAF3FA"], [0.5, STD_BLUE], [1, AU_NAVY]],
                text=[[f"{v:,.0f}" for v in row] for row in table.values],
                texttemplate="%{text}" if labels_on() else None, textfont=dict(size=12),
                hovertemplate="<b>%{y}</b><br>%{x}<br>%{z:,.0f}<extra></extra>",
            )
        )
        style_fig(fig, max(280, 38 * len(table) + 100), legend=False)
        fig.update_xaxes(type="category", side="top", ticks="")
        fig.update_yaxes(type="category", autorange="reversed", showgrid=False)
        show_chart(fig, "st_matrix", export_df=g, export_name="batch_cross_matrix")


SCHOOL_COLORS = [("business", "#92D050"), ("ascent", "#5B9BD5"), ("engineering", "#E6B9B8"),
                 ("law", "#FFC000"), ("liberal", "#BFBFBF")]
MEASURE_COLS = list(MEMBERSHIP_MEASURES.values())
SUMMARY_HEADS = ["Total Students", "Library Members", "Face Registered", "Not Yet Members", "Membership %", "Face Reg %"]


def school_color(name: str) -> str:
    return next((c for word, c in SCHOOL_COLORS if word in name.lower()), "#D9E1F2")


def _count(v) -> str:
    return f"{v:,.0f}" if v else "-"


def _pct_cell(part, whole, shade: bool = False) -> str:
    if not whole:
        return "<td>-</td>"
    p = part / whole
    style = f' style="background:rgba(99,190,123,{min(max(p, 0), 1) * .65:.2f})"' if shade else ""
    return f"<td{style}>{p * 100:.1f}%</td>"


def _summary_cells(v, has_face: bool) -> str:
    students, members, face = (v[c] for c in MEASURE_COLS)
    cells = f"<td>{_count(students)}</td><td>{_count(members)}</td>"
    if has_face:
        cells += f"<td>{_count(face)}</td>"
    cells += f"<td>{_count(max(students - members, 0) if students else 0)}</td>{_pct_cell(members, students)}"
    return cells + (_pct_cell(face, students) if has_face else "")


def _summary_heads(has_face: bool) -> list:
    return [h for h in SUMMARY_HEADS if has_face or not h.startswith("Face")]


def _has_face(df: pd.DataFrame) -> bool:
    return bool(df["_Has_Face"].any())


def _row(label: str, cells: str, css: str = "") -> str:
    return f'<tr class="{css}"><td>{html.escape(str(label))}</td>{cells}</tr>'


def _table(head: str, body: list) -> None:
    st.markdown(f'<div class="m-wrap"><table class="m-table"><thead>{head}</thead><tbody>{"".join(body)}</tbody></table></div>',
                unsafe_allow_html=True)


def _head(titles: list) -> str:
    return "<tr>" + "".join(f"<th>{html.escape(t)}</th>" for t in titles) + "</tr>"


def _totals(df: pd.DataFrame, by) -> pd.DataFrame:
    return df.sort_values("_Order", kind="stable").groupby(by, sort=False)[MEASURE_COLS].sum()


def membership_simple_view(df: pd.DataFrame, by: str, label: str, key: str) -> None:
    g = _totals(df, by)
    if by == "Batch_Year":
        g = g.sort_index()
    face = _has_face(df)
    with st.container(border=True):
        panel_header(f"{label}-wise summary")
        body = [_row(i, _summary_cells(v, face)) for i, v in g.iterrows()]
        body.append(_row("GRAND TOTAL", _summary_cells(g.sum(), face), "m-total"))
        _table(_head([label] + _summary_heads(face)), body)
        chart_export_button(g.reset_index(), f"membership_{key}_summary", key=f"exp_tbl_{key}", sheet_name=f"{label}_Summary")
    with st.container(border=True):
        panel_header(f"{label}-wise students and membership", "Percentages are of total students")
        count_bars(g.reset_index(), by, key, face)


def membership_program_view(df: pd.DataFrame) -> None:
    face = _has_face(df)
    span = len(_summary_heads(face)) + 2
    with st.container(border=True):
        panel_header("program name-wise summary", "Grouped by school, with school totals and a grand total")
        body = []
        for school in df.sort_values("_Order")["School_Name"].unique():
            part = df[df["School_Name"] == school]
            body.append(f'<tr class="m-school"><td colspan="{span}" style="background:{school_color(school)};text-align:center">'
                        f'{html.escape(school)}</td></tr>')
            levels = part.groupby("program name")["Level"].first()
            for prog_name, v in _totals(part, "program name").iterrows():
                body.append(_row(prog_name, f"<td>{html.escape(levels[prog_name])}</td>{_summary_cells(v, face)}"))
            body.append(_row(f"Total - {school}", f"<td></td>{_summary_cells(part[MEASURE_COLS].sum(), face)}", "m-sub"))
        body.append(_row("GRAND TOTAL", f"<td></td>{_summary_cells(df[MEASURE_COLS].sum(), face)}", "m-total"))
        _table(_head(["program name", "Level"] + _summary_heads(face)), body)
        prog_exp = df.groupby(["School_Name", "program name", "Level"], as_index=False)[MEASURE_COLS].sum()
        chart_export_button(prog_exp, "membership_program_name_summary", key="exp_tbl_prog_name", sheet_name="Program_Summary")
    schools = list(df.sort_values("_Order")["School_Name"].unique())
    with st.container(border=True):
        panel_header("program name-wise chart", "Choose a school")
        school = st.selectbox("School", schools, key="mb_program_school")
        count_bars(_totals(df[df["School_Name"] == school], "program name").reset_index(), "program name", "mb_program_chart", face)


def membership_program_year_view(df: pd.DataFrame) -> None:
    years = sorted(df["Batch_Year"].unique(), reverse=True)
    face_on = _has_face(df)
    subheads = ["Students", "Members", "Member %"] + (["Face Reg", "Face %"] if face_on else [])
    width = len(subheads)
    with st.container(border=True):
        panel_header("program name-wise, batch-wise register", "Scroll sideways to see every batch")
        top = '<tr><th rowspan="2">program name</th>' + "".join(
            f'<th colspan="{width}" class="{"alt" if i % 2 else ""}">{html.escape(y)}</th>' for i, y in enumerate(years))
        top += f'<th colspan="{width}">TOTAL</th></tr><tr>'
        for i in range(len(years) + 1):
            css = "alt" if i % 2 and i < len(years) else ""
            top += "".join(f'<th class="{css}">{t}</th>' for t in subheads)
        top += "</tr>"

        def block(v) -> str:
            students, members, face = (v[c] for c in MEASURE_COLS)
            cells_ = f"<td>{_count(students)}</td><td>{_count(members)}</td>{_pct_cell(members, students)}"
            return cells_ + (f"<td>{_count(face)}</td>{_pct_cell(face, students)}" if face_on else "")

        def cells(part) -> str:
            by_year = part.groupby("Batch_Year")[MEASURE_COLS].sum().reindex(years, fill_value=0)
            return "".join(block(by_year.loc[y]) for y in years) + block(part[MEASURE_COLS].sum())

        body = []
        for school in df.sort_values("_Order")["School_Name"].unique():
            part = df[df["School_Name"] == school]
            body.append(f'<tr class="m-school"><td style="background:{school_color(school)}">{html.escape(school)}</td>'
                        f'<td colspan="{width * (len(years) + 1)}" style="background:{school_color(school)}"></td></tr>')
            for prog_name in part.sort_values("_Order")["program name"].unique():
                body.append(_row(prog_name, cells(part[part["program name"] == prog_name])))
            body.append(_row(f"Total - {school}", cells(part), "m-sub"))
        body.append(_row("GRAND TOTAL", cells(df), "m-total"))
        _table(top, body)
        py_exp = df.groupby(["School_Name", "program name", "Batch_Year"], as_index=False)[MEASURE_COLS].sum()
        chart_export_button(py_exp, "membership_program_batch", key="exp_tbl_prog_batch", sheet_name="Program_Batch")


def membership_school_year_view(df: pd.DataFrame) -> None:
    years = sorted(df["Batch_Year"].unique())
    schools = list(df.sort_values("_Order")["School_Name"].unique())

    def pivot(col):
        return df.pivot_table(index="School_Name", columns="Batch_Year", values=col, aggfunc="sum",
                              fill_value=0).reindex(index=schools, columns=years, fill_value=0)

    tables = {c: pivot(c) for c in MEASURE_COLS}
    students = tables["Total_Students"]
    shown = 3 if _has_face(df) else 2
    for col, title in list(zip(MEASURE_COLS, ["Students (ERP)", "Library Members (Koha)", "Face Registered"]))[:shown]:
        t = tables[col]
        with st.container(border=True):
            panel_header(f"{title} — school by batch")
            body = [_row(sc, "".join(f"<td>{_count(v)}</td>" for v in t.loc[sc]) + f"<td><b>{_count(t.loc[sc].sum())}</b></td>")
                    for sc in schools]
            body.append(_row("Total", "".join(f"<td>{_count(v)}</td>" for v in t.sum()) + f"<td>{_count(t.to_numpy().sum())}</td>", "m-total"))
            _table(_head(["School"] + years + ["Total"]), body)
            chart_export_button(t.reset_index(), f"school_by_batch_{col}", key=f"exp_sy_{col}", sheet_name=col[:31])
    for col, title in [("Members", "Membership %"), ("Face_Registered", "Face Registration %")][:shown - 1]:
        t = tables[col]
        with st.container(border=True):
            panel_header(f"{title} — school by batch", "Darker green means a higher percentage")
            body = [_row(sc, "".join(_pct_cell(t.loc[sc, y], students.loc[sc, y], True) for y in years)
                         + _pct_cell(t.loc[sc].sum(), students.loc[sc].sum(), True)) for sc in schools]
            body.append(_row("Total", "".join(_pct_cell(t[y].sum(), students[y].sum()) for y in years)
                             + _pct_cell(t.to_numpy().sum(), students.to_numpy().sum()), "m-total"))
            _table(_head(["School"] + years + ["Total"]), body)


def membership_register_view(df: pd.DataFrame) -> None:
    years = sorted(df["Batch_Year"].unique(), reverse=True)
    blocks = [("Total_Students", "Students as per ERP"), ("Members", "Membership"),
              ("Face_Registered", "Face Registered")]
    width = len(years) + 1
    alt = lambda i: "alt" if i == 1 else ("teal" if i == 2 else "")
    top = '<tr><th rowspan="2">school_name</th><th rowspan="2">program name</th>' + "".join(
        f'<th colspan="{width}" class="{alt(i)}">{title}</th>' for i, (_, title) in enumerate(blocks))
    top += '<th rowspan="2">Membership %</th><th rowspan="2">Face Reg %</th></tr><tr>' + "".join(
        "".join(f'<th class="{alt(i)}">{y}</th>' for y in years + ["Total"]) for i in range(len(blocks))) + "</tr>"

    def value_cell(value, students, show_pct: bool, bold: bool) -> str:
        inner = _count(value)
        if bold:
            inner = f"<b>{inner}</b>"
        if show_pct and value and students:
            inner += f'<span class="m-pct">{value / students * 100:.1f}%</span>'
        return f'<td class="{"m-tcol" if bold else ""}">{inner}</td>'

    def cells(part) -> str:
        by_year = part.groupby("Batch_Year")[MEASURE_COLS].sum().reindex(years, fill_value=0)
        total = by_year.sum()
        out = ""
        for col, _ in blocks:
            share = col != "Total_Students"
            out += "".join(value_cell(by_year.at[y, col], by_year.at[y, "Total_Students"], share, False) for y in years)
            out += value_cell(total[col], total["Total_Students"], share, True)
        return (out + _pct_cell(total["Members"], total["Total_Students"], True)
                + _pct_cell(total["Face_Registered"], total["Total_Students"], True))

    body = []
    for school in df.sort_values("_Order")["School_Name"].unique():
        part = df[df["School_Name"] == school]
        prog_names = part.sort_values("_Order")["program name"].unique()
        school_cell = (f'<td class="m-sch" rowspan="{len(prog_names) + 1}" style="background:{school_color(school)}">'
                       f'{html.escape(school)}</td>')
        for k, prog_name in enumerate(prog_names):
            sub = part[part["program name"] == prog_name]
            css = "m-phd" if sub["Level"].iloc[0] == "Ph.D." else ""
            body.append(f'<tr class="{css}">{school_cell if k == 0 else ""}'
                        f'<td class="m-prog">{html.escape(prog_name)}</td>{cells(sub)}</tr>')
        body.append(f'<tr class="m-sub"><td class="m-prog">School total</td>{cells(part)}</tr>')
    body.append(f'<tr class="m-total"><td class="m-prog" colspan="2">GRAND TOTAL</td>{cells(df)}</tr>')

    with st.container(border=True):
        panel_header("Library membership details",
                     "Grouped by program name. Percentages under Membership and Face Registered are of students per ERP. "
                     "Scroll sideways to see all columns.")
        st.markdown(f'<div class="m-wrap"><table class="m-table m-reg"><thead>{top}</thead>'
                    f'<tbody>{"".join(body)}</tbody></table></div>', unsafe_allow_html=True)
        reg_exp = df.groupby(["School_Name", "program name", "Batch_Year"], as_index=False)[MEASURE_COLS].sum()
        chart_export_button(reg_exp, "membership_register_full", key="exp_reg_full", sheet_name="Membership_Register")
        if not _has_face(df):
            st.caption("The Excel file has no 'Face Registered' columns yet, so that block is empty.")

    with st.container(border=True):
        panel_header("School-wise totals", "Students, membership and face registration with percentages")
        count_bars(_totals(df, "School_Name").reset_index(), "School_Name", "mb_reg_school")
    with st.container(border=True):
        panel_header("Batch-wise totals", "Students, membership and face registration with percentages")
        by_year = _totals(df, "Batch_Year").sort_index(ascending=False).reset_index()
        count_bars(by_year, "Batch_Year", "mb_reg_year")


def membership_tab(df: pd.DataFrame) -> None:
    students, members, face = (df[c].sum() for c in MEASURE_COLS)
    share = lambda v: f"{v / students * 100:.1f}% of students" if students else ""
    face_on = _has_face(df)
    pending = max(students - members, 0)
    cards = [("Total students", n(students), "As per ERP", STD_BLUE),
             ("Library members", n(members), share(members) or "As per Koha", STD_GREEN)]
    if face_on:
        cards.append(("Face registered", n(face), share(face), STD_TEAL))
    cards.append(("Not yet members", n(pending), share(pending), STD_ORANGE))
    kpi_row(cards)
    st.write("")
    if not students and not members and not face:
        st.info("The membership sheet is loaded but has no figures yet. Enter the numbers in the Excel file in Drive.")
    over = df.groupby(["program name"])[MEASURE_COLS].sum()
    over = over[(over["Members"] > over["Total_Students"]) | (over["Face_Registered"] > over["Total_Students"])]
    if len(over):
        st.warning("Members (or face registrations) exceed the student count for: " + ", ".join(over.index))
    views = ["Membership register", "program name summary", "program name × Batch", "School summary", "School × Batch", "Batch summary", "Level summary"]
    view = st.radio("Membership view", views, horizontal=True, key="mb_view", label_visibility="collapsed")
    if view == views[0]:
        membership_register_view(df)
    elif view == views[1]:
        membership_program_view(df)
    elif view == views[2]:
        membership_program_year_view(df)
    elif view == views[3]:
        membership_simple_view(df, "School_Name", "School", "mb_school")
    elif view == views[4]:
        membership_school_year_view(df)
    elif view == views[5]:
        membership_simple_view(df, "Batch_Year", "Batch", "mb_year")
    else:
        membership_simple_view(df, "Level", "Level", "mb_level")


def period_summary(ff, tr, us, cycle_col) -> pd.DataFrame:
    parts = {}
    if not ff.empty:
        parts["Footfall"] = ff.groupby(cycle_col)["Footfall"].sum()
    if not tr.empty:
        parts["Circulation"] = tr.groupby(cycle_col)["TOTAL"].sum()
    if not us.empty:
        parts["Total Usage"] = us.groupby(cycle_col)["Total_Usage"].sum()
    out = pd.DataFrame(parts).sort_index()
    for c in list(out.columns):
        out[f"{c} YoY %"] = (out[c].pct_change() * 100).round(1)
    out.index.name = "Period"
    return out


# =====================================================================
# 4. SERVER-SIDE DATA STORE  (Google Drive recursive + Local fallback)
# =====================================================================
DATA_DIR = Path(os.environ.get("LIBRARY_DATA_DIR", "library_data"))
DATA_DIR.mkdir(parents=True, exist_ok=True)
ALLOWED_EXT = (".xlsx", ".xls")
DATASETS = {
    "footfall": "Footfall",
    "transactions": "Circulation transactions",
    "total_usage": "Online & physical usage",
    "students": "Student list",
    "membership": "Membership details",
}
try:
    from zoneinfo import ZoneInfo
    IST = ZoneInfo("Asia/Kolkata")
except Exception:
    IST = None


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


def _secret(name: str, default=None):
    try:
        return st.secrets[name] if name in st.secrets else default
    except Exception:
        return default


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
    return classify_and_parse(files)


def stored_files() -> list:
    return sorted(p for p in DATA_DIR.iterdir() if p.is_file() and p.suffix.lower() in ALLOWED_EXT)


def data_signature() -> tuple:
    return tuple((p.name, p.stat().st_mtime_ns, p.stat().st_size) for p in stored_files())


def _load(signature: tuple) -> dict:
    return classify_and_parse([DiskFile(DATA_DIR / name) for name, _, _ in signature])


def _iso_ts(s: str) -> float:
    return datetime.fromisoformat(s.replace("Z", "+00:00")).timestamp()


def prepare_data(data: dict) -> dict:
    cycled = {k: add_cycle_columns(data[k]) if not data[k].empty else pd.DataFrame()
              for k in ("footfall", "transactions", "total_usage")}
    cycled["students"] = data["students"]
    cycled["membership"] = data["membership"]
    data["cycled"] = cycled
    data["years"] = {col: sorted(set().union(*[set(cycled[k][col]) for k in ("footfall", "transactions", "total_usage")
                                               if not cycled[k].empty]))
                     for col, _ in CYCLES.values()}
    data["options"] = {col: sorted(set().union(*[set(data[k][col].dropna().astype(str)) for k in DATASETS
                                                 if col in data[k].columns]))
                       for col in COLUMN_ALIASES}
    return data


@st.cache_resource
def _store(version: int = 22) -> dict:
    return {"data": None, "signature": None, "files": [],
            "checked": 0.0, "error": None}


def refresh_store(store: dict, force: bool = False) -> None:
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
            loader = _load
        if force or signature != store["signature"]:
            data = prepare_data(loader(signature)) if signature else None
            store.update(data=data, signature=signature)
        store.update(files=files, error=None)
    except Exception as e:
        store["error"] = f"{type(e).__name__}: {e}"
    finally:
        store["checked"] = time.time()


def get_data():
    store = _store()
    age = time.time() - store["checked"]
    if DATA_SOURCE == "local":
        if data_signature() != store["signature"]:
            with st.spinner("Loading library data…"):
                refresh_store(store)
    elif store["signature"] is None:
        if not store["error"] or age > 30:
            with st.spinner("Loading library data from Google Drive…"):
                refresh_store(store)
    elif age > DRIVE_TTL:
        refresh_store(store)
    if store["error"]:
        st.session_state["drive_error"] = store["error"]
    else:
        st.session_state.pop("drive_error", None)
    return store["data"]


def file_infos() -> list:
    return _store()["files"]


def fmt_ts(ts: float) -> str:
    return datetime.fromtimestamp(ts, IST).strftime("%d %b %Y, %H:%M")


def last_updated_text() -> str:
    try:
        infos = file_infos()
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


def file_inventory(data) -> pd.DataFrame:
    rows = []
    for key, label in DATASETS.items():
        df = data[key]
        if df.empty:
            continue
        for fname, g in df.groupby("_Source_File"):
            rows.append({"File": fname, "Dataset": label, "Records": len(g)})
    return pd.DataFrame(rows)


def fmt_d(x) -> str:
    return x.strftime("%d %b %Y") if pd.notna(x) else "—"


def data_health(data) -> pd.DataFrame:
    rows = []
    for key, label in DATASETS.items():
        df = data[key]
        if df.empty:
            rows.append({"Dataset": label, "Records": 0, "From": "—", "To": "—", "Invalid / missing dates": "—"})
        elif "Date" in df.columns:
            rows.append({"Dataset": label, "Records": len(df), "From": fmt_d(df["Date"].min()),
                         "To": fmt_d(df["Date"].max()), "Invalid / missing dates": int(df["Date"].isna().sum())})
        else:
            rows.append({"Dataset": label, "Records": len(df), "From": "n/a", "To": "n/a", "Invalid / missing dates": "n/a"})
    return pd.DataFrame(rows)


def build_summary_workbook(data, cycle_col: str, periods: list) -> bytes:
    def prep(key):
        df = add_cycle_columns(data[key]) if not data[key].empty else pd.DataFrame()
        if not df.empty and periods:
            df = df[df[cycle_col].isin(periods)]
        return df

    ff, tr, us, stu = prep("footfall"), prep("transactions"), prep("total_usage"), data["students"]

    def keys(df, extra):
        return [cycle_col] + [c for c in extra if c in df.columns]

    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if not ff.empty:
            ff.groupby(keys(ff, ["School_Name", "Patron_Category", "Gender"]), dropna=False)["Footfall"].sum().reset_index().to_excel(
                writer, index=False, sheet_name="Footfall_Summary")
        if not tr.empty:
            tr.groupby(keys(tr, ["School_Name", "Patron_Category", "Gender"]), dropna=False)[["Checkout", "Checkin", "Renewal", "TOTAL"]].sum().reset_index().to_excel(
                writer, index=False, sheet_name="Transactions_Summary")
        if not us.empty:
            us.groupby([cycle_col, "Usage Category", "Usage_Type"], dropna=False)["Total_Usage"].sum().reset_index().to_excel(
                writer, index=False, sheet_name="Usage_Summary")
        if not stu.empty:
            summarise_students(stu, "School_Name").to_excel(writer, index=False, sheet_name="Student_Summary")
            if "Batch_Year" in stu.columns:
                summarise_students(stu, "Batch_Year").sort_values("Batch_Year").to_excel(
                    writer, index=False, sheet_name="Student_Batch_Summary")
            if "program name" in stu.columns:
                keys_ = ["School_Name", "program name"]
                summarise_students(stu.fillna({c: "Not specified" for c in keys_}), keys_).sort_values(keys_).to_excel(
                    writer, index=False, sheet_name="Student_Program_Name")
                summarise_students(stu.fillna({"program name": "Not specified"}), "program name").to_excel(
                    writer, index=False, sheet_name="Student_Program_Summary")
            if "course name" in stu.columns:
                summarise_students(stu.fillna({"course name": "Not specified"}), "course name").to_excel(
                    writer, index=False, sheet_name="Student_Course_Summary")
            if "Degree" in stu.columns:
                summarise_students(stu.fillna({"Degree": "Not specified"}), "Degree").to_excel(
                    writer, index=False, sheet_name="Student_Degree_Summary")
            detail = [c for c in ["Batch_Year", "School_Name", "program name", "course name", "Degree", "Gender"] if c in stu.columns]
            summarise_students(stu.fillna({c: "Not specified" for c in detail}), detail).sort_values(detail).to_excel(
                writer, index=False, sheet_name="Student_Detailed_Summary")
            if "Gender" in stu.columns:
                summarise_students(stu, "Gender").to_excel(writer, index=False, sheet_name="Student_Gender_Summary")
        mb = data["membership"]
        if not mb.empty:
            mb.sort_values(["_Order", "Batch_Year"])[["School_Name", "program name", "Level", "Batch_Year"] + MEASURE_COLS].to_excel(
                writer, index=False, sheet_name="Membership_Details")
        if not writer.sheets:
            pd.DataFrame({"Note": ["No data available"]}).to_excel(writer, index=False, sheet_name="Empty")
    return buf.getvalue()


# =====================================================================
# 5. ADMIN AUTH
# =====================================================================
if "is_admin" not in st.session_state:
    st.session_state["is_admin"] = False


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
# 6. PUBLIC DASHBOARD
# =====================================================================
def dashboard_page():
    render_sticky_filter_bar(st.empty(), active_filters)

    section_header("Circulation Dashboard")

    kpi_row(
        [
            ("Total footfall", n(ff_df["Footfall"].sum()) if not ff_df.empty else "—", "Library visits recorded", STD_BLUE),
            ("Circulation", n(tr_df["TOTAL"].sum()) if not tr_df.empty else "—", "Issues + returns + renewals", STD_GREEN),
            ("Online & physical usage", n(us_df["Total_Usage"].sum()) if not us_df.empty else "—", "Resource interactions", STD_ORANGE),
            (
                "Enrolled students",
                n(student_total) if student_total else "—",
                f"{member_total / student_total * 100:.1f}% are library members" if student_total else "",
                STD_PURPLE,
            ),
        ]
    )
    site_header("dashboard")
    data = get_data()
    if not data:
        st.info("The dashboard is being updated. Please check back shortly.")
        st.sidebar.page_link(ADMIN_PAGE, label="Administrator login")
        return

    ff_df, tr_df, us_df, st_df, mb_df = (data["cycled"][k] for k in DATASETS)

    sidebar_title("Filters")
    st.sidebar.caption("Nothing ticked means all.")
    st.sidebar.toggle("Show data labels", value=True, key="show_labels")

    with st.sidebar.expander("Year type", expanded=False):
        cycle = st.radio("Year type", list(CYCLES), key="year_type", label_visibility="collapsed")
    cycle_col = CYCLES[cycle][0]
    cycle_name = cycle.split(" (")[0]

    available_years = data["years"][cycle_col]
    selected_years = check_filter("Year", available_years, f"year_{cycle_col}")

    quarters = quarter_map(cycle)
    selected_quarters = check_filter("Quarter", list(quarters), f"quarter_{cycle_col}")
    month_options = [m for q, ms in quarters.items() if not selected_quarters or q in selected_quarters for m in ms]
    selected_months = check_filter("Month", month_options, f"month_{cycle_col}")
    months = [m for m in month_options if not selected_months or m in selected_months]

    ff_df, tr_df, us_df = (filter_time(d, cycle_col, selected_years, months) for d in (ff_df, tr_df, us_df))

    frames = {"footfall": ff_df, "transactions": tr_df, "total_usage": us_df, "students": st_df, "membership": mb_df}
    picks = {}
    for column, label, group in [("School_Name", "school_name", "school"),
                                 ("Patron_Category", "Patron type", "patron"),
                                 ("Gender", "Gender", "gender"),
                                 ("program name", "program name", "program_name"),
                                 ("course name", "course name", "course_name")]:
        options = data["options"][column]
        if not options:
            continue
        missing = [DATASETS[k] for k in DATASETS if not data[k].empty and column not in data[k].columns]
        note = f"Does not apply to: {', '.join(missing)}" if missing else ""
        picks[column] = check_filter(label, options, group, note)
        if picks[column]:
            frames = {k: filter_values(d, column, picks[column]) for k, d in frames.items()}
    ff_df, tr_df, us_df, st_df, mb_df = (frames[k] for k in DATASETS)

    selected_batches, selected_levels = [], []
    batch_options = sorted(set().union(*[set(data[k]["Batch_Year"]) for k in ("students", "membership")
                                         if "Batch_Year" in data[k].columns]))
    if batch_options:
        selected_batches = check_filter("batch", batch_options, "batch", "Applies to membership data only.")
        if "Batch_Year" in st_df.columns:
            st_df = filter_values(st_df, "Batch_Year", selected_batches)
        mb_df = filter_values(mb_df, "Batch_Year", selected_batches)
    if not data["membership"].empty:
        level_options = sorted(set(data["membership"]["Level"]))
        selected_levels = check_filter("Level", level_options, "level", "Applies to membership details only.")
        mb_df = filter_values(mb_df, "Level", selected_levels)

    use_summary = not data["membership"].empty
    has_face = not use_summary or bool(data["membership"]["_Has_Face"].any())

    st.sidebar.button("Reset filters", on_click=reset_filters, **STRETCH)
    st.sidebar.divider()
    st.sidebar.caption(f"Last updated: {last_updated_text()}")
    st.sidebar.page_link(ADMIN_PAGE, label="Administrator login")

    active_filters = [
        (cycle_name, selected_years),
        ("Quarter", selected_quarters),
        ("Month", selected_months),
        ("school_name", picks.get("School_Name", [])),
        ("Patron", picks.get("Patron_Category", [])),
        ("Gender", picks.get("Gender", [])),
        ("program name", picks.get("program name", [])),
        ("course name", picks.get("course name", [])),
        ("batch", selected_batches),
        ("Level", selected_levels),
    ]
    render_sticky_filter_bar(st.empty(), active_filters)

    if use_summary:
        student_total, member_total, face_total = (
            (mb_df[c].sum() if not mb_df.empty else 0) for c in MEMBERSHIP_MEASURES.values())
    else:
        student_total = len(st_df)
        member_total = (st_df["Membership Status"] == "Member").sum() if student_total else 0
        face_total = (st_df["Face Registration Status"] == "Registered").sum() if student_total else 0

    kpi_row(
        [
            ("Total footfall", n(ff_df["Footfall"].sum()) if not ff_df.empty else "—", "Library visits recorded", STD_BLUE),
            ("Circulation", n(tr_df["TOTAL"].sum()) if not tr_df.empty else "—", "Issues + returns + renewals", STD_GREEN),
            ("Online & physical usage", n(us_df["Total_Usage"].sum()) if not us_df.empty else "—", "Resource interactions", STD_ORANGE),
            (
                "Enrolled students",
                n(student_total) if student_total else "—",
                f"{member_total / student_total * 100:.1f}% are library members" if student_total else "",
                STD_PURPLE,
            ),
        ]
    )
    st.write("")

    views = ["Overview", "Footfall", "Circulation", "Online vs. Physical Usage", "Membership & Face Reg"]
    view = st.radio("View", views, horizontal=True, key="view", label_visibility="collapsed")

    # =====================================================================
    # TAB 0 — OVERVIEW
    # =====================================================================
    if view == views[0]:
        insights = []
        if not ff_df.empty and ff_df["Footfall"].sum() > 0:
            m = ff_df.groupby("MonthName")["Footfall"].sum().reindex(months, fill_value=0)
            insights.append(("Busiest month", m.idxmax(), f"{m.max() / m.sum() * 100:.1f}% of all visits · {n(m.max())}"))
            s = ff_df.groupby("School_Name")["Footfall"].sum().sort_values(ascending=False)
            if not s.empty:
                insights.append(("Most active school", str(s.index[0]), f"{s.iloc[0] / s.sum() * 100:.1f}% of footfall"))
        if not tr_df.empty and tr_df["TOTAL"].sum() > 0:
            m = tr_df.groupby("MonthName")["TOTAL"].sum().reindex(months, fill_value=0)
            insights.append(("Peak circulation month", m.idxmax(), f"{n(m.max())} transactions"))
        if not us_df.empty and us_df["Total_Usage"].sum() > 0:
            ct = us_df.groupby("Usage Category")["Total_Usage"].sum()
            online = ct.get("Online Usage", 0) / ct.sum() * 100
            insights.append(("Online share of usage", f"{online:.1f}%", f"Physical usage: {100 - online:.1f}%"))
        if student_total and has_face:
            face = face_total / student_total * 100
            insights.append(("Face registration", f"{face:.1f}%", "of enrolled students registered"))
        if insights:
            for i in range(0, len(insights), 4):
                cols = st.columns(4)
                for col, (lab, val, note) in zip(cols, insights[i:i + 4]):
                    col.markdown(insight_card(lab, val, note), unsafe_allow_html=True)
            st.write("")

        with st.container(border=True):
            panel_header("Visits vs. borrowing", f"Monthly footfall (bars) against circulation (line) — {cycle_name.lower()} order")
            if ff_df.empty and tr_df.empty:
                st.info("Footfall and Transaction data required to compare visits with borrowing.")
            else:
                fig = make_subplots(specs=[[{"secondary_y": True}]])
                ov_df = pd.DataFrame({"Month": months})
                if not ff_df.empty:
                    m_ff = ff_df.groupby("MonthName")["Footfall"].sum().reindex(months, fill_value=0)
                    ov_df["Footfall"] = m_ff.values
                    fig.add_bar(x=months, y=m_ff.values, name="Footfall", marker_color=STD_BLUE, opacity=0.9,
                                hovertemplate="<b>%{x}</b><br>Footfall: %{y:,.0f}<extra></extra>",
                                **bar_labels(m_ff.values, position="inside", angle=-90))
                if not tr_df.empty:
                    m_tr = tr_df.groupby("MonthName")["TOTAL"].sum().reindex(months, fill_value=0)
                    ov_df["Circulation"] = m_tr.values
                    fig.add_trace(
                        go.Scatter(x=months, y=m_tr.values, name="Circulation",
                                   line=dict(color=STD_ORANGE, width=3), marker=dict(size=8),
                                   hovertemplate="<b>%{x}</b><br>Circulation: %{y:,.0f}<extra></extra>",
                                   cliponaxis=False, **line_labels(m_tr.values)),
                        secondary_y=True,
                    )
                style_fig(fig, 440)
                fig.update_yaxes(title_text="Footfall", secondary_y=False, rangemode="tozero")
                fig.update_yaxes(title_text="Circulation", secondary_y=True, showgrid=False, rangemode="tozero")
                if not ff_df.empty and not tr_df.empty:
                    top_ff = float(m_ff.max()) or 1
                    top_tr = float(m_tr.max()) or 1
                    fig.update_yaxes(secondary_y=False, range=[0, top_ff * 1.9],
                                     tickvals=[top_ff * i / 4 for i in range(5)], tickformat="~s")
                    fig.update_yaxes(secondary_y=True, range=[-top_tr * 1.1, top_tr * 1.2],
                                     tickvals=[top_tr * i / 4 for i in range(5)], tickformat="~s")
                show_chart(fig, "ov_visits_vs_borrowing", export_df=ov_df, export_name="overview_visits_vs_borrowing")

        section_header(f"{cycle_name}-on-{cycle_name.split()[0]} comparison")
        ps = period_summary(ff_df, tr_df, us_df, cycle_col)
        if ps.empty:
            st.info("No data available for period comparison.")
        else:
            base_cols = [c for c in ["Footfall", "Circulation", "Total Usage"] if c in ps.columns]
            cols = st.columns(max(1, len(base_cols)))
            for col, metric, colr in zip(cols, base_cols, [STD_BLUE, STD_GREEN, STD_ORANGE]):
                with col:
                    with st.container(border=True):
                        panel_header(metric, "Period totals & YoY %")
                        yoy_col = f"{metric} YoY %"
                        yoy_text = [
                            f"{val:,.0f}<br>{f'{v:+.1f}%' if pd.notna(v) else 'Base'}" if pd.notna(val) else ""
                            for val, v in zip(ps[metric], ps[yoy_col])
                        ]
                        fig = go.Figure(
                            go.Bar(
                                x=ps.index.tolist(),
                                y=ps[metric].fillna(0).tolist(),
                                marker_color=colr,
                                text=yoy_text if labels_on() else None,
                                textposition="outside",
                                cliponaxis=False,
                                hovertemplate="<b>%{x}</b><br>" + metric + ": %{y:,.0f}<extra></extra>",
                            )
                        )
                        style_fig(fig, 320, legend=False)
                        fig.update_xaxes(type="category")
                        fig.update_yaxes(range=headroom(ps[metric], 1.3))
                        p_exp = ps[[c for c in [metric, yoy_col] if c in ps.columns]].reset_index()
                        show_chart(fig, f"ov_period_{metric}", export_df=p_exp, export_name=f"period_comparison_{metric}")

    # =====================================================================
    # TAB 1 — FOOTFALL
    # =====================================================================
    if view == views[1]:
        if ff_df.empty:
            empty_state(data["footfall"], "footfall")
        else:
            total_visits = ff_df["Footfall"].sum()
            active_days = ff_df["Date"].dt.date.nunique()
            kpi_row(
                [
                    ("Total visits", n(total_visits), "All entries in selection", STD_BLUE),
                    ("Unique visitors", n(ff_df["Card_Number"].nunique()) if "Card_Number" in ff_df.columns else "—", "Distinct card numbers", STD_GREEN),
                    ("Active days", n(active_days), "Days with at least one visit", STD_ORANGE),
                    ("Avg. visits / active day", n(total_visits / active_days) if active_days else "—", "Daily average", STD_PURPLE),
                ]
            )
            st.write("")

            m_ff = ff_df.groupby("MonthName")["Footfall"].sum().reindex(months, fill_value=0)
            col_a, col_b = st.columns([3, 2])
            with col_a:
                with st.container(border=True):
                    panel_header(f"Monthly footfall — {cycle_name}", "Peak month highlighted")
                    column_chart(
                        months, m_ff.values, "ff_monthly", color=STD_BLUE,
                        export_df=pd.DataFrame({"Month": months, "Footfall": m_ff.values}),
                        export_name="footfall_monthly",
                    )
            with col_b:
                with st.container(border=True):
                    if "Library_Location" in ff_df.columns:
                        panel_header("Footfall by location / floor", "Share of total visits")
                        loc = ff_df.groupby("Library_Location")["Footfall"].sum().sort_values(ascending=False)
                        donut_chart(
                            loc.index, loc.values, "ff_location", center_text=f"{n(loc.sum())}<br>visits",
                            export_df=loc.reset_index().rename(columns={"Library_Location": "Location"}),
                            export_name="footfall_by_location",
                        )
                    elif "Patron_Category" in ff_df.columns:
                        panel_header("Footfall by patron category", "Share of total visits")
                        pc = ff_df.groupby("Patron_Category")["Footfall"].sum().sort_values(ascending=False)
                        donut_chart(
                            pc.index, pc.values, "ff_patron_donut", center_text=n(pc.sum()),
                            export_df=pc.reset_index(),
                            export_name="footfall_by_patron_share",
                        )

            with st.container(border=True):
                panel_header("Daily footfall trend", "Opens on the latest 45 days; drag the slider below to see other dates")
                daily = ff_df.groupby(ff_df["Date"].dt.normalize())["Footfall"].sum().sort_index()
                daily = daily.asfreq("D", fill_value=0)
                cal = add_cycle_columns(pd.DataFrame({"Date": daily.index}))
                keep = cal["MonthName"].isin(months)
                if selected_years:
                    keep &= cal[cycle_col].isin(selected_years)
                keep = keep.to_numpy()
                daily = daily.where(keep)
                avg = daily.rolling(7, min_periods=1).mean().where(keep)
                fig = go.Figure()
                fig.add_bar(x=daily.index, y=daily.values, name="Daily visits", marker_color=STD_BLUE, opacity=0.35,
                            hovertemplate="%{x|%d %b %Y}<br>%{y:,.0f} visits<extra></extra>",
                            **bar_labels(daily.values, angle=-90))
                fig.add_trace(go.Scatter(x=daily.index, y=avg, name="7-day average",
                                         line=dict(color=STD_ORANGE, width=2.6), marker=dict(size=4),
                                         hovertemplate="%{x|%d %b %Y}<br>Avg: %{y:,.0f}<extra></extra>",
                                         **line_labels(avg.values, every=7, color=STD_ORANGE)))
                style_fig(fig, 420)
                hide_crowded_labels(fig)
                fig.update_xaxes(rangeslider=dict(visible=True, thickness=0.08))
                fig.update_yaxes(range=headroom(daily.values, 1.35))
                last_day = daily.last_valid_index()
                if last_day is not None and len(daily) > 45:
                    fig.update_xaxes(range=[last_day - pd.Timedelta(days=44.5), last_day + pd.Timedelta(days=0.5)])
                daily_exp = pd.DataFrame({
                    "Date": daily.index.strftime("%Y-%m-%d"),
                    "Daily_Visits": daily.fillna(0).values,
                    "Rolling_7Day_Avg": avg.fillna(0).round(2).values,
                })
                show_chart(fig, "ff_daily", export_df=daily_exp, export_name="footfall_daily_trend")

            col_c, col_d = st.columns(2)
            with col_c:
                with st.container(border=True):
                    panel_header("Footfall by school", "Top 15 schools / institutes")
                    s_ff = ff_df.groupby("School_Name")["Footfall"].sum().sort_values(ascending=False)
                    hbar_chart(s_ff, "ff_school", color=STD_BLUE, export_df=s_ff.reset_index(), export_name="footfall_by_school")
            with col_d:
                with st.container(border=True):
                    if "Patron_Category" in ff_df.columns:
                        panel_header("Footfall by patron category")
                        p_ff = ff_df.groupby("Patron_Category")["Footfall"].sum().sort_values(ascending=False)
                        hbar_chart(p_ff, "ff_patron", color=STD_GREEN, export_df=p_ff.reset_index(), export_name="footfall_by_patron")

            if "Gender" in ff_df.columns:
                with st.container(border=True):
                    panel_header("Footfall by gender", "Share of total visits")
                    g = ff_df.groupby("Gender")["Footfall"].sum().sort_values(ascending=False)
                    donut_chart(g.index, g.values, "ff_gender", center_text=n(g.sum()),
                                export_df=g.reset_index(), export_name="footfall_by_gender")

            with st.container(border=True):
                panel_header("When do patrons visit?", "Weekday × month heatmap of total visits")
                wk = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
                heat = (
                    ff_df.pivot_table(index="Weekday", columns="MonthName", values="Footfall", aggfunc="sum", fill_value=0)
                    .reindex(index=wk, columns=months, fill_value=0)
                )
                fig = go.Figure(
                    go.Heatmap(
                        z=heat.values, x=heat.columns, y=heat.index,
                        colorscale=[[0, "#EAF3FA"], [0.5, STD_BLUE], [1, AU_NAVY]], xgap=3, ygap=3,
                        text=[fmt_labels(row) for row in heat.values],
                        texttemplate="%{text}" if labels_on() else None, textfont=dict(size=11),
                        hovertemplate="%{y}, %{x}<br>%{z:,.0f} visits<extra></extra>",
                        colorbar=dict(title="Visits", thickness=12),
                    )
                )
                style_fig(fig, 360, legend=False)
                fig.update_yaxes(autorange="reversed", showgrid=False)
                show_chart(fig, "ff_heatmap", export_df=heat.reset_index(), export_name="footfall_weekday_month_heatmap")

    # =====================================================================
    # TAB 2 — CIRCULATION
    # =====================================================================
    if view == views[2]:
        if tr_df.empty:
            empty_state(data["transactions"], "circulation")
        else:
            co, ci, re_, tot = (tr_df[c].sum() for c in ["Checkout", "Checkin", "Renewal", "TOTAL"])
            kpi_row(
                [
                    ("Check-outs (issues)", n(co), "Books issued", STD_BLUE),
                    ("Check-ins (returns)", n(ci), "Books returned", STD_GREEN),
                    ("Renewals", n(re_), f"{re_ / co * 100:.1f}% of issues" if co else "", STD_ORANGE),
                    ("Total circulation", n(tot), "All transactions", STD_PURPLE),
                ]
            )
            st.write("")

            col_a, col_b = st.columns([3, 2])
            with col_a:
                with st.container(border=True):
                    panel_header(f"Monthly circulation — {cycle_name}", "Check-outs, check-ins and renewals")
                    m_tr = tr_df.groupby("MonthName")[["Checkout", "Checkin", "Renewal"]].sum().reindex(months, fill_value=0)
                    fig = go.Figure()
                    for c in ["Checkout", "Checkin", "Renewal"]:
                        fig.add_bar(x=months, y=m_tr[c], name=c, marker_color=CIRC_COLORS[c],
                                    hovertemplate=f"<b>%{{x}}</b><br>{c}: %{{y:,.0f}}<extra></extra>",
                                    **bar_labels(m_tr[c], angle=-90))
                    style_fig(fig, 440)
                    fig.update_layout(barmode="group", bargap=0.12, bargroupgap=0.04)
                    fig.update_yaxes(range=headroom(m_tr.to_numpy().ravel(), 1.3))
                    show_chart(fig, "tr_monthly", export_df=m_tr.reset_index(), export_name="circulation_monthly")
            with col_b:
                with st.container(border=True):
                    panel_header("Transaction mix", "Share of each transaction type")
                    mix_df = pd.DataFrame({"Transaction_Type": ["Checkout", "Checkin", "Renewal"], "Count": [co, ci, re_]})
                    donut_chart(["Checkout", "Checkin", "Renewal"], [co, ci, re_], "tr_mix",
                                center_text=f"{n(tot)}<br>total",
                                colors=[CIRC_COLORS[k] for k in ["Checkout", "Checkin", "Renewal"]], height=360,
                                export_df=mix_df, export_name="circulation_transaction_mix")

            if "School_Name" in tr_df.columns:
                with st.container(border=True):
                    panel_header("Transactions by school", "Stacked by transaction type, sorted by total")
                    s_tr = tr_df.groupby("School_Name")[["Checkout", "Checkin", "Renewal"]].sum()
                    s_tr["Total"] = s_tr.sum(axis=1)
                    s_all_desc = s_tr.sort_values("Total", ascending=False)
                    s_plot = s_tr.sort_values("Total", ascending=True).tail(15)
                    fig = go.Figure()
                    for c in ["Checkout", "Checkin", "Renewal"]:
                        fig.add_bar(y=s_plot.index.astype(str), x=s_plot[c], name=c, orientation="h", marker_color=CIRC_COLORS[c],
                                    hovertemplate=f"<b>%{{y}}</b><br>{c}: %{{x:,.0f}}<extra></extra>",
                                    **bar_labels(s_plot[c], position="inside"))
                    if labels_on():
                        for school, total in s_plot["Total"].items():
                            fig.add_annotation(x=total, y=str(school), text=f"<b>{total:,.0f}</b>", showarrow=False,
                                               xanchor="left", xshift=6)
                    style_fig(fig, max(300, 40 * len(s_plot) + 80))
                    hide_crowded_labels(fig)
                    fig.update_layout(barmode="stack", bargap=0.22)
                    fig.update_xaxes(showgrid=True, gridcolor=GRID_RGBA, range=headroom(s_plot["Total"], 1.15))
                    fig.update_yaxes(showgrid=False)
                    show_chart(fig, "tr_school", export_df=s_all_desc.reset_index(), export_name="circulation_by_school")

            if "Patron_Category" in tr_df.columns:
                with st.container(border=True):
                    panel_header("Transactions by patron category")
                    p_tr = tr_df.groupby("Patron_Category")["TOTAL"].sum().sort_values(ascending=False)
                    hbar_chart(p_tr, "tr_patron", color=STD_TEAL, export_df=p_tr.reset_index(), export_name="circulation_by_patron")

            if "Gender" in tr_df.columns:
                with st.container(border=True):
                    panel_header("Transactions by gender")
                    g_tr = tr_df.groupby("Gender")["TOTAL"].sum().sort_values(ascending=False)
                    donut_chart(g_tr.index, g_tr.values, "tr_gender", center_text=n(g_tr.sum()),
                                export_df=g_tr.reset_index(), export_name="circulation_by_gender")

    # =====================================================================
    # TAB 3 — ONLINE VS PHYSICAL USAGE
    # =====================================================================
    if view == views[3]:
        if us_df.empty:
            empty_state(data["total_usage"], "usage")
        else:
            cat_totals = us_df.groupby("Usage Category")["Total_Usage"].sum()
            online, physical, combined = cat_totals.get("Online Usage", 0), cat_totals.get("Physical Usage", 0), us_df["Total_Usage"].sum()
            kpi_row(
                [
                    ("Online usage", n(online), f"{online / combined * 100:.1f}% of total" if combined else "", STD_BLUE),
                    ("Physical usage", n(physical), f"{physical / combined * 100:.1f}% of total" if combined else "", STD_ORANGE),
                    ("Combined usage", n(combined), "All resource interactions", STD_PURPLE),
                ]
            )
            st.write("")

            col_a, col_b = st.columns([3, 2])
            with col_a:
                with st.container(border=True):
                    panel_header(f"Monthly online vs. physical usage — {cycle_name}")
                    m_us = (
                        us_df.pivot_table(index="MonthName", columns="Usage Category", values="Total_Usage", aggfunc="sum", fill_value=0)
                        .reindex(months, fill_value=0)
                    )
                    fig = go.Figure()
                    for c in m_us.columns:
                        fig.add_bar(x=months, y=m_us[c], name=c, marker_color=ONLINE_PHYSICAL.get(c, STD_SLATE),
                                    hovertemplate=f"<b>%{{x}}</b><br>{c}: %{{y:,.0f}}<extra></extra>",
                                    **bar_labels(m_us[c], angle=-90))
                    style_fig(fig, 440)
                    fig.update_layout(barmode="group", bargap=0.18, bargroupgap=0.05)
                    fig.update_yaxes(range=headroom(m_us.to_numpy().ravel(), 1.3))
                    show_chart(fig, "us_monthly", export_df=m_us.reset_index(), export_name="usage_monthly_online_physical")
            with col_b:
                with st.container(border=True):
                    panel_header("Online / physical split")
                    donut_chart(cat_totals.index, cat_totals.values, "us_split",
                                center_text=f"{n(combined)}<br>total",
                                colors=[ONLINE_PHYSICAL.get(c, STD_SLATE) for c in cat_totals.index], height=360,
                                export_df=cat_totals.reset_index(), export_name="usage_online_physical_split")

            with st.container(border=True):
                panel_header("Usage by service / resource type", "Top 15 resources, coloured by category")
                srv = (
                    us_df.groupby(["Usage Category", "Usage_Type"])["Total_Usage"].sum().reset_index()
                    .sort_values("Total_Usage", ascending=False)
                )
                top = srv.head(15).sort_values("Total_Usage", ascending=True)
                fig = go.Figure()
                for catg in top["Usage Category"].unique():
                    sub = top[top["Usage Category"] == catg]
                    fig.add_bar(y=sub["Usage_Type"].astype(str), x=sub["Total_Usage"], orientation="h", name=catg,
                                marker_color=ONLINE_PHYSICAL.get(catg, STD_SLATE),
                                hovertemplate="<b>%{y}</b><br>%{x:,.0f}<extra></extra>",
                                **bar_labels(sub["Total_Usage"]))
                style_fig(fig, max(300, 36 * len(top) + 80))
                fig.update_xaxes(showgrid=True, gridcolor=GRID_RGBA, range=[0, float(top["Total_Usage"].max()) * 1.18])
                fig.update_yaxes(showgrid=False, categoryorder="array", categoryarray=top["Usage_Type"].astype(str).tolist())
                show_chart(fig, "us_services", export_df=srv, export_name="usage_by_service_full")

    # =====================================================================
    # TAB 4 — STUDENT MEMBERSHIP & FACE REGISTRATION
    # =====================================================================
    if view == views[4] and use_summary:
        if mb_df.empty:
            empty_state(data["membership"], "membership")
        else:
            membership_tab(mb_df)

    if view == views[4] and not use_summary:
        if st_df.empty:
            empty_state(data["students"], "student")
        else:
            total_stu = len(st_df)
            members = int((st_df["Membership Status"] == "Member").sum())
            face_reg = int((st_df["Face Registration Status"] == "Registered").sum())
            kpi_row(
                [
                    ("Total students", n(total_stu), "Enrolled in selection", STD_BLUE),
                    ("Library members", n(members), f"{members / total_stu * 100:.1f}% of students", STD_GREEN),
                    ("Face registered", n(face_reg), f"{face_reg / total_stu * 100:.1f}% of students", STD_TEAL),
                    ("Not yet members", n(total_stu - members), "Outreach opportunity", STD_ORANGE),
                ]
            )
            st.write("")

            mb_sub_views = ["Membership status", "Batch & adoption charts", "School & program charts"]
            mb_sub = st.radio("Membership view", mb_sub_views, horizontal=True, key="st_sub_view", label_visibility="collapsed")

            if mb_sub == mb_sub_views[0]:
                student_pivot_table_view(st_df)
            elif mb_sub == mb_sub_views[1]:
                batch_membership_section(st_df)
                student_year_matrix(st_df)
            else:
                col_a, col_b = st.columns([2, 3])
                school_summary = summarise_students(st_df, "School_Name")
                with col_a:
                    with st.container(border=True):
                        panel_header("Adoption funnel", "Enrolled → member → face-registered")
                        fig = go.Figure(
                            go.Funnel(
                                y=["Enrolled", "Library members", "Face registered"], x=[total_stu, members, face_reg],
                                marker=dict(color=[STD_BLUE, STD_GREEN, STD_TEAL]),
                                textinfo="value+percent initial" if labels_on() else "none", textposition="auto",
                                hovertemplate="<b>%{y}</b><br>%{x:,.0f}<extra></extra>",
                            )
                        )
                        style_fig(fig, 360, legend=False)
                        funnel_df = pd.DataFrame({
                            "Stage": ["Enrolled", "Library members", "Face registered"],
                            "Count": [total_stu, members, face_reg],
                            "Pct_of_Enrolled": [
                                round(v / total_stu * 100, 1) if total_stu else 0.0
                                for v in [total_stu, members, face_reg]
                            ],
                        })
                        show_chart(fig, "st_funnel", export_df=funnel_df, export_name="student_adoption_funnel")
                with col_b:
                    with st.container(border=True):
                        panel_header("School-wise adoption rate", "Membership % and face registration %")
                        sp = school_summary.sort_values("Membership %", ascending=True)
                        fig = go.Figure()
                        fig.add_bar(y=sp["School_Name"].astype(str), x=sp["Membership %"], name="Membership %", orientation="h",
                                    marker_color=STD_BLUE, hovertemplate="<b>%{y}</b><br>Membership: %{x:.1f}%<extra></extra>",
                                    **bar_labels(sp["Membership %"], suffix="%", decimals=1))
                        fig.add_bar(y=sp["School_Name"].astype(str), x=sp["Face Reg %"], name="Face Reg %", orientation="h",
                                    marker_color=STD_TEAL, hovertemplate="<b>%{y}</b><br>Face reg: %{x:.1f}%<extra></extra>",
                                    **bar_labels(sp["Face Reg %"], suffix="%", decimals=1))
                        style_fig(fig, max(360, 52 * len(sp) + 80))
                        fig.update_layout(barmode="group", bargap=0.3, bargroupgap=0.05)
                        fig.update_xaxes(range=[0, 118], showgrid=True, gridcolor=GRID_RGBA, ticksuffix="%")
                        fig.update_yaxes(showgrid=False)
                        show_chart(fig, "st_school_rates", export_df=school_summary, export_name="school_adoption_rates")

                group_col, group_label = program_column(st_df)
                if group_col:
                    student_breakdown_chart(st_df, group_col, group_label, "st_program_name")
                    student_breakdown_chart(with_school(st_df, group_col), "_With_School",
                                            f"school_name and {group_label}", "st_school_program_name")
                else:
                    st.info("No program name details found in the student sheet.")
                if "course name" in st_df.columns and (st_df["course name"] != "Not specified").any():
                    student_breakdown_chart(st_df, "course name", "course name", "st_course_name_all")
                student_breakdown_chart(st_df, "School_Name", "school_name", "st_school_all")
                student_breakdown_chart(st_df, "Degree", "Degree", "st_degree_all")
                student_breakdown_chart(st_df, "Gender", "Gender", "st_gender_all")

                if "Gender" in st_df.columns:
                    with st.container(border=True):
                        panel_header("Students by gender")
                        g_st = st_df.groupby("Gender").size().sort_values(ascending=False)
                        donut_chart(g_st.index, g_st.values, "st_gender", center_text=n(g_st.sum()),
                                    export_df=g_st.reset_index().rename(columns={0: "Students"}),
                                    export_name="students_by_gender")


# =====================================================================
# 7. ADMIN CONSOLE
# =====================================================================
def admin_login_view():
    sidebar_title("Administration", admin=True)
    st.sidebar.page_link(DASH_PAGE, label="← Back to public dashboard")
    _, mid, _ = st.columns([1, 1.3, 1])
    with mid:
        with st.container(border=True):
            panel_header("Administrator sign-in", "Enter the administrator password to continue.")
            with st.form("admin_login"):
                pwd = st.text_input("Admin password", type="password")
                ok = st.form_submit_button("Sign in", type="primary", **STRETCH)
            if ok:
                expected = get_admin_password()
                if pwd and expected and hmac.compare_digest(pwd.strip().encode(), expected.encode()):
                    st.session_state["is_admin"] = True
                    st.rerun()
                else:
                    time.sleep(1)
                    st.error("Incorrect password." if expected else "Sign-in is not set up yet. See the message below.")
            if not get_admin_password():
                st.warning("No admin password is configured. Add this as the FIRST line of `.streamlit/secrets.toml` "
                           "(or of the Secrets box on Streamlit Cloud), then restart the app:\n\n"
                           '`admin_password = "choose-your-password"`')


def files_table(files: list, data) -> None:
    if not files:
        st.info("No files found yet." + (" Add Excel files to the Drive folder, then press Refresh now." if DATA_SOURCE == "gdrive" else " Upload your first workbook on the left."))
        return
    inv = file_inventory(data) if data else pd.DataFrame()
    rows = []
    for f in files:
        sub = inv[inv["File"].isin([f["name"], f["name"] + ".xlsx"])] if not inv.empty else pd.DataFrame()
        contents = "; ".join(f"{r.Dataset} ({int(r.Records):,})" for r in sub.itertuples()) or "Not recognised"
        rows.append({"File": f["name"], "Size (KB)": round(f["size"] / 1024, 1) if f["size"] else None,
                     "Modified": fmt_ts(f["ts"]), "Detected contents": contents})
    show_df(pd.DataFrame(rows), hide_index=True)

    if DATA_SOURCE == "local":
        with st.expander("Remove files"):
            to_remove = st.multiselect("Select files to remove", [f["name"] for f in files])
            confirm = st.checkbox("I understand this permanently deletes the selected files")
            if st.button("Remove selected", disabled=not (to_remove and confirm)):
                valid = {p.name: p for p in stored_files()}
                for name in to_remove:
                    if name in valid:
                        valid[name].unlink()
                st.session_state["flash"] = f"Removed {len(to_remove)} file(s)."
                st.rerun()


def admin_page():
    site_header("admin")
    if not st.session_state.get("is_admin"):
        admin_login_view()
        return

    sidebar_title("Administration", admin=True)
    st.sidebar.page_link(DASH_PAGE, label="View public dashboard →")
    if st.sidebar.button("Log out", **STRETCH):
        st.session_state["is_admin"] = False
        st.rerun()

    data = get_data()
    try:
        files = file_infos()
    except Exception:
        files = []

    total_records = sum(len(data[k]) for k in DATASETS) if data else 0
    periods = set()
    if data:
        for k in ("footfall", "transactions", "total_usage"):
            if not data[k].empty:
                periods |= set(add_cycle_columns(data[k])["Academic_Year"].unique())
    kpi_row(
        [
            ("Files in library", n(len(files)), "In Google Drive" if DATA_SOURCE == "gdrive" else "In data store", STD_BLUE),
            ("Total records", n(total_records), "Across all datasets", STD_GREEN),
            ("Academic years covered", n(len(periods)), ", ".join(sorted(periods)[-3:]) if periods else "No data yet", STD_ORANGE),
            ("Last updated", last_updated_text().split(",")[0], last_updated_text().split(", ")[-1] + " IST" if files else "", STD_PURPLE),
        ]
    )
    st.write("")

    t_up, t_health, t_exp = st.tabs(["Data source & files" if DATA_SOURCE == "gdrive" else "Upload & manage files", "Data health", "Reports & export"])

    with t_up:
        if st.session_state.get("flash"):
            st.success(st.session_state.pop("flash"))
        if st.session_state.get("drive_error"):
            st.error("Could not read from Google Drive — " + st.session_state["drive_error"])
        c1, c2 = st.columns([2, 3])
        with c1:
            with st.container(border=True):
                if DATA_SOURCE == "gdrive":
                    ok = not st.session_state.get("drive_error")
                    panel_header("Google Drive connection", "Reads Excel files from Drive folder and subfolders")
                    st.markdown(
                        f"- **Status:** {'Connected' if ok else 'Problem — see error above'}\n"
                        f"- **Service account:** `{drive_service_email()}`\n"
                        f"- **Auto-refresh:** every {DRIVE_TTL // 60} min"
                    )
                    st.link_button("Open Drive folder", f"https://drive.google.com/drive/folders/{GDRIVE_FOLDER_ID}", **STRETCH)
                    if st.button("Refresh now", type="primary", **STRETCH):
                        with st.spinner("Refreshing from Google Drive…"):
                            refresh_store(_store(), force=True)
                        st.session_state["flash"] = ("Data refreshed. The public dashboard is already using it."
                                                     if not _store()["error"] else "Refresh failed; showing the previous data.")
                        st.rerun()
                else:
                    panel_header("Upload workbooks", "Footfall, Transactions, Total Usage and Student List")
                    with st.form("upload_form", clear_on_submit=True):
                        ups = st.file_uploader("Excel files (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True)
                        submit = st.form_submit_button("Save to library", type="primary", **STRETCH)
                    if submit:
                        if not ups:
                            st.warning("Choose at least one file first.")
                        else:
                            saved, rejected = save_uploads(ups)
                            msg = f"Saved {len(saved)} file(s): " + ", ".join(saved) if saved else ""
                            if rejected:
                                msg += ("  \n" if msg else "") + "Skipped: " + ", ".join(rejected)
                            st.session_state["flash"] = msg or "Nothing was saved."
                            st.rerun()
        with c2:
            with st.container(border=True):
                panel_header("Files in library", "Active workbooks powering the dashboard")
                files_table(files, data)

    with t_health:
        if not data:
            st.info("No files loaded yet.")
        else:
            if data["unrecognized"]:
                st.warning("Skipped unrecognized sheets: " + ", ".join(data["unrecognized"]))
            with st.container(border=True):
                panel_header("Dataset summary", "Records, date coverage and rows with unreadable dates")
                show_df(data_health(data), hide_index=True)

            with st.container(border=True):
                panel_header("Records per month", "Check for gaps or missing uploads")
                fig = go.Figure()
                cov_frames = []
                for key, colr in [("footfall", STD_BLUE), ("transactions", STD_GREEN), ("total_usage", STD_ORANGE)]:
                    df = data[key]
                    if df.empty:
                        continue
                    s = df.dropna(subset=["Date"]).groupby(df["Date"].dt.to_period("M").astype(str)).size()
                    cov_frames.append(s.rename(DATASETS[key]))
                    position = {"footfall": "top center", "transactions": "bottom center", "total_usage": "middle right"}[key]
                    fig.add_trace(go.Scatter(x=s.index, y=s.values, name=DATASETS[key],
                                             line=dict(color=colr, width=2.5), cliponaxis=False,
                                             hovertemplate="%{x}<br>%{y:,} records<extra></extra>",
                                             **line_labels(s.values, position=position, color=colr)))
                style_fig(fig, 420)
                cov_exp = pd.concat(cov_frames, axis=1).fillna(0).astype(int).reset_index().rename(columns={"index": "Month"}) if cov_frames else None
                show_chart(fig, "admin_coverage", export_df=cov_exp, export_name="admin_records_per_month")

    with t_exp:
        if not data:
            st.info("No files loaded yet.")
        else:
            with st.container(border=True):
                panel_header("Aggregated NAAC / annual summary", "School- and category-level totals only (no personal patron identifiers).")
                e1, e2 = st.columns(2)
                cyc = e1.selectbox("Year type", list(CYCLES))
                ccol = CYCLES[cyc][0]
                avail = sorted(set().union(*[
                    set(add_cycle_columns(data[k])[ccol].unique()) for k in ("footfall", "transactions", "total_usage") if not data[k].empty
                ]))
                sel = e2.multiselect("Periods", avail, default=avail)
                st.download_button(
                    "Download summary workbook (.xlsx)",
                    data=build_summary_workbook(data, ccol, sel),
                    file_name="Alliance_Library_Usage_Summary.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                )


# =====================================================================
# 8. NAVIGATION
# =====================================================================
DASH_PAGE = st.Page(dashboard_page, title="Dashboard", default=True)
ADMIN_PAGE = st.Page(admin_page, title="Admin Console", url_path="admin")
try:
    pg = st.navigation([DASH_PAGE, ADMIN_PAGE], position="hidden")
except TypeError:
    pg = st.navigation([DASH_PAGE, ADMIN_PAGE])
pg.run()
site_footer()  # at the end of every page
