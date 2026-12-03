"""
Alliance University Central Library — Usage Statistics Dashboard
Website-style header, fixed filter panel, interactive Plotly charts, insight cards, YoY analysis.

Requires: streamlit>=1.36, plotly>=5.20, pandas, openpyxl
"""
from io import BytesIO
import hmac
import html
import os
import re
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

# =====================================================================
# 0. PAGE CONFIG, DESIGN TOKENS & GLOBAL CSS
# =====================================================================
st.set_page_config(
    page_title="Central Library — Usage Statistics | Alliance University",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="expanded",
)

NAVY = "#0B2545"
BLUE = "#1F6FB2"
TEAL = "#0F9D8A"
GOLD = "#E0A100"
CORAL = "#E4572E"
PURPLE = "#6C5CE7"
SLATE = "#64748B"
GRID = "#E5E9F0"
CAT_COLORS = [BLUE, TEAL, GOLD, CORAL, PURPLE, "#14B8A6", "#F97316", SLATE]
ONLINE_PHYSICAL = {"Online Usage": BLUE, "Physical Usage": GOLD}
CIRC_COLORS = {"Checkout": BLUE, "Checkin": TEAL, "Renewal": GOLD}

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
html, body, [class*="css"], .stMarkdown, button, input {{ font-family: 'Inter', 'Segoe UI', sans-serif; }}
.block-container, [data-testid="stMainBlockContainer"] {{
    padding: 1rem clamp(.75rem, 2.2vw, 2.5rem) 3rem !important; max-width: 100% !important; width: 100%;
}}
/* ---------- Hide Streamlit chrome (menu, deploy, Manage app, footer, badges) ---------- */
#MainMenu, footer, header [data-testid="stToolbar"], [data-testid="stToolbar"],
[data-testid="stDecoration"], [data-testid="stStatusWidget"], [data-testid="stAppDeployButton"],
.stDeployButton, [data-testid="manage-app-button"], [class*="viewerBadge"], [class*="_profileContainer"],
[class*="StyledThemeBadge"], a[href*="streamlit.io/cloud"], iframe[title*="streamlit_badge"] {{
    display: none !important; visibility: hidden !important; height: 0 !important;
}}
[data-testid="stHeader"] {{ display: none !important; }}

/* ---------- Full-width website header ---------- */
.site-header {{
    position: fixed; top: 0; left: 0; right: 0; height: 76px; z-index: 999999;
    display: flex; align-items: center; justify-content: space-between; gap: 18px;
    padding: 0 28px; background: #fff; border-bottom: 4px solid {GOLD};
    box-shadow: 0 2px 14px rgba(11,37,69,.10);
}}
.site-brand {{ display: flex; align-items: center; gap: 14px; min-width: 0; }}
.site-logo {{ display: flex; align-items: center; }}
.site-logo img {{ max-height: 52px; max-width: 190px; width: auto; display: block; }}
.site-logo .logo-mono {{ font-size: 1.5rem; }}
.site-name {{ border-left: 1px solid {GRID}; padding-left: 14px; min-width: 0; }}
.site-name b {{ display: block; color: {NAVY}; font-size: 1.12rem; line-height: 1.25; }}
.site-name span {{ display: block; color: {SLATE}; font-size: .8rem; }}
.site-nav {{ display: flex; gap: 6px; flex: 0 0 auto; }}
.site-nav a, .site-nav a:visited {{ color: {NAVY} !important; text-decoration: none !important; font-weight: 600;
    font-size: .9rem; padding: 9px 16px; border-radius: 8px; }}
.site-nav a:hover {{ background: #EEF3FA; }}
.site-nav a.active {{ background: {NAVY}; color: #fff !important; }}

/* app body starts below the header */
[data-testid="stAppViewContainer"] {{ top: 76px !important; }}

/* ---------- Fixed left panel: always open, no hide / show control ---------- */
[data-testid="stSidebarCollapseButton"], [data-testid="stSidebarCollapsedControl"],
[data-testid="collapsedControl"], [data-testid="stExpandSidebarButton"],
[data-testid="stSidebarResizeHandle"] {{ display: none !important; }}
section[data-testid="stSidebar"] {{
    display: block !important; visibility: visible !important; transform: none !important;
    margin-left: 0 !important; left: 0 !important; width: 300px !important; min-width: 300px !important;
    max-width: 300px !important; height: 100% !important; background: #F8FAFD; border-right: 1px solid {GRID};
}}
section[data-testid="stSidebar"] > div {{ width: 100% !important; }}
[data-testid="stSidebarHeader"] {{ height: .75rem !important; min-height: 0 !important; padding: 0 !important; }}
[data-testid="stSidebarUserContent"] {{ padding-top: .5rem !important; }}
.side-title {{ color: {NAVY}; font-weight: 700; font-size: 1.05rem; padding-bottom: 10px; border-bottom: 2px solid {GOLD}; }}

/* ---------- Page banner (edge to edge) ---------- */
.hero {{
    background: linear-gradient(120deg, {NAVY} 0%, #13407A 55%, {BLUE} 100%);
    margin: -1rem calc(-1 * clamp(.75rem, 2.2vw, 2.5rem)) 18px;
    padding: 34px clamp(.75rem, 2.2vw, 2.5rem); position: relative; overflow: hidden; color: #fff;
}}
.hero:after {{
    content: ""; position: absolute; right: -70px; top: -80px; width: 280px; height: 280px;
    border-radius: 50%; background: rgba(224,161,0,.20);
}}
.hero:before {{
    content: ""; position: absolute; right: 120px; bottom: -110px; width: 200px; height: 200px;
    border-radius: 50%; background: rgba(255,255,255,.06);
}}
.hero .eyebrow {{ font-size: .78rem; letter-spacing: .14em; text-transform: uppercase; color: #F3D27A; font-weight: 600; }}
.hero .title {{ font-size: 2.1rem; font-weight: 700; letter-spacing: -.01em; margin: 4px 0 2px; line-height: 1.2; }}
.hero .sub {{ color: #C9D8EC; font-size: .95rem; margin: 0 0 12px; }}
.pill {{
    display: inline-block; background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.25);
    color: #fff; padding: 4px 12px; border-radius: 999px; font-size: .78rem; font-weight: 500; margin: 0 8px 4px 0;
}}

/* ---------- Banner text & logo mark ---------- */
.hero-text {{ position: relative; z-index: 1; min-width: 0; }}
.logo-mono {{ color: {NAVY}; font-weight: 800; letter-spacing: .04em; line-height: 1; text-align: center; }}
.logo-mono small {{ display: block; height: 4px; width: 60%; margin: 6px auto 0; border-radius: 4px; background: {GOLD}; }}

/* ---------- Admin console variant ---------- */
.hero.admin {{ background: linear-gradient(120deg, #0F172A 0%, #1E293B 55%, #334155 100%); }}
.hero.admin:after {{ background: rgba(251,191,36,.18); }}
.hero.admin .eyebrow {{ color: #FBBF24; }}
.admin-badge {{ display:inline-block; background:#FEF3C7; color:#92400E; border:1px solid #FCD34D; border-radius:999px;
    padding:2px 10px; font-size:.7rem; font-weight:700; letter-spacing:.08em; text-transform:uppercase; margin-top:6px; }}

/* ---------- KPI cards ---------- */
.kpi {{
    background: #fff; border: 1px solid {GRID}; border-left: 5px solid var(--accent);
    border-radius: 14px; padding: 16px 18px 14px; box-shadow: 0 1px 3px rgba(16,24,40,.05);
    height: 100%;
}}
.kpi-label {{ color: {SLATE}; font-size: .74rem; font-weight: 600; letter-spacing: .06em; text-transform: uppercase; }}
.kpi-value {{ color: {NAVY}; font-size: 1.85rem; font-weight: 700; line-height: 1.25; margin-top: 4px; }}
.kpi-note {{ color: {SLATE}; font-size: .8rem; margin-top: 2px; min-height: 1.1em; }}

/* ---------- Insight cards ---------- */
.insight {{
    background: linear-gradient(180deg, #F8FAFD 0%, #F1F5FB 100%); border: 1px solid {GRID};
    border-radius: 14px; padding: 14px 16px; height: 100%;
}}
.insight .i-label {{ color: {BLUE}; font-size: .72rem; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; }}
.insight .i-value {{ color: {NAVY}; font-size: 1.25rem; font-weight: 700; margin: 4px 0 2px; }}
.insight .i-note {{ color: {SLATE}; font-size: .82rem; }}

/* ---------- Panels & headings ---------- */
.panel-title {{ color: {NAVY}; font-weight: 700; font-size: 1.02rem; margin: 0; }}
.panel-sub {{ color: {SLATE}; font-size: .82rem; margin: 0 0 6px; }}
.section-h {{ color: {NAVY}; font-weight: 700; font-size: 1.15rem; margin: 18px 0 8px; }}
[data-testid="stVerticalBlockBorderWrapper"] {{ border-radius: 14px; }}

/* ---------- Tabs ---------- */
.stTabs [data-baseweb="tab-list"] {{ gap: 6px; border-bottom: 1px solid {GRID}; }}
.stTabs [data-baseweb="tab"] {{ height: 46px; padding: 0 18px; font-weight: 600; color: {SLATE}; border-radius: 10px 10px 0 0; }}
.stTabs [aria-selected="true"] {{ color: {BLUE}; }}

/* ---------- Responsive ---------- */
.stTabs [data-baseweb="tab-list"] {{ overflow-x: auto; scrollbar-width: thin; }}
@media (max-width: 1100px) {{
    [data-testid="stHorizontalBlock"] {{ flex-wrap: wrap !important; row-gap: .75rem; }}
    [data-testid="stColumn"], div[data-testid="column"] {{ flex: 1 1 calc(50% - 1rem) !important; min-width: calc(50% - 1rem) !important; }}
    .hero .title {{ font-size: 1.6rem; }}
}}
@media (max-width: 640px) {{
    [data-testid="stColumn"], div[data-testid="column"] {{ flex: 1 1 100% !important; min-width: 100% !important; }}
    .hero {{ padding-top: 20px; padding-bottom: 20px; }}
    .hero .title {{ font-size: 1.35rem; }}
    .hero .sub {{ font-size: .85rem; }}
    .kpi-value {{ font-size: 1.5rem; }}
    .stTabs [data-baseweb="tab"] {{ padding: 0 12px; height: 42px; }}
}}
/* phones: the panel stays visible, stacked above the content */
@media (max-width: 767px) {{
    .site-header {{ padding: 0 12px; gap: 8px; }}
    .site-name {{ display: none; }}
    .site-logo img {{ max-width: 120px; }}
    .site-nav a {{ padding: 8px 9px; font-size: .78rem; }}
    [data-testid="stAppViewContainer"] {{ flex-direction: column !important; }}
    section[data-testid="stSidebar"] {{
        position: relative !important; top: 0 !important; width: 100% !important; min-width: 100% !important;
        max-width: 100% !important; height: 38vh !important; flex: 0 0 38vh !important;
        border-right: 0; border-bottom: 3px solid {GOLD};
    }}
}}

</style>
""",
    unsafe_allow_html=True,
)


# =====================================================================
# 1. UI / CHART HELPERS
# =====================================================================
def _version_tuple(v: str) -> tuple:
    parts = []
    for p in v.split(".")[:2]:
        digits = "".join(ch for ch in p if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts)


# Newer Streamlit replaced use_container_width with width="stretch"
_NEW_WIDTH_API = _version_tuple(st.__version__) >= (1, 50)
PLOT_CONFIG = {"responsive": True, "displaylogo": False, "modeBarButtonsToRemove": ["lasso2d", "select2d"]}


def show_chart(fig: go.Figure, key: str) -> None:
    if _NEW_WIDTH_API:
        st.plotly_chart(fig, width="stretch", key=key, config=PLOT_CONFIG)
    else:
        st.plotly_chart(fig, use_container_width=True, key=key, config=PLOT_CONFIG)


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
        font=dict(family="Inter, Segoe UI, sans-serif", size=12.5, color="#334155"),
        showlegend=legend,
        legend=dict(orientation="h", yanchor="bottom", y=1.0, xanchor="left", x=0, title=None),
        hoverlabel=dict(bgcolor="white", font_size=12.5, bordercolor=GRID),
        bargap=0.28,
    )
    fig.update_xaxes(showgrid=False, linecolor=GRID, ticks="outside", tickcolor=GRID)
    fig.update_yaxes(gridcolor=GRID, zeroline=False, automargin=True)
    return fig


def panel_header(title: str, subtitle: str = "") -> None:
    st.markdown(
        f'<p class="panel-title">{title}</p>' + (f'<p class="panel-sub">{subtitle}</p>' if subtitle else ""),
        unsafe_allow_html=True,
    )


def section_header(text: str) -> None:
    st.markdown(f'<div class="section-h">{text}</div>', unsafe_allow_html=True)


def kpi_card(label: str, value: str, note: str = "", accent: str = BLUE) -> str:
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


def empty_state(raw_df: pd.DataFrame, upload_hint: str, what: str) -> None:
    if raw_df.empty:
        st.info(f"{what.capitalize()} data is not available yet.")
    else:
        st.info(f"No {what} records match the current filters. Try widening the period or school selection.")


# ---------- Chart builders ----------
def column_chart(labels, values, key, height=340, highlight_peak=True, color=BLUE, y_title=None):
    vals = list(values)
    peak = max(range(len(vals)), key=lambda i: vals[i]) if vals and max(vals) > 0 else -1
    colors = [GOLD if (highlight_peak and i == peak) else color for i in range(len(vals))]
    fig = go.Figure(
        go.Bar(
            x=list(labels), y=vals, marker_color=colors,
            text=vals, texttemplate="%{y:.2s}", textposition="outside", cliponaxis=False,
            hovertemplate="<b>%{x}</b><br>%{y:,.0f}<extra></extra>",
        )
    )
    style_fig(fig, height, legend=False)
    fig.update_yaxes(title=y_title, rangemode="tozero")
    show_chart(fig, key)


def hbar_chart(series: pd.Series, key, color=BLUE, top_n=15):
    s = series.sort_values(ascending=False).head(top_n).sort_values(ascending=True)
    fig = go.Figure(
        go.Bar(
            x=s.values, y=s.index.astype(str), orientation="h", marker_color=color,
            text=s.values, texttemplate="%{x:,.0f}", textposition="outside", cliponaxis=False,
            hovertemplate="<b>%{y}</b><br>%{x:,.0f}<extra></extra>",
        )
    )
    style_fig(fig, max(260, 36 * len(s) + 60), legend=False)
    fig.update_xaxes(range=[0, float(s.max()) * 1.18 if len(s) and s.max() > 0 else 1], showgrid=True, gridcolor=GRID)
    fig.update_yaxes(showgrid=False)
    show_chart(fig, key)


def donut_chart(labels, values, key, center_text="", colors=None, height=340):
    fig = go.Figure(
        go.Pie(
            labels=list(labels), values=list(values), hole=0.62, sort=False,
            marker=dict(colors=colors or CAT_COLORS, line=dict(color="white", width=2)),
            textinfo="percent", textfont=dict(size=12.5, color="white"),
            hovertemplate="<b>%{label}</b><br>%{value:,.0f} (%{percent})<extra></extra>",
        )
    )
    style_fig(fig, height, legend=True)
    fig.update_layout(
        legend=dict(orientation="h", yanchor="top", y=-0.02, xanchor="center", x=0.5),
        annotations=[dict(text=center_text, x=0.5, y=0.5, showarrow=False, font=dict(size=17, color=NAVY))],
    )
    show_chart(fig, key)


def _logo_data_uri():
    """Logo from assets/logo.(png|jpg|jpeg|svg|webp) next to app.py, or `logo_url` in Secrets."""
    url = _secret("logo_url", "")
    if url:
        return str(url)
    import base64
    try:
        base = Path(__file__).parent
    except NameError:
        base = Path.cwd()
    mime = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".svg": "image/svg+xml", ".webp": "image/webp"}
    for folder in (base / "assets", base):
        for ext, mt in mime.items():
            f = folder / f"logo{ext}"
            if f.is_file():
                return f"data:{mt};base64," + base64.b64encode(f.read_bytes()).decode()
    return None


def logo_html(css_class: str = "site-logo") -> str:
    uri = _logo_data_uri()
    inner = (f'<img src="https://aulibrary.alliance.edu.in/web/sites/default/files/aulogonaac.png" alt="Alliance University logo">' if uri
             else '<div class="logo-mono">AU<small></small></div>')
    return f'<div class="{css_class}">{inner}</div>'


def site_header(active: str) -> None:
    """Fixed, full-width website header with navigation."""
    website = _secret("website_url", "https://www.alliance.edu.in")
    on = lambda key: ' class="active"' if key == active else ""
    st.markdown(
        f'<div class="site-header"><div class="site-brand">{logo_html()}'
        f'<div class="site-name"><b>Alliance University Central Library</b><span>Usage Statistics Portal</span></div></div>'
        f'<div class="site-nav"><a href="./" target="_self"{on("dashboard")}>Dashboard</a>'
        f'<a href="admin" target="_self"{on("admin")}>Admin</a>'
        f'<a href="{website}" target="_blank" rel="noopener">University website</a></div></div>',
        unsafe_allow_html=True,
    )


def hero_html(eyebrow: str, title: str, sub: str, pills=(), admin: bool = False) -> str:
    pills_html = "".join(f'<span class="pill">{html.escape(str(p))}</span>' for p in pills)
    cls = "hero admin" if admin else "hero"
    return (f'<div class="{cls}"><div class="hero-text"><div class="eyebrow">{eyebrow}</div>'
            f'<div class="title">{title}</div><p class="sub">{sub}</p>{pills_html}</div></div>')


def sidebar_title(text: str, admin: bool = False) -> None:
    badge = '<div class="admin-badge">Admin console</div>' if admin else ""
    st.sidebar.markdown(f'<div class="side-title">{text}</div>{badge}', unsafe_allow_html=True)


STRETCH = {"width": "stretch"} if _NEW_WIDTH_API else {"use_container_width": True}


# =====================================================================
# 3. FILE CLASSIFICATION, PARSING & PERIOD HELPERS
# =====================================================================
# Header spellings accepted for the filter columns (compared without case, spaces or punctuation)
COLUMN_ALIASES = {
    "School_Name": ("schoolname", "school", "schoolinstitute", "institute", "institutename"),
    "Patron_Category": ("patroncategory", "patrontype", "patroncategorytype"),
    "Gender": ("gender", "sex"),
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


def classify_and_parse(uploaded_files) -> dict:
    footfall_list, trans_list, usage_list, student_list, unrecognized = [], [], [], [], []

    for f in uploaded_files:
        raw = f.getvalue()
        fname = f.name
        try:
            xl = pd.ExcelFile(BytesIO(raw))
        except Exception:
            unrecognized.append(f"{fname} -> (unreadable file)")
            continue

        for sheet in xl.sheet_names:
            df = xl.parse(sheet)
            df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")]
            df.columns = [c.strip() for c in df.columns.astype(str)]
            df = normalise_columns(df)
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

            elif {"School_Name", "Degree", "Membership Status", "Face Registration Status"}.issubset(cols):
                student_list.append(df)

            elif cols in ({"Library_no"}, {"Face Registration"}):
                continue
            else:
                unrecognized.append(f"{fname} -> {sheet}")

    def cat(lst):
        if not lst:
            return pd.DataFrame()
        out = pd.concat(lst, ignore_index=True)
        for col in COLUMN_ALIASES:  # sheets that lack the column
            if col in out.columns:
                out[col] = out[col].fillna("Not specified")
        return out

    return {
        "footfall": cat(footfall_list),
        "transactions": cat(trans_list),
        "total_usage": cat(usage_list),
        "students": cat(student_list),
        "unrecognized": unrecognized,
    }


def add_cycle_columns(df: pd.DataFrame, date_col: str = "Date") -> pd.DataFrame:
    out = df.dropna(subset=[date_col]).copy()
    out["Calendar_Year"] = out[date_col].dt.year.astype(str)
    fy_start = out[date_col].dt.year.where(out[date_col].dt.month >= 4, out[date_col].dt.year - 1)  # Apr–Mar
    out["Financial_Year"] = fy_start.astype(str) + "-" + ((fy_start + 1) % 100).astype(str).str.zfill(2)
    ay_start = out[date_col].dt.year.where(out[date_col].dt.month >= 7, out[date_col].dt.year - 1)  # Jul–Jun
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
    """{'Q1 (Jul–Sep)': ['Jul', 'Aug', 'Sep'], ...} in the order of the chosen year type."""
    months = month_order_labels(cycle)
    return {f"Q{i + 1} ({months[i * 3]}–{months[i * 3 + 2]})": months[i * 3:i * 3 + 3] for i in range(4)}


def filter_time(df: pd.DataFrame, cycle_col: str, years: list, months: list) -> pd.DataFrame:
    if df.empty:
        return df
    if years:
        df = df[df[cycle_col].isin(years)]
    return df[df["MonthName"].isin(months)]


def filter_values(df: pd.DataFrame, column: str, selected: list) -> pd.DataFrame:
    if selected and column in df.columns:
        return df[df[column].isin(selected)]
    return df


def reset_filters() -> None:
    for k in list(st.session_state.keys()):
        if str(k).startswith("f_"):
            st.session_state[k] = []


def summarise_students(df: pd.DataFrame, by: str) -> pd.DataFrame:
    g = (
        df.groupby(by)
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
# 4. SERVER-SIDE DATA STORE  (admin writes, public dashboard reads)
# =====================================================================
DATA_DIR = Path(os.environ.get("LIBRARY_DATA_DIR", "library_data"))
DATA_DIR.mkdir(parents=True, exist_ok=True)
ALLOWED_EXT = (".xlsx", ".xls")
DATASETS = {
    "footfall": "Footfall",
    "transactions": "Circulation transactions",
    "total_usage": "Online & physical usage",
    "students": "Student list",
}
try:
    from zoneinfo import ZoneInfo
    IST = ZoneInfo("Asia/Kolkata")
except Exception:  # pragma: no cover
    IST = None


class DiskFile:
    """Adapter so locally stored files look like Streamlit uploads."""

    def __init__(self, path: Path):
        self.name = path.name
        self._path = path

    def getvalue(self) -> bytes:
        return self._path.read_bytes()


class MemFile:
    """Adapter for files downloaded into memory (Google Drive)."""

    def __init__(self, name: str, raw: bytes):
        self.name = name
        self._raw = raw

    def getvalue(self) -> bytes:
        return self._raw


# ---------- Google Drive configuration (Streamlit Secrets) ----------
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
    """Fresh read-only Drive client (clients are not thread-safe, so none is shared)."""
    from google.oauth2 import service_account
    from googleapiclient.discovery import build

    info = dict(st.secrets["gcp_service_account"])
    info["private_key"] = str(info.get("private_key", "")).replace("\\n", "\n")
    creds = service_account.Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/drive.readonly"]
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def _list_subfolders(svc, root_id: str) -> list:
    """Return [root_id] plus all nested subfolder IDs inside root_id."""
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


@st.cache_data(ttl=DRIVE_TTL, show_spinner="Checking Google Drive…")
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


def _drive_download(svc, item: dict) -> bytes:
    from googleapiclient.http import MediaIoBaseDownload

    if item["mimeType"] == MIME_GSHEET:  # native Google Sheet -> export as .xlsx
        req = svc.files().export_media(fileId=item["id"], mimeType=MIME_XLSX)
    else:
        req = svc.files().get_media(fileId=item["id"], supportsAllDrives=True)
    buf = BytesIO()
    downloader = MediaIoBaseDownload(buf, req, chunksize=8 * 1024 * 1024)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buf.getvalue()


@st.cache_data(show_spinner="Loading library data from Google Drive…")
def _load_drive(signature: tuple) -> dict:
    """signature = ((id, modifiedTime, name, mimeType), ...) — re-runs only when a file changes."""
    svc = _drive_service()
    files = []
    for fid, _mod, name, mime in signature:
        raw = _drive_download(svc, {"id": fid, "mimeType": mime})
        if not name.lower().endswith(ALLOWED_EXT):
            name += ".xlsx"  # exported Google Sheets
        files.append(MemFile(name, raw))
    return classify_and_parse(files)


# ---------- Local-disk fallback (used when Drive is not configured) ----------
def stored_files() -> list:
    return sorted(p for p in DATA_DIR.iterdir() if p.is_file() and p.suffix.lower() in ALLOWED_EXT)


def data_signature() -> tuple:
    return tuple((p.name, p.stat().st_mtime_ns, p.stat().st_size) for p in stored_files())


@st.cache_data(show_spinner="Loading library data…")
def _load(signature: tuple) -> dict:
    return classify_and_parse([DiskFile(DATA_DIR / name) for name, _, _ in signature])


# ---------- Unified access ----------
def _iso_ts(s: str) -> float:
    return datetime.fromisoformat(s.replace("Z", "+00:00")).timestamp()


def file_infos() -> list:
    """[{name, size, ts}] for whichever source is active."""
    if DATA_SOURCE == "gdrive":
        return [{"name": i["name"], "size": int(i.get("size") or 0), "ts": _iso_ts(i["modifiedTime"])}
                for i in _drive_list(GDRIVE_FOLDER_ID)]
    return [{"name": p.name, "size": p.stat().st_size, "ts": p.stat().st_mtime} for p in stored_files()]


def get_data():
    if DATA_SOURCE == "gdrive":
        try:
            items = _drive_list(GDRIVE_FOLDER_ID)
            st.session_state.pop("drive_error", None)
            if not items:
                return None
            sig = tuple((i["id"], i["modifiedTime"], i["name"], i["mimeType"]) for i in items)
            return _load_drive(sig)
        except Exception as e:  # network, permission, quota ...
            st.session_state["drive_error"] = f"{type(e).__name__}: {e}"
            return None
    sig = data_signature()
    return _load(sig) if sig else None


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
    """Aggregated, PII-free summary workbook."""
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
            if "Gender" in stu.columns:
                summarise_students(stu, "Gender").to_excel(writer, index=False, sheet_name="Student_Gender_Summary")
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
            return str(st.secrets["admin_password"])
    except Exception:
        pass
    return os.environ.get("ADMIN_PASSWORD", "")


# =====================================================================
# 6. PUBLIC DASHBOARD  (what everyone sees)
# =====================================================================
def dashboard_page():
    site_header("dashboard")
    data = get_data()
    if not data:
        st.markdown(
            hero_html("Alliance University", "Central Library Usage Statistics",
                      "Footfall, circulation, e-resource usage and membership at a glance."),
            unsafe_allow_html=True,
        )
        st.info("The dashboard is being updated. Please check back shortly.")
        st.sidebar.page_link(ADMIN_PAGE, label="Administrator login")
        return

    ff_df = add_cycle_columns(data["footfall"]) if not data["footfall"].empty else pd.DataFrame()
    tr_df = add_cycle_columns(data["transactions"]) if not data["transactions"].empty else pd.DataFrame()
    us_df = add_cycle_columns(data["total_usage"]) if not data["total_usage"].empty else pd.DataFrame()
    st_df = data["students"].copy()

    sidebar_title("Filters")
    cycle = st.sidebar.selectbox("Year type", list(CYCLES))
    cycle_col = CYCLES[cycle][0]
    cycle_name = cycle.split(" (")[0]

    available_years = sorted(set().union(*[set(d[cycle_col]) for d in (ff_df, tr_df, us_df) if not d.empty]))
    selected_years = st.sidebar.multiselect(cycle_name, available_years, placeholder="All years", key=f"f_year_{cycle_col}")

    quarters = quarter_map(cycle)
    selected_quarters = st.sidebar.multiselect("Quarter", list(quarters), placeholder="All quarters", key=f"f_quarter_{cycle_col}")
    month_options = [m for q, ms in quarters.items() if not selected_quarters or q in selected_quarters for m in ms]
    month_key = f"f_month_{cycle_col}"
    if month_key in st.session_state:  # drop months that fall outside the chosen quarters
        st.session_state[month_key] = [m for m in st.session_state[month_key] if m in month_options]
    selected_months = st.sidebar.multiselect("Month", month_options, placeholder="All months", key=month_key)
    months = [m for m in month_options if not selected_months or m in selected_months]

    ff_df, tr_df, us_df = (filter_time(d, cycle_col, selected_years, months) for d in (ff_df, tr_df, us_df))

    # School / patron type / gender: shown only when at least one sheet has the column
    frames = {"footfall": ff_df, "transactions": tr_df, "total_usage": us_df, "students": st_df}
    picks, not_applied = {}, []
    for column, label, key in [("School_Name", "School / Institute", "f_school"),
                               ("Patron_Category", "Patron type", "f_patron"),
                               ("Gender", "Gender", "f_gender")]:
        options = sorted(set().union(*[set(data[k][column].dropna().astype(str)) for k in DATASETS if column in data[k].columns]))
        if not options:
            continue
        picks[column] = st.sidebar.multiselect(label, options, placeholder="All", key=key)
        if picks[column]:
            missing = [DATASETS[k] for k in DATASETS if not data[k].empty and column not in data[k].columns]
            if missing:
                not_applied.append(f"**{label}** does not apply to: {', '.join(missing)}")
            frames = {k: filter_values(d, column, picks[column]) for k, d in frames.items()}
    ff_df, tr_df, us_df, st_df = (frames[k] for k in DATASETS)

    st.sidebar.button("Reset filters", on_click=reset_filters, **STRETCH)
    time_filtered = bool(selected_years or selected_quarters or selected_months)
    if time_filtered and not st_df.empty:
        not_applied.append("**Year, quarter and month** do not apply to: Student list (no dates)")

    st.sidebar.divider()
    st.sidebar.caption(f"Data last updated: {last_updated_text()}")
    st.sidebar.page_link(ADMIN_PAGE, label="Administrator login")

    def summary(values, all_text, noun):
        if not values:
            return all_text
        return ", ".join(values) if len(values) <= 2 else f"{len(values)} {noun} selected"

    pills = [cycle_name, summary(selected_years, "All years", "years")]
    if selected_quarters:
        pills.append(summary(selected_quarters, "", "quarters"))
    if selected_months:
        pills.append(summary(selected_months, "", "months"))
    for column, noun in [("School_Name", "schools"), ("Patron_Category", "patron types"), ("Gender", "genders")]:
        if picks.get(column):
            pills.append(summary(picks[column], "", noun))

    st.markdown(
        hero_html("Alliance University", "Central Library Usage Statistics",
                  "Footfall, circulation, e-resource usage and membership at a glance.", pills=pills),
        unsafe_allow_html=True,
    )
    if not_applied:
        st.caption(" · ".join(not_applied))

    kpi_row(
        [
            ("Total footfall", n(ff_df["Footfall"].sum()) if not ff_df.empty else "—", "Library visits recorded", BLUE),
            ("Circulation", n(tr_df["TOTAL"].sum()) if not tr_df.empty else "—", "Issues + returns + renewals", TEAL),
            ("Online & physical usage", n(us_df["Total_Usage"].sum()) if not us_df.empty else "—", "Resource interactions", GOLD),
            (
                "Enrolled students",
                n(len(st_df)) if not st_df.empty else "—",
                f"{(st_df['Membership Status'] == 'Member').mean() * 100:.1f}% are library members" if not st_df.empty else "",
                PURPLE,
            ),
        ]
    )
    st.write("")

    tab_ov, tab_ff, tab_tr, tab_us, tab_st = st.tabs(
        ["Overview", "Footfall", "Circulation", "Online vs. Physical Usage", "Membership & Face Reg"]
    )

    # =====================================================================
    # TAB 0 — OVERVIEW
    # =====================================================================
    with tab_ov:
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
        if not st_df.empty:
            face = (st_df["Face Registration Status"] == "Registered").mean() * 100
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
                st.info("Upload Footfall and Transaction workbooks to compare visits with borrowing.")
            else:
                fig = make_subplots(specs=[[{"secondary_y": True}]])
                if not ff_df.empty:
                    m_ff = ff_df.groupby("MonthName")["Footfall"].sum().reindex(months, fill_value=0)
                    fig.add_bar(x=months, y=m_ff.values, name="Footfall", marker_color=BLUE, opacity=0.9,
                                hovertemplate="<b>%{x}</b><br>Footfall: %{y:,.0f}<extra></extra>")
                if not tr_df.empty:
                    m_tr = tr_df.groupby("MonthName")["TOTAL"].sum().reindex(months, fill_value=0)
                    fig.add_trace(
                        go.Scatter(x=months, y=m_tr.values, name="Circulation", mode="lines+markers",
                                   line=dict(color=GOLD, width=3), marker=dict(size=8, line=dict(color="white", width=1.5)),
                                   hovertemplate="<b>%{x}</b><br>Circulation: %{y:,.0f}<extra></extra>"),
                        secondary_y=True,
                    )
                style_fig(fig, 380)
                fig.update_yaxes(title_text="Footfall", secondary_y=False, rangemode="tozero")
                fig.update_yaxes(title_text="Circulation", secondary_y=True, showgrid=False, rangemode="tozero")
                show_chart(fig, "ov_visits_vs_borrowing")

        section_header(f"{cycle_name}-on-{cycle_name.split()[0]} comparison")
        ps = period_summary(ff_df, tr_df, us_df, cycle_col)
        if ps.empty:
            st.info("No data available for period comparison.")
        else:
            base_cols = [c for c in ["Footfall", "Circulation", "Total Usage"] if c in ps.columns]
            if len(ps) > 1:
                cols = st.columns(len(base_cols))
                for col, metric, colr in zip(cols, base_cols, [BLUE, TEAL, GOLD]):
                    with col:
                        with st.container(border=True):
                            panel_header(metric, "By period")
                            column_chart(ps.index.tolist(), ps[metric].fillna(0).tolist(), f"ov_period_{metric}",
                                         height=260, highlight_peak=False, color=colr)
            cfg = {c: st.column_config.NumberColumn(c, format="%d") for c in base_cols}
            cfg.update({f"{c} YoY %": st.column_config.NumberColumn(f"{c} YoY %", format="%+.1f%%") for c in base_cols})
            show_df(ps, column_config=cfg)

    # =====================================================================
    # TAB 1 — FOOTFALL
    # =====================================================================
    with tab_ff:
        if ff_df.empty:
            empty_state(data["footfall"], "Upload Footfall_YYYY.xlsx to view footfall statistics.", "footfall")
        else:
            total_visits = ff_df["Footfall"].sum()
            active_days = ff_df["Date"].dt.date.nunique()
            kpi_row(
                [
                    ("Total visits", n(total_visits), "All entries in selection", BLUE),
                    ("Unique visitors", n(ff_df["Card_Number"].nunique()) if "Card_Number" in ff_df.columns else "—", "Distinct card numbers", TEAL),
                    ("Active days", n(active_days), "Days with at least one visit", GOLD),
                    ("Avg. visits / active day", n(total_visits / active_days) if active_days else "—", "Daily average", PURPLE),
                ]
            )
            st.write("")

            m_ff = ff_df.groupby("MonthName")["Footfall"].sum().reindex(months, fill_value=0)
            col_a, col_b = st.columns([3, 2])
            with col_a:
                with st.container(border=True):
                    panel_header(f"Monthly footfall — {cycle_name}", "Peak month highlighted in gold")
                    column_chart(months, m_ff.values, "ff_monthly")
            with col_b:
                with st.container(border=True):
                    if "Library_Location" in ff_df.columns:
                        panel_header("Footfall by location / floor", "Share of total visits")
                        loc = ff_df.groupby("Library_Location")["Footfall"].sum().sort_values(ascending=False)
                        donut_chart(loc.index, loc.values, "ff_location", center_text=f"{n(loc.sum())}<br><span style='font-size:11px;color:#64748B'>visits</span>")
                    elif "Patron_Category" in ff_df.columns:
                        panel_header("Footfall by patron category", "Share of total visits")
                        pc = ff_df.groupby("Patron_Category")["Footfall"].sum().sort_values(ascending=False)
                        donut_chart(pc.index, pc.values, "ff_patron_donut", center_text=n(pc.sum()))
                    else:
                        st.info("Location / patron columns not found in the footfall data.")

            with st.container(border=True):
                panel_header("Daily footfall trend", "Daily visits with 7-day rolling average")
                daily = ff_df.groupby(ff_df["Date"].dt.normalize())["Footfall"].sum().sort_index()
                daily = daily.asfreq("D", fill_value=0)
                cal = add_cycle_columns(pd.DataFrame({"Date": daily.index}))
                keep = cal["MonthName"].isin(months)
                if selected_years:
                    keep &= cal[cycle_col].isin(selected_years)
                keep = keep.to_numpy()
                daily = daily.where(keep)  # filtered-out days stay blank, not zero
                fig = go.Figure()
                fig.add_bar(x=daily.index, y=daily.values, name="Daily visits", marker_color="#BFD5EE",
                            hovertemplate="%{x|%d %b %Y}<br>%{y:,.0f} visits<extra></extra>")
                fig.add_trace(go.Scatter(x=daily.index, y=daily.rolling(7, min_periods=1).mean().where(keep), name="7-day average",
                                         mode="lines", line=dict(color=NAVY, width=2.6),
                                         hovertemplate="%{x|%d %b %Y}<br>Avg: %{y:,.0f}<extra></extra>"))
                style_fig(fig, 340)
                fig.update_xaxes(rangeslider=dict(visible=True, thickness=0.06))
                show_chart(fig, "ff_daily")

            col_c, col_d = st.columns(2)
            with col_c:
                with st.container(border=True):
                    panel_header("Footfall by school", "Top 15 schools / institutes")
                    hbar_chart(ff_df.groupby("School_Name")["Footfall"].sum(), "ff_school", color=BLUE)
            with col_d:
                with st.container(border=True):
                    if "Patron_Category" in ff_df.columns:
                        panel_header("Footfall by patron category")
                        hbar_chart(ff_df.groupby("Patron_Category")["Footfall"].sum(), "ff_patron", color=TEAL)
                    else:
                        st.info("Patron_Category column not found in the footfall data.")

            if "Gender" in ff_df.columns:
                with st.container(border=True):
                    panel_header("Footfall by gender", "Share of total visits")
                    g = ff_df.groupby("Gender")["Footfall"].sum().sort_values(ascending=False)
                    donut_chart(g.index, g.values, "ff_gender", center_text=n(g.sum()))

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
                        colorscale=[[0, "#EEF3FA"], [0.5, BLUE], [1, NAVY]], xgap=3, ygap=3,
                        hovertemplate="%{y}, %{x}<br>%{z:,.0f} visits<extra></extra>",
                        colorbar=dict(title="Visits", thickness=12),
                    )
                )
                style_fig(fig, 320, legend=False)
                fig.update_yaxes(autorange="reversed", showgrid=False)
                show_chart(fig, "ff_heatmap")

    # =====================================================================
    # TAB 2 — CIRCULATION
    # =====================================================================
    with tab_tr:
        if tr_df.empty:
            empty_state(data["transactions"], "Upload Transaction_YYYY.xlsx to view circulation statistics.", "circulation")
        else:
            co, ci, re_, tot = (tr_df[c].sum() for c in ["Checkout", "Checkin", "Renewal", "TOTAL"])
            kpi_row(
                [
                    ("Check-outs (issues)", n(co), "Books issued", BLUE),
                    ("Check-ins (returns)", n(ci), "Books returned", TEAL),
                    ("Renewals", n(re_), f"{re_ / co * 100:.1f}% of issues" if co else "", GOLD),
                    ("Total circulation", n(tot), "All transactions", PURPLE),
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
                                    hovertemplate=f"<b>%{{x}}</b><br>{c}: %{{y:,.0f}}<extra></extra>")
                    style_fig(fig, 360)
                    fig.update_layout(barmode="group", bargap=0.22, bargroupgap=0.06)
                    show_chart(fig, "tr_monthly")
            with col_b:
                with st.container(border=True):
                    panel_header("Transaction mix", "Share of each transaction type")
                    donut_chart(["Checkout", "Checkin", "Renewal"], [co, ci, re_], "tr_mix",
                                center_text=f"{n(tot)}<br><span style='font-size:11px;color:#64748B'>total</span>",
                                colors=[CIRC_COLORS[k] for k in ["Checkout", "Checkin", "Renewal"]], height=360)

            if "School_Name" in tr_df.columns:
                with st.container(border=True):
                    panel_header("Transactions by school", "Stacked by transaction type, sorted by total")
                    s_tr = tr_df.groupby("School_Name")[["Checkout", "Checkin", "Renewal"]].sum()
                    s_tr["Total"] = s_tr.sum(axis=1)
                    s_plot = s_tr.sort_values("Total", ascending=True).tail(15)
                    fig = go.Figure()
                    for c in ["Checkout", "Checkin", "Renewal"]:
                        fig.add_bar(y=s_plot.index.astype(str), x=s_plot[c], name=c, orientation="h", marker_color=CIRC_COLORS[c],
                                    hovertemplate=f"<b>%{{y}}</b><br>{c}: %{{x:,.0f}}<extra></extra>")
                    style_fig(fig, max(300, 36 * len(s_plot) + 80))
                    fig.update_layout(barmode="stack", bargap=0.25)
                    fig.update_xaxes(showgrid=True, gridcolor=GRID)
                    fig.update_yaxes(showgrid=False)
                    show_chart(fig, "tr_school")
                    with st.expander("View full table"):
                        show_df(s_tr.sort_values("Total", ascending=False))

            if "Patron_Category" in tr_df.columns:
                with st.container(border=True):
                    panel_header("Transactions by patron category")
                    p_tr = tr_df.groupby("Patron_Category")[["Checkout", "Checkin", "Renewal", "TOTAL"]].sum()
                    show_df(p_tr.sort_values("TOTAL", ascending=False))

            if "Gender" in tr_df.columns:
                with st.container(border=True):
                    panel_header("Transactions by gender")
                    g_tr = tr_df.groupby("Gender")[["Checkout", "Checkin", "Renewal", "TOTAL"]].sum()
                    show_df(g_tr.sort_values("TOTAL", ascending=False))

    # =====================================================================
    # TAB 3 — ONLINE VS PHYSICAL USAGE
    # =====================================================================
    with tab_us:
        if us_df.empty:
            empty_state(data["total_usage"], "Upload Total_Usage_YYYY.xlsx to view Online & Physical resource usage.", "usage")
        else:
            cat_totals = us_df.groupby("Usage Category")["Total_Usage"].sum()
            online, physical, combined = cat_totals.get("Online Usage", 0), cat_totals.get("Physical Usage", 0), us_df["Total_Usage"].sum()
            kpi_row(
                [
                    ("Online usage", n(online), f"{online / combined * 100:.1f}% of total" if combined else "", BLUE),
                    ("Physical usage", n(physical), f"{physical / combined * 100:.1f}% of total" if combined else "", GOLD),
                    ("Combined usage", n(combined), "All resource interactions", NAVY),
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
                        fig.add_bar(x=months, y=m_us[c], name=c, marker_color=ONLINE_PHYSICAL.get(c, SLATE),
                                    hovertemplate=f"<b>%{{x}}</b><br>{c}: %{{y:,.0f}}<extra></extra>")
                    style_fig(fig, 360)
                    fig.update_layout(barmode="group", bargap=0.22, bargroupgap=0.06)
                    show_chart(fig, "us_monthly")
            with col_b:
                with st.container(border=True):
                    panel_header("Online / physical split")
                    donut_chart(cat_totals.index, cat_totals.values, "us_split",
                                center_text=f"{n(combined)}<br><span style='font-size:11px;color:#64748B'>total</span>",
                                colors=[ONLINE_PHYSICAL.get(c, SLATE) for c in cat_totals.index], height=360)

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
                                marker_color=ONLINE_PHYSICAL.get(catg, SLATE),
                                text=sub["Total_Usage"], texttemplate="%{x:,.0f}", textposition="outside", cliponaxis=False,
                                hovertemplate="<b>%{y}</b><br>%{x:,.0f}<extra></extra>")
                style_fig(fig, max(300, 36 * len(top) + 80))
                fig.update_xaxes(showgrid=True, gridcolor=GRID, range=[0, float(top["Total_Usage"].max()) * 1.18])
                fig.update_yaxes(showgrid=False, categoryorder="array", categoryarray=top["Usage_Type"].astype(str).tolist())
                show_chart(fig, "us_services")
                with st.expander("View full table"):
                    show_df(srv, hide_index=True)

    # =====================================================================
    # TAB 4 — STUDENT MEMBERSHIP & FACE REGISTRATION
    # =====================================================================
    with tab_st:
        if st_df.empty:
            empty_state(data["students"], "Upload Total Student List.xlsx to view Membership and Face Registration adoption.", "student")
        else:
            total_stu = len(st_df)
            members = int((st_df["Membership Status"] == "Member").sum())
            face_reg = int((st_df["Face Registration Status"] == "Registered").sum())
            kpi_row(
                [
                    ("Total students", n(total_stu), "Enrolled in selection", NAVY),
                    ("Library members", n(members), f"{members / total_stu * 100:.1f}% of students", BLUE),
                    ("Face registered", n(face_reg), f"{face_reg / total_stu * 100:.1f}% of students", TEAL),
                    ("Not yet members", n(total_stu - members), "Outreach opportunity", CORAL),
                ]
            )
            st.write("")

            col_a, col_b = st.columns([2, 3])
            school_summary = summarise_students(st_df, "School_Name")
            with col_a:
                with st.container(border=True):
                    panel_header("Adoption funnel", "Enrolled → member → face-registered")
                    fig = go.Figure(
                        go.Funnel(
                            y=["Enrolled", "Library members", "Face registered"], x=[total_stu, members, face_reg],
                            marker=dict(color=[NAVY, BLUE, TEAL]), textinfo="value+percent initial",
                            hovertemplate="<b>%{y}</b><br>%{x:,.0f}<extra></extra>",
                        )
                    )
                    style_fig(fig, 360, legend=False)
                    show_chart(fig, "st_funnel")
            with col_b:
                with st.container(border=True):
                    panel_header("School-wise adoption rate", "Membership % and face registration %")
                    sp = school_summary.sort_values("Membership %", ascending=True)
                    fig = go.Figure()
                    fig.add_bar(y=sp["School_Name"].astype(str), x=sp["Membership %"], name="Membership %", orientation="h",
                                marker_color=BLUE, text=sp["Membership %"], texttemplate="%{x:.1f}%", textposition="outside",
                                cliponaxis=False, hovertemplate="<b>%{y}</b><br>Membership: %{x:.1f}%<extra></extra>")
                    fig.add_bar(y=sp["School_Name"].astype(str), x=sp["Face Reg %"], name="Face Reg %", orientation="h",
                                marker_color=TEAL, text=sp["Face Reg %"], texttemplate="%{x:.1f}%", textposition="outside",
                                cliponaxis=False, hovertemplate="<b>%{y}</b><br>Face reg: %{x:.1f}%<extra></extra>")
                    style_fig(fig, max(360, 52 * len(sp) + 80))
                    fig.update_layout(barmode="group", bargap=0.3, bargroupgap=0.05)
                    fig.update_xaxes(range=[0, 118], showgrid=True, gridcolor=GRID, ticksuffix="%")
                    fig.update_yaxes(showgrid=False)
                    show_chart(fig, "st_school_rates")

            pct_cfg = {
                "Total_Students": st.column_config.NumberColumn("Total students", format="%d"),
                "Members": st.column_config.NumberColumn("Members", format="%d"),
                "Face_Registered": st.column_config.NumberColumn("Face registered", format="%d"),
                "Membership %": st.column_config.ProgressColumn("Membership %", min_value=0, max_value=100, format="%.1f%%"),
                "Face Reg %": st.column_config.ProgressColumn("Face Reg %", min_value=0, max_value=100, format="%.1f%%"),
            }
            with st.container(border=True):
                panel_header("School-wise membership & face registration")
                show_df(school_summary, hide_index=True, column_config={**pct_cfg, "School_Name": "School"})

            if "Gender" in st_df.columns:
                with st.container(border=True):
                    panel_header("Breakdown by gender")
                    show_df(summarise_students(st_df, "Gender"), hide_index=True, column_config=pct_cfg)

            if "Degree" in st_df.columns:
                with st.container(border=True):
                    panel_header("Breakdown by degree level")
                    deg_summary = summarise_students(st_df, "Degree")
                    show_df(deg_summary, hide_index=True, column_config={**pct_cfg, "Degree": "Degree"})


# =====================================================================
# 7. ADMIN CONSOLE  (separate page: /admin)
# =====================================================================
def admin_login_view():
    sidebar_title("Administration", admin=True)
    st.sidebar.page_link(DASH_PAGE, label="← Back to public dashboard")
    st.markdown(
        hero_html("Restricted area", "Administrator sign-in",
                  "Upload data, manage files and download NAAC / annual reports.", admin=True),
        unsafe_allow_html=True,
    )
    _, mid, _ = st.columns([1, 1.3, 1])
    with mid:
        with st.container(border=True):
            panel_header("Sign in", "Enter the administrator password to continue.")
            with st.form("admin_login"):
                pwd = st.text_input("Admin password", type="password")
                ok = st.form_submit_button("Sign in", type="primary", **STRETCH)
            if ok:
                expected = get_admin_password()
                if pwd and expected and hmac.compare_digest(pwd.encode(), expected.encode()):
                    st.session_state["is_admin"] = True
                    st.rerun()
                else:
                    time.sleep(1)  # slow down guessing
                    st.error("Incorrect password.")
            if not get_admin_password():
                st.warning("No admin password is configured. Set `admin_password` in Secrets or the ADMIN_PASSWORD environment variable.")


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

    st.markdown(
        hero_html("Administrator", "Library Data Console",
                  ("Data is read from your Google Drive folder — check health and export aggregated reports. Changes appear on the public dashboard after the next refresh."
                   if DATA_SOURCE == "gdrive" else
                   "Upload annual workbooks, check data health and export aggregated reports. Changes go live on the public dashboard instantly."),
                  admin=True),
        unsafe_allow_html=True,
    )

    total_records = sum(len(data[k]) for k in DATASETS) if data else 0
    periods = set()
    if data:
        for k in ("footfall", "transactions", "total_usage"):
            if not data[k].empty:
                periods |= set(add_cycle_columns(data[k])["Academic_Year"].unique())
    kpi_row(
        [
            ("Files in library", n(len(files)), "In the Google Drive folder" if DATA_SOURCE == "gdrive" else "In the library data store", NAVY),
            ("Total records", n(total_records), "Across all datasets", BLUE),
            ("Academic years covered", n(len(periods)), ", ".join(sorted(periods)[-3:]) if periods else "No data yet", TEAL),
            ("Last updated", last_updated_text().split(",")[0], last_updated_text().split(", ")[-1] + " IST" if files else "", GOLD),
        ]
    )
    st.write("")

    t_up, t_health, t_exp = st.tabs(["Data source & files" if DATA_SOURCE == "gdrive" else "Upload & manage files", "Data health", "Reports & export"])

    # ---------------- Data source & files ----------------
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
                    panel_header("Google Drive connection", "The dashboard reads Excel files from one Drive folder and its subfolders")
                    st.markdown(
                        f"- **Status:** {'Connected' if ok else 'Problem — see error above'}\n"
                        f"- **Folder ID:** `{GDRIVE_FOLDER_ID}`\n"
                        f"- **Service account:** `{drive_service_email()}`\n"
                        f"- **Auto-refresh:** every {DRIVE_TTL // 60} min"
                    )
                    st.link_button("Open Drive folder", f"https://drive.google.com/drive/folders/{GDRIVE_FOLDER_ID}", **STRETCH)
                    if st.button("Refresh now", type="primary", **STRETCH):
                        st.cache_data.clear()
                        st.session_state["flash"] = "Data refreshed from Google Drive."
                        st.rerun()
                    st.caption("To update the dashboard, add or replace Excel files (.xlsx / .xls / Google Sheets) in aulibrary_dashboard or its subfolders. "
                               "Changes appear within the refresh interval, or immediately after “Refresh now”.")
                else:
                    panel_header("Upload workbooks", "Footfall, Transactions, Total Usage and Student List — any number of years. Files are auto-detected.")
                    with st.form("upload_form", clear_on_submit=True):
                        ups = st.file_uploader("Excel files (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True)
                        submit = st.form_submit_button("Save to library", type="primary", **STRETCH)
                    st.caption("Uploading a file with the same name replaces the existing one.")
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
                    st.info("Tip: connect Google Drive (see `secrets.toml.example`) so your data is stored permanently in your own Drive.")
        with c2:
            with st.container(border=True):
                panel_header("Files in library", "What the public dashboard is currently built from")
                files_table(files, data)
        if DATA_SOURCE == "local":
            st.caption(
                f"Storage location: `{DATA_DIR}`. On hosts with temporary disks (e.g. Streamlit Community Cloud) files are cleared "
                "when the app restarts — connect Google Drive to avoid losing data."
            )

    # ---------------- Data health ----------------
    with t_health:
        if not data:
            st.info("Upload files to see data health checks.")
        else:
            if data["unrecognized"]:
                st.warning("Skipped unrecognized sheets: " + ", ".join(data["unrecognized"]))
            with st.container(border=True):
                panel_header("Dataset summary", "Records, date coverage and rows with unreadable dates")
                show_df(data_health(data), hide_index=True)

            with st.container(border=True):
                panel_header("Records per month", "Look for gaps or sudden drops that suggest missing uploads")
                fig = go.Figure()
                for key, colr in [("footfall", BLUE), ("transactions", TEAL), ("total_usage", GOLD)]:
                    df = data[key]
                    if df.empty:
                        continue
                    s = df.dropna(subset=["Date"]).groupby(df["Date"].dt.to_period("M").astype(str)).size()
                    fig.add_trace(go.Scatter(x=s.index, y=s.values, name=DATASETS[key], mode="lines+markers",
                                             line=dict(color=colr, width=2.5),
                                             hovertemplate="%{x}<br>%{y:,} records<extra></extra>"))
                style_fig(fig, 340)
                show_chart(fig, "admin_coverage")

            optional = {"footfall": ["Library_Location", "Patron_Category", "Gender", "Card_Number"],
                        "transactions": ["School_Name", "Patron_Category", "Gender"],
                        "students": ["Gender"]}
            notes = []
            for key, cols in optional.items():
                if not data[key].empty:
                    missing = [c for c in cols if c not in data[key].columns]
                    if missing:
                        notes.append(f"**{DATASETS[key]}**: missing optional column(s) {', '.join(missing)} — related charts are hidden.")
            if notes:
                with st.container(border=True):
                    panel_header("Optional columns")
                    for t in notes:
                        st.markdown("- " + t)

    # ---------------- Reports & export ----------------
    with t_exp:
        if not data:
            st.info("Upload files to generate reports.")
        else:
            with st.container(border=True):
                panel_header("Aggregated NAAC / annual summary", "School- and category-level totals only. Patron names, card numbers, contact details, caste and suspension notes are never included.")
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
# 8. NAVIGATION  (public dashboard at "/", admin console at "/admin")
# =====================================================================
DASH_PAGE = st.Page(dashboard_page, title="Dashboard", default=True)
ADMIN_PAGE = st.Page(admin_page, title="Admin Console", url_path="admin")
try:
    pg = st.navigation([DASH_PAGE, ADMIN_PAGE], position="hidden")
except TypeError:  # older Streamlit: nav cannot be hidden
    pg = st.navigation([DASH_PAGE, ADMIN_PAGE])
pg.run()
