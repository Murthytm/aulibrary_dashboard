"""
Alliance University Central Library — Usage Statistics Dashboard
Redesigned: modern theme, interactive Plotly charts, insight cards, YoY analysis.

Requires: streamlit>=1.36, plotly>=5.20, pandas, openpyxl
"""
from io import BytesIO
import hmac
import os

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
.block-container {{ padding-top: 1.2rem; padding-bottom: 3rem; max-width: 1560px; }}
/* ---------- Hide Streamlit chrome (menu, deploy, Manage app, footer, badges) ---------- */
#MainMenu, footer, header [data-testid="stToolbar"], [data-testid="stToolbar"],
[data-testid="stDecoration"], [data-testid="stStatusWidget"], [data-testid="stAppDeployButton"],
.stDeployButton, [data-testid="manage-app-button"], [class*="viewerBadge"], [class*="_profileContainer"],
[class*="StyledThemeBadge"], a[href*="streamlit.io/cloud"], iframe[title*="streamlit_badge"] {{
    display: none !important; visibility: hidden !important; height: 0 !important;
}}
/* keep header only as a transparent strip so the sidebar toggle still works */
[data-testid="stHeader"] {{ background: transparent !important; height: 2.2rem; }}

/* ---------- Hero banner ---------- */
.hero {{
    background: linear-gradient(120deg, {NAVY} 0%, #13407A 55%, {BLUE} 100%);
    border-radius: 18px; padding: 26px 32px; margin-bottom: 18px;
    position: relative; overflow: hidden; color: #fff;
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
.hero .title {{ font-size: 1.9rem; font-weight: 700; letter-spacing: -.01em; margin: 4px 0 2px; line-height: 1.2; }}
.hero .sub {{ color: #C9D8EC; font-size: .95rem; margin: 0 0 12px; }}
.pill {{
    display: inline-block; background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.25);
    color: #fff; padding: 4px 12px; border-radius: 999px; font-size: .78rem; font-weight: 500; margin-right: 8px;
}}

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

/* ---------- Sidebar brand ---------- */
.brand {{ padding: 4px 0 14px; border-bottom: 1px solid {GRID}; margin-bottom: 12px; }}
.brand .b1 {{ color: {NAVY}; font-weight: 700; font-size: 1.05rem; line-height: 1.25; }}
.brand .b2 {{ color: {SLATE}; font-size: .78rem; }}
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
PLOT_CONFIG = {"displaylogo": False, "modeBarButtonsToRemove": ["lasso2d", "select2d"]}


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
        st.info(upload_hint)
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


# =====================================================================
# 2. ADMIN LOGIN (sidebar)
# =====================================================================
st.sidebar.markdown(
    '<div class="brand"><div class="b1">Alliance University<br>Central Library</div>'
    '<div class="b2">Usage Statistics Dashboard</div></div>',
    unsafe_allow_html=True,
)

if "is_admin" not in st.session_state:
    st.session_state["is_admin"] = False


def get_admin_password() -> str:
    try:
        if "admin_password" in st.secrets:
            return str(st.secrets["admin_password"])
    except Exception:
        pass
    return os.environ.get("ADMIN_PASSWORD", "")


with st.sidebar.expander("Admin access", expanded=not st.session_state["is_admin"]):
    if not st.session_state["is_admin"]:
        pwd = st.text_input("Admin password", type="password")
        if st.button("Login as Admin", use_container_width=True):
            expected = get_admin_password()
            if pwd and expected and hmac.compare_digest(pwd.encode(), expected.encode()):
                st.session_state["is_admin"] = True
                st.rerun()
            else:
                st.error("Invalid password, or admin_password is not set in Secrets.")
    else:
        st.success("Admin logged in")
        if st.button("Logout", use_container_width=True):
            st.session_state["is_admin"] = False
            st.rerun()


# =====================================================================
# 3. FILE CLASSIFICATION, PARSING & PERIOD HELPERS
# =====================================================================
def classify_and_parse(uploaded_files) -> dict:
    footfall_list, trans_list, usage_list, student_list, unrecognized = [], [], [], [], []

    for f in uploaded_files:
        raw = f.getvalue()
        xl = pd.ExcelFile(BytesIO(raw))
        fname = f.name

        for sheet in xl.sheet_names:
            df = xl.parse(sheet)
            df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")]
            df.columns = [c.strip() for c in df.columns.astype(str)]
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
        return pd.concat(lst, ignore_index=True) if lst else pd.DataFrame()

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
# 4. ADMIN UPLOADER
# =====================================================================
if st.session_state["is_admin"]:
    st.sidebar.subheader("Upload data")
    uploads = st.sidebar.file_uploader(
        "Annual Excel workbooks (Footfall, Transactions, Usage, Student List)",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
    )
    if uploads:
        st.session_state["parsed_data"] = classify_and_parse(uploads)
        st.session_state["uploaded_names"] = [u.name for u in uploads]

data = st.session_state.get("parsed_data")

# ---------- Empty state ----------
if not data:
    st.markdown(
        """
<div class="hero">
  <div class="eyebrow">Alliance University</div>
  <div class="title">Central Library — Usage Statistics</div>
  <p class="sub">Footfall, circulation, e-resource usage and membership — in one place.</p>
</div>
""",
        unsafe_allow_html=True,
    )
    c1, c2, c3 = st.columns(3)
    c1.markdown(kpi_card("Step 1", "Log in", "Open <b>Admin access</b> in the sidebar", BLUE), unsafe_allow_html=True)
    c2.markdown(kpi_card("Step 2", "Upload", "Add annual .xlsx files — any number of years", TEAL), unsafe_allow_html=True)
    c3.markdown(kpi_card("Step 3", "Explore", "Files are auto-detected, merged and visualised", GOLD), unsafe_allow_html=True)
    st.stop()

if data["unrecognized"]:
    st.warning("Skipped unrecognized sheets: " + ", ".join(data["unrecognized"]))

# =====================================================================
# 5. FILTERS (sidebar)
# =====================================================================
st.sidebar.header("Reporting cycle & filters")
cycle = st.sidebar.radio(
    "Reporting cycle",
    ["Academic Year (Jul–Jun)", "Financial Year (Apr–Mar)", "Calendar Year (Jan–Dec)"],
)
cycle_col = "Academic_Year" if cycle.startswith("Academic") else ("Financial_Year" if cycle.startswith("Financial") else "Calendar_Year")
cycle_name = cycle.split(" (")[0]

ff_df = add_cycle_columns(data["footfall"]) if not data["footfall"].empty else pd.DataFrame()
tr_df = add_cycle_columns(data["transactions"]) if not data["transactions"].empty else pd.DataFrame()
us_df = add_cycle_columns(data["total_usage"]) if not data["total_usage"].empty else pd.DataFrame()
st_df = data["students"].copy()

available_periods = sorted(
    set(ff_df[cycle_col].unique() if not ff_df.empty else [])
    | set(tr_df[cycle_col].unique() if not tr_df.empty else [])
    | set(us_df[cycle_col].unique() if not us_df.empty else [])
)
selected_periods = st.sidebar.multiselect(f"Select {cycle_name}", available_periods, default=available_periods)

if selected_periods:
    if not ff_df.empty:
        ff_df = ff_df[ff_df[cycle_col].isin(selected_periods)]
    if not tr_df.empty:
        tr_df = tr_df[tr_df[cycle_col].isin(selected_periods)]
    if not us_df.empty:
        us_df = us_df[us_df[cycle_col].isin(selected_periods)]

all_schools = sorted(
    set(ff_df["School_Name"].dropna().unique() if "School_Name" in ff_df.columns else [])
    | set(tr_df["School_Name"].dropna().unique() if "School_Name" in tr_df.columns else [])
    | set(st_df["School_Name"].dropna().unique() if "School_Name" in st_df.columns else [])
)
selected_schools = st.sidebar.multiselect("Filter School / Institute", all_schools)
if selected_schools:
    if "School_Name" in ff_df.columns:
        ff_df = ff_df[ff_df["School_Name"].isin(selected_schools)]
    if "School_Name" in tr_df.columns:
        tr_df = tr_df[tr_df["School_Name"].isin(selected_schools)]
    if "School_Name" in st_df.columns:
        st_df = st_df[st_df["School_Name"].isin(selected_schools)]

if st.session_state.get("uploaded_names"):
    with st.sidebar.expander(f"Loaded files ({len(st.session_state['uploaded_names'])})"):
        for name in st.session_state["uploaded_names"]:
            st.caption(name)

months = month_order_labels(cycle)

# =====================================================================
# 6. HERO + KPI STRIP
# =====================================================================
if not selected_periods:
    period_label = "All periods"
elif len(selected_periods) <= 3:
    period_label = ", ".join(selected_periods)
else:
    period_label = f"{selected_periods[0]} → {selected_periods[-1]} ({len(selected_periods)} periods)"
school_label = "All schools" if not selected_schools else f"{len(selected_schools)} school(s) selected"

st.markdown(
    f"""
<div class="hero">
  <div class="eyebrow">Alliance University</div>
  <div class="title">Central Library — Usage Statistics</div>
  <p class="sub">Footfall, circulation, e-resource usage and membership at a glance.</p>
  <span class="pill">{cycle_name}</span><span class="pill">{period_label}</span><span class="pill">{school_label}</span>
</div>
""",
    unsafe_allow_html=True,
)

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
    # ---- Auto-generated insights ----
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

    # ---- Visits vs borrowing ----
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

    # ---- Period-over-period ----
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
            fig = go.Figure()
            fig.add_bar(x=daily.index, y=daily.values, name="Daily visits", marker_color="#BFD5EE",
                        hovertemplate="%{x|%d %b %Y}<br>%{y:,.0f} visits<extra></extra>")
            fig.add_trace(go.Scatter(x=daily.index, y=daily.rolling(7, min_periods=1).mean(), name="7-day average",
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

        if "Degree" in st_df.columns:
            with st.container(border=True):
                panel_header("Breakdown by degree level")
                deg_summary = summarise_students(st_df, "Degree")
                show_df(deg_summary, hide_index=True, column_config={**pct_cfg, "Degree": "Degree"})

# =====================================================================
# 7. ADMIN-ONLY AGGREGATED EXPORT (NO PII)
# =====================================================================
if st.session_state["is_admin"]:
    st.write("")
    with st.container(border=True):
        panel_header(
            "Admin tools & privacy check",
            "Patron names, card numbers, mobile numbers, emails, caste and suspension notes are excluded from all views and exports.",
        )

        def keys(df, extra):
            return [cycle_col] + [c for c in extra if c in df.columns]

        out_buf = BytesIO()
        with pd.ExcelWriter(out_buf, engine="openpyxl") as writer:
            if not ff_df.empty:
                ff_df.groupby(keys(ff_df, ["School_Name", "Patron_Category"]), dropna=False)["Footfall"].sum().reset_index().to_excel(
                    writer, index=False, sheet_name="Footfall_Summary")
            if not tr_df.empty:
                tr_df.groupby(keys(tr_df, ["School_Name", "Patron_Category"]), dropna=False)[["Checkout", "Checkin", "Renewal", "TOTAL"]].sum().reset_index().to_excel(
                    writer, index=False, sheet_name="Transactions_Summary")
            if not us_df.empty:
                us_df.groupby([cycle_col, "Usage Category", "Usage_Type"], dropna=False)["Total_Usage"].sum().reset_index().to_excel(
                    writer, index=False, sheet_name="Usage_Summary")
            if not st_df.empty:
                summarise_students(st_df, "School_Name").to_excel(writer, index=False, sheet_name="Student_Summary")

        st.download_button(
            "Download aggregated NAAC / annual summary workbook (.xlsx)",
            data=out_buf.getvalue(),
            file_name="Alliance_Library_Usage_Summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
