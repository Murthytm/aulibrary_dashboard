from io import BytesIO
import os
import re
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Alliance University Central Library — Usage Statistics",
    layout="wide",
)
st.title("Alliance University Central Library — Usage Statistics Dashboard")

# --- 1. Admin Login in Sidebar ---
st.sidebar.header("Admin Access")
if "is_admin" not in st.session_state:
    st.session_state["is_admin"] = False


def get_admin_password() -> str:
    try:
        if "admin_password" in st.secrets:
            return str(st.secrets["admin_password"])
    except Exception:
        pass
    return os.environ.get("ADMIN_PASSWORD", "")


if not st.session_state["is_admin"]:
    pwd = st.sidebar.text_input("Admin Password", type="password")
    if st.sidebar.button("Login as Admin"):
        expected = get_admin_password()
        if pwd and expected and pwd == expected:
            st.session_state["is_admin"] = True
            st.rerun()
        else:
            st.sidebar.error("Invalid password or admin_password not set in Secrets.")
else:
    st.sidebar.success("Admin logged in")
    if st.sidebar.button("Logout"):
        st.session_state["is_admin"] = False
        st.rerun()


# --- 2. Automatic File Classification & Multi-Year Merging ---
def classify_and_parse(uploaded_files) -> dict:
    footfall_list = []
    trans_list = []
    usage_list = []
    student_list = []
    unrecognized = []

    for f in uploaded_files:
        raw = f.getvalue()
        xl = pd.ExcelFile(BytesIO(raw))
        fname = f.name

        for sheet in xl.sheet_names:
            df = xl.parse(sheet)
            # Drop completely empty Unnamed columns
            df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")]
            cols = set(c.strip() for c in df.columns.astype(str))
            df.columns = [c.strip() for c in df.columns.astype(str)]
            df["_Source_File"] = fname
            df["_Source_Sheet"] = str(sheet)

            # Match Footfall schema
            if {"Date", "Footfall", "School_Name"}.issubset(cols):
                df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
                df["Footfall"] = pd.to_numeric(df["Footfall"], errors="coerce").fillna(0)
                if "Library_Location" in df.columns:
                    df["Library_Location"] = (
                        df["Library_Location"]
                        .astype(str)
                        .str.replace(r"^CL-", "", regex=True)
                        .str.strip()
                    )
                footfall_list.append(df)

            # Match Circulation Transaction schema
            elif {"Date", "Checkout", "Checkin", "Renewal"}.issubset(cols):
                df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
                for c in ["Checkout", "Checkin", "Renewal", "TOTAL"]:
                    if c in df.columns:
                        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
                if "TOTAL" not in df.columns:
                    df["TOTAL"] = df["Checkout"] + df["Checkin"] + df["Renewal"]
                trans_list.append(df)

            # Match Overall Usage (Online vs Physical) schema
            elif {"Date", "Usage_Type", "Total_Usage", "Usage Category"}.issubset(cols):
                df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
                df["Total_Usage"] = pd.to_numeric(df["Total_Usage"], errors="coerce").fillna(0)
                usage_list.append(df)

            # Match Student List main sheet
            elif {"School_Name", "Degree", "Membership Status", "Face Registration Status"}.issubset(cols):
                student_list.append(df)

            # Ignore helper ID-only sheets (Membership, Face Registration) if main sheet exists
            elif cols in ({"Library_no"}, {"Face Registration"}):
                continue
            else:
                unrecognized.append(f"{fname} -> {sheet}")

    return {
        "footfall": pd.concat(footfall_list, ignore_index=True) if footfall_list else pd.DataFrame(),
        "transactions": pd.concat(trans_list, ignore_index=True) if trans_list else pd.DataFrame(),
        "total_usage": pd.concat(usage_list, ignore_index=True) if usage_list else pd.DataFrame(),
        "students": pd.concat(student_list, ignore_index=True) if student_list else pd.DataFrame(),
        "unrecognized": unrecognized,
    }


def add_cycle_columns(df: pd.DataFrame, date_col: str = "Date") -> pd.DataFrame:
    out = df.dropna(subset=[date_col]).copy()
    out["Calendar_Year"] = out[date_col].dt.year.astype(str)
    # Financial Year: Apr (4) to Mar (3)
    fy_start = out[date_col].dt.year.where(out[date_col].dt.month >= 4, out[date_col].dt.year - 1)
    out["Financial_Year"] = fy_start.astype(str) + "-" + ((fy_start + 1) % 100).astype(str).str.zfill(2)
    # Academic Year: Jul (7) to Jun (6)
    ay_start = out[date_col].dt.year.where(out[date_col].dt.month >= 7, out[date_col].dt.year - 1)
    out["Academic_Year"] = ay_start.astype(str) + "-" + ((ay_start + 1) % 100).astype(str).str.zfill(2)
    out["MonthNum"] = out[date_col].dt.month
    out["MonthName"] = out[date_col].dt.strftime("%b")
    return out


def month_order_labels(cycle: str) -> list[str]:
    if cycle.startswith("Academic"):
        order = [7, 8, 9, 10, 11, 12, 1, 2, 3, 4, 5, 6]
    elif cycle.startswith("Financial"):
        order = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]
    else:
        order = list(range(1, 13))
    return [pd.Timestamp(2026, m, 1).strftime("%b") for m in order]


# --- 3. Admin Multi-File Uploader ---
if st.session_state["is_admin"]:
    st.sidebar.subheader("Upload Annual Excel Workbooks")
    uploads = st.sidebar.file_uploader(
        "Upload one or multiple .xlsx files (Footfall, Transactions, Usage, Student List)",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
    )
    if uploads:
        st.session_state["parsed_data"] = classify_and_parse(uploads)
        st.session_state["uploaded_names"] = [u.name for u in uploads]

data = st.session_state.get("parsed_data")
if not data:
    st.info(
        "No datasets loaded yet. Log in as Admin in the sidebar and upload your annual Excel sheets "
        "(Footfall, Transactions, Total Usage, and/or Total Student List)—the app automatically detects and merges yearly files."
    )
    st.stop()

if data["unrecognized"]:
    st.warning("Skipped unrecognized sheets: " + ", ".join(data["unrecognized"]))

# --- 4. Global Reporting Cycle & Year Filters ---
st.sidebar.header("Reporting Cycle & Filters")
cycle = st.sidebar.radio(
    "Reporting Cycle",
    ["Academic Year (Jul–Jun)", "Financial Year (Apr–Mar)", "Calendar Year (Jan–Dec)"],
)
cycle_col = (
    "Academic_Year"
    if cycle.startswith("Academic")
    else ("Financial_Year" if cycle.startswith("Financial") else "Calendar_Year")
)

ff_df = add_cycle_columns(data["footfall"]) if not data["footfall"].empty else pd.DataFrame()
tr_df = add_cycle_columns(data["transactions"]) if not data["transactions"].empty else pd.DataFrame()
us_df = add_cycle_columns(data["total_usage"]) if not data["total_usage"].empty else pd.DataFrame()
st_df = data["students"].copy()

available_periods = sorted(
    set(ff_df[cycle_col].unique() if not ff_df.empty else [])
    | set(tr_df[cycle_col].unique() if not tr_df.empty else [])
    | set(us_df[cycle_col].unique() if not us_df.empty else [])
)
selected_periods = st.sidebar.multiselect(f"Select {cycle.split(' (')[0]}", available_periods, default=available_periods)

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

# --- 5. Executive Overview KPIs ---
k1, k2, k3, k4 = st.columns(4)
k1.metric("Total Footfall", f"{int(ff_df['Footfall'].sum()):,}" if not ff_df.empty else "—")
k2.metric("Circulation Transactions", f"{int(tr_df['TOTAL'].sum()):,}" if not tr_df.empty else "—")
k3.metric("Online & Physical Usage", f"{int(us_df['Total_Usage'].sum()):,}" if not us_df.empty else "—")
k4.metric("Enrolled Students", f"{len(st_df):,}" if not st_df.empty else "—")

tab1, tab2, tab3, tab4 = st.tabs(
    ["Footfall Analytics", "Circulation Transactions", "Online vs. Physical Usage", "Student Membership & Face Reg"]
)
months = month_order_labels(cycle)

# --- TAB 1: FOOTFALL ---
with tab1:
    if ff_df.empty:
        st.info("Upload Footfall_YYYY.xlsx to view footfall statistics.")
    else:
        c1, c2, c3 = st.columns(3)
        c1.metric("Total Visits", f"{int(ff_df['Footfall'].sum()):,}")
        c2.metric("Unique Visitors (Card No)", f"{ff_df['Card_Number'].nunique():,}" if "Card_Number" in ff_df.columns else "—")
        c3.metric("Active Days", f"{ff_df['Date'].dt.date.nunique():,}")

        col_a, col_b = st.columns(2)
        with col_a:
            st.subheader(f"Monthly Footfall ({cycle})")
            m_ff = ff_df.groupby("MonthName")["Footfall"].sum().reindex(months, fill_value=0)
            st.bar_chart(m_ff)
        with col_b:
            st.subheader("Footfall by School")
            s_ff = ff_df.groupby("School_Name")["Footfall"].sum().sort_values(ascending=False)
            st.bar_chart(s_ff)

        col_c, col_d = st.columns(2)
        with col_c:
            st.subheader("Footfall by Library Location / Floor")
            if "Library_Location" in ff_df.columns:
                st.bar_chart(ff_df.groupby("Library_Location")["Footfall"].sum().sort_values(ascending=False))
        with col_d:
            st.subheader("Footfall by Patron Category")
            if "Patron_Category" in ff_df.columns:
                st.dataframe(
                    ff_df.groupby("Patron_Category")["Footfall"]
                    .sum()
                    .reset_index()
                    .sort_values("Footfall", ascending=False),
                    use_container_width=True,
                    hide_index=True,
                )

# --- TAB 2: TRANSACTIONS ---
with tab2:
    if tr_df.empty:
        st.info("Upload Transaction_YYYY.xlsx to view circulation statistics.")
    else:
        t1, t2, t3, t4 = st.columns(4)
        t1.metric("Check-outs (Issues)", f"{int(tr_df['Checkout'].sum()):,}")
        t2.metric("Check-ins (Returns)", f"{int(tr_df['Checkin'].sum()):,}")
        t3.metric("Renewals", f"{int(tr_df['Renewal'].sum()):,}")
        t4.metric("Total Circulation", f"{int(tr_df['TOTAL'].sum()):,}")

        col_a, col_b = st.columns(2)
        with col_a:
            st.subheader(f"Monthly Circulation Breakdown ({cycle})")
            m_tr = (
                tr_df.groupby("MonthName")[["Checkout", "Checkin", "Renewal"]]
                .sum()
                .reindex(months, fill_value=0)
            )
            st.bar_chart(m_tr)
        with col_b:
            st.subheader("Transactions by School")
            s_tr = tr_df.groupby("School_Name")[["Checkout", "Checkin", "Renewal"]].sum()
            s_tr["Total"] = s_tr.sum(axis=1)
            st.dataframe(s_tr.sort_values("Total", ascending=False), use_container_width=True)

        if "Patron_Category" in tr_df.columns:
            st.subheader("Transactions by Patron Category")
            p_tr = tr_df.groupby("Patron_Category")[["Checkout", "Checkin", "Renewal", "TOTAL"]].sum()
            st.dataframe(p_tr.sort_values("TOTAL", ascending=False), use_container_width=True)

# --- TAB 3: TOTAL USAGE (ONLINE VS PHYSICAL) ---
with tab3:
    if us_df.empty:
        st.info("Upload Total_Usage_YYYY.xlsx to view Online & Physical resource usage.")
    else:
        cat_totals = us_df.groupby("Usage Category")["Total_Usage"].sum()
        u1, u2, u3 = st.columns(3)
        u1.metric("Online Usage", f"{int(cat_totals.get('Online Usage', 0)):,}")
        u2.metric("Physical Usage", f"{int(cat_totals.get('Physical Usage', 0)):,}")
        u3.metric("Combined Total Usage", f"{int(us_df['Total_Usage'].sum()):,}")

        col_a, col_b = st.columns(2)
        with col_a:
            st.subheader(f"Monthly Online vs. Physical Usage ({cycle})")
            m_us = (
                us_df.pivot_table(index="MonthName", columns="Usage Category", values="Total_Usage", aggfunc="sum", fill_value=0)
                .reindex(months, fill_value=0)
            )
            st.bar_chart(m_us)
        with col_b:
            st.subheader("Usage by Service / Resource Type")
            srv = (
                us_df.groupby(["Usage Category", "Usage_Type"])["Total_Usage"]
                .sum()
                .reset_index()
                .sort_values("Total_Usage", ascending=False)
            )
            st.dataframe(srv, use_container_width=True, hide_index=True)

# --- TAB 4: STUDENT MEMBERSHIP & FACE REGISTRATION ---
with tab4:
    if st_df.empty:
        st.info("Upload Total Student List.xlsx to view Membership and Face Registration adoption.")
    else:
        total_stu = len(st_df)
        members = int((st_df["Membership Status"] == "Member").sum())
        face_reg = int((st_df["Face Registration Status"] == "Registered").sum())

        s1, s2, s3 = st.columns(3)
        s1.metric("Total Students", f"{total_stu:,}")
        s2.metric("Active Library Members", f"{members:,}", f"{(members / total_stu * 100):.1f}%" if total_stu else "0%")
        s3.metric("Face Registered", f"{face_reg:,}", f"{(face_reg / total_stu * 100):.1f}%" if total_stu else "0%")

        st.subheader("School-wise Library Membership & Face Registration")
        school_summary = (
            st_df.groupby("School_Name")
            .agg(
                Total_Students=("StudentName", "count"),
                Members=("Membership Status", lambda x: (x == "Member").sum()),
                Face_Registered=("Face Registration Status", lambda x: (x == "Registered").sum()),
            )
            .reset_index()
            .sort_values("Total_Students", ascending=False)
        )
        school_summary["Membership %"] = (school_summary["Members"] / school_summary["Total_Students"] * 100).round(1)
        school_summary["Face Reg %"] = (school_summary["Face_Registered"] / school_summary["Total_Students"] * 100).round(1)
        st.dataframe(school_summary, use_container_width=True, hide_index=True)

        if "Degree" in st_df.columns:
            st.subheader("Breakdown by Degree Level")
            deg_summary = (
                st_df.groupby("Degree")
                .agg(
                    Total_Students=("StudentName", "count"),
                    Members=("Membership Status", lambda x: (x == "Member").sum()),
                    Face_Registered=("Face Registration Status", lambda x: (x == "Registered").sum()),
                )
                .reset_index()
                .sort_values("Total_Students", ascending=False)
            )
            st.dataframe(deg_summary, use_container_width=True, hide_index=True)

# --- 6. Admin-Only Aggregated Summary Export (No PII) ---
if st.session_state["is_admin"]:
    st.divider()
    st.subheader("Admin Tools & Privacy Check")
    st.caption(
        "Patron names, card numbers, mobile numbers, emails, caste, and suspension notes are automatically excluded from all public views."
    )
    out_buf = BytesIO()
    with pd.ExcelWriter(out_buf, engine="openpyxl") as writer:
        if not ff_df.empty:
            ff_df.groupby([cycle_col, "School_Name", "Patron_Category"], dropna=False)["Footfall"].sum().reset_index().to_excel(
                writer, index=False, sheet_name="Footfall_Summary"
            )
        if not tr_df.empty:
            tr_df.groupby([cycle_col, "School_Name", "Patron_Category"], dropna=False)[["Checkout", "Checkin", "Renewal", "TOTAL"]].sum().reset_index().to_excel(
                writer, index=False, sheet_name="Transactions_Summary"
            )
        if not us_df.empty:
            us_df.groupby([cycle_col, "Usage Category", "Usage_Type"], dropna=False)["Total_Usage"].sum().reset_index().to_excel(
                writer, index=False, sheet_name="Usage_Summary"
            )
    st.download_button(
        "Download Aggregated NAAC/Annual Summary Workbook (.xlsx)",
        data=out_buf.getvalue(),
        file_name="Alliance_Library_Usage_Summary.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
