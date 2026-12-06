"""
Template for additional Streamlit apps sharing the same Google Drive folder:
- app_acquisition.py: Print / Book / Case Study Acquisition & Expenditure (₹)
- app_eresources.py: Database Usage & E-Resource Expenditure (₹)
"""
from io import BytesIO
import os
import re
import time
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# --- Shared Drive helpers (reuse your existing _secret, _folder_id, _drive_service, _drive_list, _drive_download) ---
def _clean_text(s: pd.Series) -> pd.Series:
    out = s.fillna("Not specified").astype(str).str.strip()
    return out.mask(out.str.lower().isin(["", "nan", "none", "-"]), "Not specified")


def parse_acquisition_files(files) -> pd.DataFrame:
    frames = []
    for f in files:
        xl = pd.ExcelFile(BytesIO(f.getvalue()))
        for sheet in xl.sheet_names:
            df = xl.parse(sheet)
            df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")]
            df.columns = [str(c).strip() for c in df.columns]
            cols_l = {re.sub(r"[^a-z0-9]", "", c.lower()): c for c in df.columns}
            # Match sheets that look like acquisition / procurement data
            if any(k in cols_l for k in ("expenditure", "amount", "cost", "price", "inr", "vendor", "supplier", "publisher")):
                for target, aliases in [
                    ("School", ("schoolname", "school", "department", "dept", "institute")),
                    ("Vendor_Publisher", ("vendor", "supplier", "publisher", "source")),
                    ("Item_Type", ("itemtype", "type", "casetype", "materialtype", "category")),
                    ("Title", ("title", "booktitle", "casename", "itemname")),
                ]:
                    src = next((cols_l[a] for a in aliases if a in cols_l), None)
                    if src and target not in df.columns:
                        df[target] = _clean_text(df[src])
                amt_src = next((cols_l[a] for a in ("expenditure", "amount", "totalamount", "cost", "price", "inr") if a in cols_l), None)
                qty_src = next((cols_l[a] for a in ("quantity", "qty", "count", "copies", "noofcases") if a in cols_l), None)
                df["Expenditure_INR"] = pd.to_numeric(df[amt_src], errors="coerce").fillna(0.0) if amt_src else 0.0
                df["Items_Count"] = pd.to_numeric(df[qty_src], errors="coerce").fillna(1.0) if qty_src else 1.0
                df["_Source_File"] = f.name
                df["_Source_Sheet"] = str(sheet)
                frames.append(df)
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def parse_eresource_files(files) -> pd.DataFrame:
    frames = []
    for f in files:
        xl = pd.ExcelFile(BytesIO(f.getvalue()))
        for sheet in xl.sheet_names:
            df = xl.parse(sheet)
            df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed:")]
            df.columns = [str(c).strip() for c in df.columns]
            cols_l = {re.sub(r"[^a-z0-9]", "", c.lower()): c for c in df.columns}
            # Match sheets that look like database usage / e-resource expenditure
            if any(k in cols_l for k in ("database", "eresource", "resource", "sessions", "downloads", "searches", "usage")):
                for target, aliases in [
                    ("Resource_Name", ("databasename", "database", "eresource", "resourcename", "resource", "platform")),
                    ("School", ("schoolname", "school", "department", "dept")),
                    ("Category", ("category", "resourcetype", "type", "subject")),
                ]:
                    src = next((cols_l[a] for a in aliases if a in cols_l), None)
                    if src and target not in df.columns:
                        df[target] = _clean_text(df[src])
                usg_src = next((cols_l[a] for a in ("totalusage", "usage", "sessions", "downloads", "searches", "hits") if a in cols_l), None)
                exp_src = next((cols_l[a] for a in ("expenditure", "amount", "cost", "subscriptioncost", "inr") if a in cols_l), None)
                lim_src = next((cols_l[a] for a in ("budgetlimit", "limit", "allocatedbudget", "budget") if a in cols_l), None)
                df["Usage_Count"] = pd.to_numeric(df[usg_src], errors="coerce").fillna(0.0) if usg_src else 0.0
                df["Expenditure_INR"] = pd.to_numeric(df[exp_src], errors="coerce").fillna(0.0) if exp_src else 0.0
                df["Budget_Limit_INR"] = pd.to_numeric(df[lim_src], errors="coerce").fillna(0.0) if lim_src else 0.0
                df["_Source_File"] = f.name
                df["_Source_Sheet"] = str(sheet)
                frames.append(df)
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
