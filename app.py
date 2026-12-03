import io
import re
import pandas as pd
import streamlit as st
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

# 1. Read secrets
ADMIN_PASSWORD = st.secrets["admin_password"]
RAW_FOLDER = st.secrets["gdrive_folder_id"]
REFRESH_TTL = int(st.secrets.get("drive_refresh_minutes", 10)) * 60

# Extract folder ID whether a full URL or raw ID was pasted
match = re.search(r"/folders/([a-zA-Z0-9_-]+)", RAW_FOLDER)
FOLDER_ID = match.group(1) if match else RAW_FOLDER.strip()


@st.cache_resource
def get_drive_service():
    creds = service_account.Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]),
        scopes=["https://www.googleapis.com/auth/drive.readonly"],
    )
    return build("drive", "v3", credentials=creds)


@st.cache_data(ttl=REFRESH_TTL)
def load_drive_excels(folder_id: str) -> pd.DataFrame:
    service = get_drive_service()
    query = (
        f"'{folder_id}' in parents and trashed = false and ("
        "mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' or "
        "mimeType = 'application/vnd.ms-excel')"
    )
    results = service.files().list(q=query, fields="files(id, name, modifiedTime)").execute()
    files = results.get("files", [])

    frames = []
    for f in files:
        request = service.files().get_media(fileId=f["id"])
        buffer = io.BytesIO()
        downloader = MediaIoBaseDownload(buffer, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        buffer.seek(0)
        df = pd.read_excel(buffer)
        df["source_file"] = f["name"]
        frames.append(df)

    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
