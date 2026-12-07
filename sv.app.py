import io
import pandas as pd
import streamlit as st
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

st.set_page_config(page_title="Cloud Stock Verification Tool", layout="wide")
st.title("Library Stock Verification & Missing Books Identifier")


def clean_id(series: pd.Series) -> pd.Series:
    return (
        series.fillna("")
        .astype(str)
        .str.replace(r"[\r\n]+", "", regex=True)
        .str.strip()
        .str.upper()
    )


def get_drive_service():
    creds = service_account.Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]),
        scopes=["https://www.googleapis.com/auth/drive.readonly"],
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


@st.cache_data(ttl=3600, show_spinner="Fetching Excel files from Google Drive...")
def fetch_drive_xlsx_files(folder_id: str, _cache_bust: int = 0) -> dict[str, bytes]:
    service = get_drive_service()
    query = (
        f"'{folder_id}' in parents and trashed = false and "
        "mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'"
    )
    results = (
        service.files()
        .list(q=query, fields="files(id, name, modifiedTime)", pageSize=50)
        .execute()
    )
    files_data = {}
    for item in results.get("files", []):
        request = service.files().get_media(fileId=item["id"])
        fh = io.BytesIO()
        downloader = MediaIoBaseDownload(fh, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        fh.seek(0)
        files_data[item["name"]] = fh.getvalue()
    return files_data


def bytes_to_df(raw_bytes: bytes) -> pd.DataFrame:
    return pd.read_excel(io.BytesIO(raw_bytes), dtype=str)


if "cache_bust" not in st.session_state:
    st.session_state.cache_bust = 0
if "admin_unlocked" not in st.session_state:
    st.session_state.admin_unlocked = False

with st.sidebar:
    st.header("Admin Data Refresh")
    passcode_input = st.text_input("Admin Passcode", type="password")
    if st.button("Unlock Admin Controls"):
        expected_code = st.secrets.get("ADMIN_PASSCODE", "")
        if expected_code and passcode_input == expected_code:
            st.session_state.admin_unlocked = True
            st.success("Admin access unlocked.")
        else:
            st.session_state.admin_unlocked = False
            st.error("Invalid passcode.")

    if st.session_state.admin_unlocked:
        if st.button("Refresh Drive Cache Now"):
            fetch_drive_xlsx_files.clear()
            st.session_state.cache_bust += 1
            st.rerun()

    st.header("1. Select Source Files")
    drive_files = {}
    folder_id = st.secrets.get("GDRIVE_FOLDER_ID", "")
    if folder_id and "gcp_service_account" in st.secrets:
        try:
            drive_files = fetch_drive_xlsx_files(
                folder_id, _cache_bust=st.session_state.cache_bust
            )
        except Exception as exc:
            st.warning(f"Google Drive read issue: {exc}")

    file_names = sorted(drive_files.keys())

    def pick_source(label: str, fallback_key: str):
        if file_names:
            choice = st.selectbox(label, options=["-- Upload Manually --"] + file_names, key=f"sel_{fallback_key}")
            if choice != "-- Upload Manually --":
                return bytes_to_df(drive_files[choice]), choice
        up = st.file_uploader(f"{label} (.xlsx)", type=["xlsx"], key=f"up_{fallback_key}")
        if up is not None:
            return pd.read_excel(up, dtype=str), up.name
        return pd.DataFrame(), None

    df_acc, acc_name = pick_source("e-Accession Register", "acc")
    df_chk, chk_name = pick_source("Checked-Out Books", "chk")
    df_weed, weed_name = pick_source("Weed-Out Books", "weed")
    df_scan, scan_name = pick_source("Physically Scanned Books", "scan")

if not df_acc.empty and not df_scan.empty:
    st.subheader("2. Map Accession Number / Barcode Columns")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        acc_col = st.selectbox("e-Accession ID Column", df_acc.columns)
    with c2:
        scan_col = st.selectbox("Physical Scan ID Column", df_scan.columns)
    with c3:
        chk_col = st.selectbox("Checked-Out ID Column", df_chk.columns) if not df_chk.empty else None
    with c4:
        weed_col = st.selectbox("Weed-Out ID Column", df_weed.columns) if not df_weed.empty else None

    df_acc_clean = df_acc.copy()
    df_acc_clean["_KEY"] = clean_id(df_acc_clean[acc_col])
    df_acc_clean = df_acc_clean[df_acc_clean["_KEY"] != ""].drop_duplicates(subset=["_KEY"])

    scanned_set = set(clean_id(df_scan[scan_col])) - {""}
    checked_out_set = set(clean_id(df_chk[chk_col])) - {""} if chk_col else set()
    weeded_set = set(clean_id(df_weed[weed_col])) - {""} if weed_col else set()

    def classify_book(key: str) -> str:
        is_scanned = key in scanned_set
        is_checked = key in checked_out_set
        is_weeded = key in weeded_set

        if is_scanned and is_weeded:
            return "Anomaly: Weeded Out but Found on Shelf"
        if is_scanned and is_checked:
            return "Anomaly: Checked Out but Found on Shelf"
        if is_scanned:
            return "Verified: Present on Shelf"
        if is_weeded:
            return "Accounted: Weeded Out"
        if is_checked:
            return "Accounted: Checked Out"
        return "Missing / Untraced"

    df_acc_clean["Verification_Status"] = df_acc_clean["_KEY"].apply(classify_book)

    master_set = set(df_acc_clean["_KEY"])
    unregistered_ids = sorted(scanned_set - master_set)
    df_unregistered = pd.DataFrame(
        {
            "Scanned_ID": unregistered_ids,
            "Verification_Status": "Unregistered Barcode (Not in Accession Register)",
        }
    )

    st.subheader("3. Stock Verification Summary")
    total_books = len(df_acc_clean)
    verified_cnt = (df_acc_clean["Verification_Status"] == "Verified: Present on Shelf").sum()
    checked_cnt = (df_acc_clean["Verification_Status"] == "Accounted: Checked Out").sum()
    weeded_cnt = (df_acc_clean["Verification_Status"] == "Accounted: Weeded Out").sum()
    missing_cnt = (df_acc_clean["Verification_Status"] == "Missing / Untraced").sum()
    anomaly_cnt = df_acc_clean["Verification_Status"].str.startswith("Anomaly").sum()

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Total Accessioned", f"{total_books:,}")
    k2.metric("Verified on Shelf", f"{verified_cnt:,}")
    k3.metric("Checked Out", f"{checked_cnt:,}")
    k4.metric("Weeded Out", f"{weeded_cnt:,}")
    k5.metric("Missing / Untraced", f"{missing_cnt:,}")
    k6.metric("Anomalies / Unregistered", f"{anomaly_cnt + len(df_unregistered):,}")

    st.subheader("4. Inspect & Export Audit Report")
    status_filter = st.selectbox(
        "Filter Status",
        ["All"] + sorted(df_acc_clean["Verification_Status"].unique().tolist()),
    )
    view_df = df_acc_clean.drop(columns=["_KEY"])
    if status_filter != "All":
        view_df = view_df[view_df["Verification_Status"] == status_filter]
    st.dataframe(view_df, use_container_width=True, height=380)

    if not df_unregistered.empty:
        with st.expander(f"Unregistered Scanned Barcodes ({len(df_unregistered)})"):
            st.dataframe(df_unregistered, use_container_width=True)

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        summary_df = (
            df_acc_clean["Verification_Status"]
            .value_counts()
            .rename_axis("Status")
            .reset_index(name="Book_Count")
        )
        summary_df.to_excel(writer, sheet_name="Audit_Summary", index=False)
        df_acc_clean[df_acc_clean["Verification_Status"] == "Missing / Untraced"].drop(
            columns=["_KEY"]
        ).to_excel(writer, sheet_name="Missing_Books", index=False)
        df_acc_clean[df_acc_clean["Verification_Status"].str.startswith("Anomaly")].drop(
            columns=["_KEY"]
        ).to_excel(writer, sheet_name="Anomalies", index=False)
        if not df_unregistered.empty:
            df_unregistered.to_excel(writer, sheet_name="Unregistered_Scans", index=False)
        df_acc_clean.drop(columns=["_KEY"]).to_excel(
            writer, sheet_name="Full_Reconciliation", index=False
        )

    st.download_button(
        label="Download Stock Verification Excel Report",
        data=buffer.getvalue(),
        file_name="Stock_Verification_Audit_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("Select or upload at least the **e-Accession Register** and **Physically Scanned Books** files to run reconciliation.")
