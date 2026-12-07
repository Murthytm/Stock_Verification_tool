import io
import pandas as pd
import streamlit as st
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

st.set_page_config(page_title="Stock Verification - View & Admin", layout="wide")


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


@st.cache_data(ttl=3600, show_spinner="Loading Excel files from Google Drive...")
def fetch_drive_xlsx_files(folder_id: str, _cache_bust: int = 0) -> dict[str, bytes]:
    service = get_drive_service()
    query = (
        f"'{folder_id}' in parents and trashed = false and "
        "mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'"
    )
    results = (
        service.files()
        .list(q=query, fields="files(id, name, modifiedTime)", pageSize=100)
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


def run_reconciliation(
    df_acc: pd.DataFrame,
    acc_col: str,
    df_scan: pd.DataFrame,
    scan_col: str,
    df_chk: pd.DataFrame,
    chk_col: str | None,
    df_weed: pd.DataFrame,
    weed_col: str | None,
):
    acc_clean = df_acc.copy()
    acc_clean["_KEY"] = clean_id(acc_clean[acc_col])
    acc_clean = acc_clean[acc_clean["_KEY"] != ""].drop_duplicates(subset=["_KEY"])

    scanned_set = set(clean_id(df_scan[scan_col])) - {""}
    checked_set = set(clean_id(df_chk[chk_col])) - {""} if (not df_chk.empty and chk_col) else set()
    weeded_set = set(clean_id(df_weed[weed_col])) - {""} if (not df_weed.empty and weed_col) else set()

    def classify_book(key: str) -> str:
        is_scanned = key in scanned_set
        is_checked = key in checked_set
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

    acc_clean["Verification_Status"] = acc_clean["_KEY"].apply(classify_book)

    master_set = set(acc_clean["_KEY"])
    unregistered_ids = sorted(scanned_set - master_set)
    df_unreg = pd.DataFrame(
        {
            "Scanned_ID": unregistered_ids,
            "Verification_Status": "Unregistered Barcode (Not in Accession Register)",
        }
    )
    return acc_clean, df_unreg


# Session state defaults
if "cache_bust" not in st.session_state:
    st.session_state.cache_bust = 0
if "admin_authenticated" not in st.session_state:
    st.session_state.admin_authenticated = False
if "active_page" not in st.session_state:
    st.session_state.active_page = "View Page"
if "drive_config" not in st.session_state:
    st.session_state.drive_config = {
        "acc_file": None,
        "acc_col": None,
        "chk_file": None,
        "chk_col": None,
        "weed_file": None,
        "weed_col": None,
        "scan_file": None,
        "scan_col": None,
    }

# Load files from Google Drive
folder_id = st.secrets.get("GDRIVE_FOLDER_ID", "")
drive_files = {}
drive_error = None
if folder_id and "gcp_service_account" in st.secrets:
    try:
        drive_files = fetch_drive_xlsx_files(folder_id, _cache_bust=st.session_state.cache_bust)
    except Exception as exc:
        drive_error = str(exc)
else:
    drive_error = "Missing GDRIVE_FOLDER_ID or gcp_service_account in st.secrets."

file_options = ["-- None --"] + sorted(drive_files.keys())

# Top Page Switcher
col_nav1, col_nav2, _ = st.columns([1.2, 1.2, 4.6])
with col_nav1:
    if st.button("View Page", use_container_width=True):
        st.session_state.active_page = "View Page"
with col_nav2:
    if st.button("Admin Page", use_container_width=True):
        st.session_state.active_page = "Admin Page"

st.divider()

# ==========================================
# ADMIN PAGE (File Mapping & Cache Control)
# ==========================================
if st.session_state.active_page == "Admin Page":
    st.title("Admin Page — Stock Verification Configuration")

    if not st.session_state.admin_authenticated:
        passcode = st.text_input("Enter Admin Passcode", type="password")
        if st.button("Login as Admin"):
            expected = st.secrets.get("ADMIN_PASSCODE", "")
            if expected and passcode == expected:
                st.session_state.admin_authenticated = True
                st.rerun()
            else:
                st.error("Incorrect admin passcode.")
        st.stop()

    col_top1, col_top2 = st.columns([2, 1])
    with col_top1:
        st.success("Admin session active.")
    with col_top2:
        if st.button("Lock Admin Page"):
            st.session_state.admin_authenticated = False
            st.rerun()

    if drive_error:
        st.error(f"Google Drive connection issue: {drive_error}")
        st.stop()

    if st.button("Refresh Files from Google Drive"):
        fetch_drive_xlsx_files.clear()
        st.session_state.cache_bust += 1
        st.rerun()

    if not drive_files:
        st.warning("No .xlsx files found in the connected Google Drive folder.")
        st.stop()

    cfg = st.session_state.drive_config

    def idx_for(saved_name):
        return file_options.index(saved_name) if saved_name in file_options else 0

    c1, c2 = st.columns(2)
    with c1:
        acc_file = st.selectbox("1. e-Accession Register (.xlsx)", file_options, index=idx_for(cfg["acc_file"]))
        acc_df = bytes_to_df(drive_files[acc_file]) if acc_file != "-- None --" else pd.DataFrame()
        acc_cols = list(acc_df.columns) if not acc_df.empty else []
        acc_col = st.selectbox(
            "e-Accession ID Column",
            acc_cols,
            index=acc_cols.index(cfg["acc_col"]) if cfg["acc_col"] in acc_cols else 0,
        ) if acc_cols else None

        chk_file = st.selectbox("2. Checked-Out Books (.xlsx)", file_options, index=idx_for(cfg["chk_file"]))
        chk_df = bytes_to_df(drive_files[chk_file]) if chk_file != "-- None --" else pd.DataFrame()
        chk_cols = list(chk_df.columns) if not chk_df.empty else []
        chk_col = st.selectbox(
            "Checked-Out ID Column",
            chk_cols,
            index=chk_cols.index(cfg["chk_col"]) if cfg["chk_col"] in chk_cols else 0,
        ) if chk_cols else None

    with c2:
        weed_file = st.selectbox("3. Weed-Out Books (.xlsx)", file_options, index=idx_for(cfg["weed_file"]))
        weed_df = bytes_to_df(drive_files[weed_file]) if weed_file != "-- None --" else pd.DataFrame()
        weed_cols = list(weed_df.columns) if not weed_df.empty else []
        weed_col = st.selectbox(
            "Weed-Out ID Column",
            weed_cols,
            index=weed_cols.index(cfg["weed_col"]) if cfg["weed_col"] in weed_cols else 0,
        ) if weed_cols else None

        scan_file = st.selectbox("4. Physically Scanned Books (.xlsx)", file_options, index=idx_for(cfg["scan_file"]))
        scan_df = bytes_to_df(drive_files[scan_file]) if scan_file != "-- None --" else pd.DataFrame()
        scan_cols = list(scan_df.columns) if not scan_df.empty else []
        scan_col = st.selectbox(
            "Physical Scan ID Column",
            scan_cols,
            index=scan_cols.index(cfg["scan_col"]) if cfg["scan_col"] in scan_cols else 0,
        ) if scan_cols else None

    if st.button("Save Configuration & Open View Page", type="primary"):
        st.session_state.drive_config = {
            "acc_file": None if acc_file == "-- None --" else acc_file,
            "acc_col": acc_col,
            "chk_file": None if chk_file == "-- None --" else chk_file,
            "chk_col": chk_col,
            "weed_file": None if weed_file == "-- None --" else weed_file,
            "weed_col": weed_col,
            "scan_file": None if scan_file == "-- None --" else scan_file,
            "scan_col": scan_col,
        }
        st.session_state.active_page = "View Page"
        st.rerun()

# ==========================================
# VIEW PAGE (Results, Filters & Audit Export)
# ==========================================
else:
    st.title("View Page — Stock Verification & Missing Books")

    if drive_error:
        st.error(f"Google Drive connection issue: {drive_error}")
        st.stop()

    cfg = st.session_state.drive_config
    if not cfg["acc_file"] or not cfg["scan_file"] or not cfg["acc_col"] or not cfg["scan_col"]:
        st.info("Open the **Admin Page** and select the **e-Accession Register** and **Physically Scanned Books** files from Google Drive to run verification.")
        st.stop()

    if cfg["acc_file"] not in drive_files or cfg["scan_file"] not in drive_files:
        st.warning("One or more configured Google Drive files were renamed or removed. Refresh files on the **Admin Page**.")
        st.stop()

    df_acc = bytes_to_df(drive_files[cfg["acc_file"]])
    df_scan = bytes_to_df(drive_files[cfg["scan_file"]])
    df_chk = bytes_to_df(drive_files[cfg["chk_file"]]) if cfg["chk_file"] in drive_files else pd.DataFrame()
    df_weed = bytes_to_df(drive_files[cfg["weed_file"]]) if cfg["weed_file"] in drive_files else pd.DataFrame()

    reconciled_df, df_unreg = run_reconciliation(
        df_acc=df_acc,
        acc_col=cfg["acc_col"],
        df_scan=df_scan,
        scan_col=cfg["scan_col"],
        df_chk=df_chk,
        chk_col=cfg["chk_col"],
        df_weed=df_weed,
        weed_col=cfg["weed_col"],
    )

    total_books = len(reconciled_df)
    verified_cnt = (reconciled_df["Verification_Status"] == "Verified: Present on Shelf").sum()
    checked_cnt = (reconciled_df["Verification_Status"] == "Accounted: Checked Out").sum()
    weeded_cnt = (reconciled_df["Verification_Status"] == "Accounted: Weeded Out").sum()
    missing_cnt = (reconciled_df["Verification_Status"] == "Missing / Untraced").sum()
    anomaly_cnt = reconciled_df["Verification_Status"].str.startswith("Anomaly").sum()

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Total Accessioned", f"{total_books:,}")
    k2.metric("Verified on Shelf", f"{verified_cnt:,}")
    k3.metric("Checked Out", f"{checked_cnt:,}")
    k4.metric("Weeded Out", f"{weeded_cnt:,}")
    k5.metric("Missing / Untraced", f"{missing_cnt:,}")
    k6.metric("Anomalies / Unregistered", f"{anomaly_cnt + len(df_unreg):,}")

    status_filter = st.selectbox(
        "Filter by Verification Status",
        ["All"] + sorted(reconciled_df["Verification_Status"].unique().tolist()),
    )

    view_df = reconciled_df.drop(columns=["_KEY"])
    if status_filter != "All":
        view_df = view_df[view_df["Verification_Status"] == status_filter]

    st.dataframe(view_df, use_container_width=True, height=400)

    if not df_unreg.empty:
        with st.expander(f"Unregistered Scanned Barcodes ({len(df_unreg)})"):
            st.dataframe(df_unreg, use_container_width=True)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_df = (
            reconciled_df["Verification_Status"]
            .value_counts()
            .rename_axis("Status")
            .reset_index(name="Book_Count")
        )
        summary_df.to_excel(writer, sheet_name="Audit_Summary", index=False)
        reconciled_df[reconciled_df["Verification_Status"] == "Missing / Untraced"].drop(
            columns=["_KEY"]
        ).to_excel(writer, sheet_name="Missing_Books", index=False)
        reconciled_df[reconciled_df["Verification_Status"].str.startswith("Anomaly")].drop(
            columns=["_KEY"]
        ).to_excel(writer, sheet_name="Anomalies", index=False)
        if not df_unreg.empty:
            df_unreg.to_excel(writer, sheet_name="Unregistered_Scans", index=False)
        reconciled_df.drop(columns=["_KEY"]).to_excel(
            writer, sheet_name="Full_Reconciliation", index=False
        )

    st.download_button(
        label="Download Stock Verification Excel Report",
        data=output.getvalue(),
        file_name="Stock_Verification_Audit_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
