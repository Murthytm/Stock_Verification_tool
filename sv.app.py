import io
import re
import pandas as pd
import streamlit as st
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

st.set_page_config(
    page_title="Stock Verification Dashboard — Admin & View",
    layout="wide",
)

FOLDER_MIME = "application/vnd.google-apps.folder"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
GSHEET_MIME = "application/vnd.google-apps.spreadsheet"

DEFAULT_ACC_COL = "Accession Number - Total"
DEFAULT_CHK_COL = "Current Checke out Books"
DEFAULT_WEED_COL = "Weeded Out books"

SERIES_DISPLAY_MAP = {
    "A": 'SEROES "A"',
    "ASB": "ASB",
    "AC": "AAC",
    "LA": "ASOLA",
    "L": "ASL",
    "C": "SERIED C",
    "D": "DONATION",
}


def clean_id(series: pd.Series) -> pd.Series:
    return (
        series.fillna("")
        .astype(str)
        .str.replace(r"[\r\n]+", "", regex=True)
        .str.strip()
        .str.upper()
    )


def classify_series(key: str) -> str:
    """
    Maps accession numbers to:
      A -> SEROES "A"
      ASB -> ASB
      AC -> AAC
      LA -> ASOLA
      L -> ASL
      C -> SERIED C
      D -> DONATION
    Checks multi-letter prefixes before single-letter prefixes.
    """
    if not key:
        return "Unclassified"

    # Match leading letters (e.g., 'ASB-102' -> 'ASB', 'LA004' -> 'LA', 'A12' -> 'A')
    m = re.match(r"^([A-Z]+)", key)
    prefix = m.group(1) if m else ""

    # Ordered longest/most-specific first to avoid prefix collisions
    ordered_codes = ["ASB", "AC", "LA", "A", "L", "C", "D"]
    for code in ordered_codes:
        if prefix == code or prefix.startswith(code):
            return SERIES_DISPLAY_MAP[code]

    # Also check embedded tokens like '-D-' for donation codes
    if "-D-" in key or "DONATION" in key:
        return SERIES_DISPLAY_MAP["D"]

    return "Other / Numeric"


def resolve_col_index(cols: list[str], preferred_name: str, saved_name: str | None) -> int:
    if saved_name and saved_name in cols:
        return cols.index(saved_name)
    pref_norm = preferred_name.strip().lower()
    for idx, col in enumerate(cols):
        if str(col).strip().lower() == pref_norm:
            return idx
    return 0


def get_drive_service():
    creds = service_account.Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]),
        scopes=["https://www.googleapis.com/auth/drive.readonly"],
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


@st.cache_data(ttl=3600, show_spinner="Loading year folders from Google Drive...")
def list_year_folders(root_folder_id: str, _cache_bust: int = 0) -> dict[str, str]:
    service = get_drive_service()
    query = (
        f"'{root_folder_id}' in parents and trashed = false and "
        f"mimeType = '{FOLDER_MIME}'"
    )
    results = (
        service.files()
        .list(
            q=query,
            fields="files(id, name)",
            pageSize=100,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
    )
    folders = {item["name"]: item["id"] for item in results.get("files", [])}
    return dict(sorted(folders.items(), reverse=True))


@st.cache_data(ttl=3600, show_spinner="Loading spreadsheets for selected year...")
def fetch_year_xlsx_files(
    year_folder_id: str, _cache_bust: int = 0
) -> tuple[dict[str, bytes], list[str]]:
    service = get_drive_service()
    query = f"'{year_folder_id}' in parents and trashed = false"
    results = (
        service.files()
        .list(
            q=query,
            fields="files(id, name, mimeType, modifiedTime)",
            pageSize=100,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
    )

    files_data: dict[str, bytes] = {}
    other_items: list[str] = []

    for item in results.get("files", []):
        name = item["name"]
        mime = item.get("mimeType", "")
        fh = io.BytesIO()

        if mime == XLSX_MIME or name.lower().endswith(".xlsx"):
            request = service.files().get_media(fileId=item["id"], supportsAllDrives=True)
            downloader = MediaIoBaseDownload(fh, request)
            done = False
            while not done:
                _, done = downloader.next_chunk()
            fh.seek(0)
            files_data[name] = fh.getvalue()

        elif mime == GSHEET_MIME:
            request = service.files().export_media(fileId=item["id"], mimeType=XLSX_MIME)
            downloader = MediaIoBaseDownload(fh, request)
            done = False
            while not done:
                _, done = downloader.next_chunk()
            fh.seek(0)
            out_name = name if name.lower().endswith(".xlsx") else f"{name}.xlsx"
            files_data[out_name] = fh.getvalue()

        else:
            other_items.append(f"{name} ({mime})")

    return dict(sorted(files_data.items())), other_items


@st.cache_data(ttl=3600, show_spinner="Reading Excel sheet names...")
def get_sheet_names(raw_bytes: bytes) -> list[str]:
    with pd.ExcelFile(io.BytesIO(raw_bytes), engine="openpyxl") as xl:
        return xl.sheet_names


def load_xlsx_sheet(raw_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    return pd.read_excel(
        io.BytesIO(raw_bytes), sheet_name=sheet_name, dtype=str, engine="openpyxl"
    )


def auto_build_config(
    selected_year: str,
    year_files: dict[str, bytes],
    mode: str = "Select All",
    existing_cfg: dict | None = None,
) -> dict:
    names = list(year_files.keys())
    existing_cfg = existing_cfg or {}

    def match_file(keywords: list[str], fallback_idx: int) -> str | None:
        if not names:
            return None
        for name in names:
            low = name.lower()
            if any(k in low for k in keywords):
                return name
        return names[min(fallback_idx, len(names) - 1)]

    def sheet_and_col(fname: str | None, preferred_col: str, saved_sheet: str | None = None, saved_col: str | None = None):
        if not fname or fname not in year_files:
            return None, preferred_col
        sheets = get_sheet_names(year_files[fname])
        sname = saved_sheet if saved_sheet in sheets else (sheets[0] if sheets else None)
        if not sname:
            return None, preferred_col
        df = load_xlsx_sheet(year_files[fname], sname)
        cols = list(df.columns)
        if not cols:
            return sname, preferred_col
        c_idx = resolve_col_index(cols, preferred_col, saved_col)
        return sname, cols[c_idx]

    acc_f = (
        existing_cfg.get("acc_file")
        if existing_cfg.get("acc_file") in year_files
        else match_file(["accession", "master", "e-acc", "e_acc", "total"], 0)
    )
    chk_f = (
        existing_cfg.get("chk_file")
        if existing_cfg.get("chk_file") in year_files
        else match_file(["check", "issue", "circ"], 1)
    )
    weed_f = (
        existing_cfg.get("weed_file")
        if existing_cfg.get("weed_file") in year_files
        else match_file(["weed", "withdraw", "discard"], 2)
    )
    scan_f = (
        existing_cfg.get("scan_file")
        if existing_cfg.get("scan_file") in year_files
        else match_file(["scan", "physical", "stock", "verify", "audit"], 3 if len(names) > 3 else 0)
    )

    acc_s, acc_c = sheet_and_col(acc_f, DEFAULT_ACC_COL, existing_cfg.get("acc_sheet"), existing_cfg.get("acc_col"))
    chk_s, chk_c = sheet_and_col(chk_f, DEFAULT_CHK_COL, existing_cfg.get("chk_sheet"), existing_cfg.get("chk_col"))
    weed_s, weed_c = sheet_and_col(weed_f, DEFAULT_WEED_COL, existing_cfg.get("weed_sheet"), existing_cfg.get("weed_col"))
    scan_s, scan_c = sheet_and_col(scan_f, DEFAULT_ACC_COL, existing_cfg.get("scan_sheet"), existing_cfg.get("scan_col"))

    return {
        "selection_mode": mode,
        "year_name": selected_year,
        "acc_file": acc_f,
        "acc_sheet": acc_s,
        "acc_col": acc_c,
        "chk_file": chk_f,
        "chk_sheet": chk_s,
        "chk_col": chk_c,
        "weed_file": weed_f,
        "weed_sheet": weed_s,
        "weed_col": weed_c,
        "scan_file": scan_f,
        "scan_sheet": scan_s,
        "scan_col": scan_c,
    }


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
    acc_clean["Series"] = acc_clean["_KEY"].apply(classify_series)

    scanned_set = set(clean_id(df_scan[scan_col])) - {""}
    checked_set = (
        set(clean_id(df_chk[chk_col])) - {""}
        if (not df_chk.empty and chk_col and chk_col in df_chk.columns)
        else set()
    )
    weeded_set = (
        set(clean_id(df_weed[weed_col])) - {""}
        if (not df_weed.empty and weed_col and weed_col in df_weed.columns)
        else set()
    )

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
            "Series": [classify_series(x) for x in unregistered_ids],
            "Verification_Status": "Unregistered Barcode (Not in Accession Register)",
        }
    )
    return acc_clean, df_unreg


# Session state initialization
if "cache_bust" not in st.session_state:
    st.session_state.cache_bust = 0
if "admin_authenticated" not in st.session_state:
    st.session_state.admin_authenticated = False
if "active_page" not in st.session_state:
    st.session_state.active_page = "View Page"
if "status_banner" not in st.session_state:
    st.session_state.status_banner = None
if "audit_config" not in st.session_state:
    st.session_state.audit_config = {}

root_folder_id = st.secrets.get("GDRIVE_FOLDER_ID", "")
year_folders = {}
drive_error = None

if root_folder_id and "gcp_service_account" in st.secrets:
    try:
        year_folders = list_year_folders(
            root_folder_id, _cache_bust=st.session_state.cache_bust
        )
    except Exception as exc:
        drive_error = str(exc)
else:
    drive_error = "Missing GDRIVE_FOLDER_ID or gcp_service_account in st.secrets."

# Auto-populate active configuration if empty or after refresh so View Page never goes blank
if year_folders and not drive_error:
    default_yr = (
        st.session_state.audit_config.get("year_name")
        if st.session_state.audit_config.get("year_name") in year_folders
        else ("sv2026" if "sv2026" in year_folders else next(iter(year_folders.keys())))
    )
    yr_files_auto, _ = fetch_year_xlsx_files(
        year_folders[default_yr], _cache_bust=st.session_state.cache_bust
    )
    if yr_files_auto and (
        not st.session_state.audit_config.get("acc_file")
        or not st.session_state.audit_config.get("scan_file")
        or st.session_state.audit_config.get("acc_file") not in yr_files_auto
        or st.session_state.audit_config.get("scan_file") not in yr_files_auto
    ):
        st.session_state.audit_config = auto_build_config(
            default_yr,
            yr_files_auto,
            mode=st.session_state.audit_config.get("selection_mode", "Select All"),
            existing_cfg=st.session_state.audit_config,
        )

# Top Header & Navigation Bar
h_left, h_right = st.columns([4, 2])
with h_left:
    st.markdown("### Stock Verification Control Center")
with h_right:
    nav1, nav2 = st.columns(2)
    with nav1:
        if st.button(
            "View Page",
            use_container_width=True,
            type="primary" if st.session_state.active_page == "View Page" else "secondary",
        ):
            st.session_state.active_page = "View Page"
            st.rerun()
    with nav2:
        if st.button(
            "Admin Page",
            use_container_width=True,
            type="primary" if st.session_state.active_page == "Admin Page" else "secondary",
        ):
            st.session_state.active_page = "Admin Page"
            st.rerun()

if st.session_state.status_banner:
    st.success(st.session_state.status_banner)
    st.session_state.status_banner = None

st.divider()

# ==========================================
# ADMIN PAGE (Dashboard UI)
# ==========================================
if st.session_state.active_page == "Admin Page":
    st.subheader("Admin Console — Drive Folders, Sheets & Column Mapping")

    if not st.session_state.admin_authenticated:
        with st.container(border=True):
            st.markdown("#### Admin Authentication")
            passcode = st.text_input("Enter Admin Passcode", type="password")
            if st.button("Login to Admin Dashboard", type="primary"):
                expected = st.secrets.get("ADMIN_PASSCODE", "")
                if expected and passcode == expected:
                    st.session_state.admin_authenticated = True
                    st.session_state.status_banner = "Admin dashboard unlocked."
                    st.rerun()
                else:
                    st.error("Incorrect admin passcode.")
        st.stop()

    act1, act2, act3 = st.columns([2, 2, 1.5])
    with act1:
        if st.button("Refresh Drive Folders & Sheets", use_container_width=True):
            list_year_folders.clear()
            fetch_year_xlsx_files.clear()
            get_sheet_names.clear()
            st.session_state.cache_bust += 1
            st.session_state.audit_config = {}
            st.session_state.status_banner = (
                f"Refreshed and auto-reloaded from Google Drive (Sync #{st.session_state.cache_bust})."
            )
            st.rerun()
    with act2:
        if st.button("Go to View Dashboard", use_container_width=True):
            st.session_state.active_page = "View Page"
            st.rerun()
    with act3:
        if st.button("Lock Admin", use_container_width=True):
            st.session_state.admin_authenticated = False
            st.rerun()

    if drive_error:
        st.error(f"Google Drive connection error: {drive_error}")
        st.stop()

    if not year_folders:
        st.warning("No year subfolders found inside the Stock Verification folder.")
        st.stop()

    cfg = st.session_state.audit_config
    year_list = list(year_folders.keys())
    default_year_idx = (
        year_list.index(cfg.get("year_name")) if cfg.get("year_name") in year_list else 0
    )

    with st.container(border=True):
        col_y, col_m = st.columns([1.4, 1.6])
        with col_y:
            selected_year = st.selectbox("Year Folder", year_list, index=default_year_idx)
        with col_m:
            mode_options = ["Select All", "As Required"]
            default_mode_idx = (
                mode_options.index(cfg.get("selection_mode", "Select All"))
                if cfg.get("selection_mode") in mode_options
                else 0
            )
            selection_mode = st.radio(
                "Selection Mode",
                mode_options,
                index=default_mode_idx,
                horizontal=True,
            )

    year_files, other_items = fetch_year_xlsx_files(
        year_folders[selected_year], _cache_bust=st.session_state.cache_bust
    )
    if not year_files:
        st.warning(f"No spreadsheets found inside year folder '{selected_year}'.")
        if other_items:
            st.info("Other items found in this folder: " + ", ".join(other_items))
        st.stop()

    eff_cfg = (
        auto_build_config(selected_year, year_files, mode="Select All")
        if selection_mode == "Select All"
        else auto_build_config(selected_year, year_files, mode="As Required", existing_cfg=cfg)
    )

    mapped_count = sum(
        1 for k in ["acc_file", "chk_file", "weed_file", "scan_file"] if eff_cfg.get(k)
    )
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Year Folders", f"{len(year_folders):,}")
    m2.metric("Spreadsheets in Year", f"{len(year_files):,}")
    m3.metric("Active Sources Selected", f"{mapped_count} / 4")
    m4.metric("Cache Sync Version", f"v{st.session_state.cache_bust}")

    file_choices = ["-- None --"] + list(year_files.keys())

    def file_idx(saved_val):
        return file_choices.index(saved_val) if saved_val in file_choices else 0

    def render_source_card(
        title: str,
        preferred_col: str,
        file_key: str,
        sheet_key: str,
        col_key: str,
        saved_file: str | None,
        saved_sheet: str | None,
        saved_col: str | None,
    ):
        with st.container(border=True):
            st.markdown(f"**{title}**")
            chosen_file = st.selectbox(
                "Excel File", file_choices, index=file_idx(saved_file), key=file_key
            )
            if chosen_file == "-- None --":
                st.caption("Status: Not selected")
                return None, None, None

            raw_bytes = year_files[chosen_file]
            sheets = get_sheet_names(raw_bytes)
            s_idx = sheets.index(saved_sheet) if saved_sheet in sheets else 0
            chosen_sheet = st.selectbox("Excel Sheet", sheets, index=s_idx, key=sheet_key)

            df = load_xlsx_sheet(raw_bytes, chosen_sheet)
            cols = list(df.columns)
            if not cols:
                st.warning("Selected sheet has no columns.")
                return chosen_file, chosen_sheet, None

            c_idx = resolve_col_index(cols, preferred_col, saved_col)
            chosen_col = st.selectbox("ID / Accession Column", cols, index=c_idx, key=col_key)
            st.caption(f"Rows loaded: {len(df):,}")
            return chosen_file, chosen_sheet, chosen_col

    col_left, col_right = st.columns(2)
    with col_left:
        acc_file, acc_sheet, acc_col = render_source_card(
            "1. e-Accession Register (Required)",
            DEFAULT_ACC_COL,
            f"acc_file_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            f"acc_sheet_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            f"acc_col_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            eff_cfg["acc_file"],
            eff_cfg["acc_sheet"],
            eff_cfg["acc_col"],
        )
        chk_file, chk_sheet, chk_col = render_source_card(
            "2. Current Checked-Out Books",
            DEFAULT_CHK_COL,
            f"chk_file_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            f"chk_sheet_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            f"chk_col_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            eff_cfg["chk_file"],
            eff_cfg["chk_sheet"],
            eff_cfg["chk_col"],
        )

    with col_right:
        weed_file, weed_sheet, weed_col = render_source_card(
            "3. Weeded-Out Books",
            DEFAULT_WEED_COL,
            f"weed_file_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            f"weed_sheet_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            f"weed_col_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            eff_cfg["weed_file"],
            eff_cfg["weed_sheet"],
            eff_cfg["weed_col"],
        )
        scan_file, scan_sheet, scan_col = render_source_card(
            "4. Physically Scanned Books (Required)",
            DEFAULT_ACC_COL,
            f"scan_file_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            f"scan_sheet_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            f"scan_col_{selection_mode}_{selected_year}_{st.session_state.cache_bust}",
            eff_cfg["scan_file"],
            eff_cfg["scan_sheet"],
            eff_cfg["scan_col"],
        )

    mapping_preview = pd.DataFrame(
        [
            {"Source": "e-Accession Register", "File": acc_file or "—", "Sheet": acc_sheet or "—", "Column": acc_col or "—"},
            {"Source": "Current Checked-Out Books", "File": chk_file or "—", "Sheet": chk_sheet or "—", "Column": chk_col or "—"},
            {"Source": "Weeded-Out Books", "File": weed_file or "—", "Sheet": weed_sheet or "—", "Column": weed_col or "—"},
            {"Source": "Physically Scanned Books", "File": scan_file or "—", "Sheet": scan_sheet or "—", "Column": scan_col or "—"},
        ]
    )
    st.dataframe(mapping_preview, use_container_width=True, hide_index=True)

    b1, b2 = st.columns([1.5, 1.5])
    with b1:
        if st.button("Save Configuration", use_container_width=True):
            st.session_state.audit_config = {
                "selection_mode": selection_mode,
                "year_name": selected_year,
                "acc_file": acc_file,
                "acc_sheet": acc_sheet,
                "acc_col": acc_col,
                "chk_file": chk_file,
                "chk_sheet": chk_sheet,
                "chk_col": chk_col,
                "weed_file": weed_file,
                "weed_sheet": weed_sheet,
                "weed_col": weed_col,
                "scan_file": scan_file,
                "scan_sheet": scan_sheet,
                "scan_col": scan_col,
            }
            st.session_state.status_banner = (
                f"Saved configuration for year '{selected_year}' ({selection_mode})."
            )
            st.rerun()
    with b2:
        if st.button("Save & Open View Dashboard", type="primary", use_container_width=True):
            st.session_state.audit_config = {
                "selection_mode": selection_mode,
                "year_name": selected_year,
                "acc_file": acc_file,
                "acc_sheet": acc_sheet,
                "acc_col": acc_col,
                "chk_file": chk_file,
                "chk_sheet": chk_sheet,
                "chk_col": chk_col,
                "weed_file": weed_file,
                "weed_sheet": weed_sheet,
                "weed_col": weed_col,
                "scan_file": scan_file,
                "scan_sheet": scan_sheet,
                "scan_col": scan_col,
            }
            st.session_state.active_page = "View Page"
            st.rerun()

# ==========================================
# VIEW PAGE (Complete Audit Dashboard + Filters)
# ==========================================
else:
    st.subheader("Stock Verification & Missing Books Dashboard")

    if drive_error:
        st.error(f"Google Drive connection error: {drive_error}")
        st.stop()

    cfg = st.session_state.audit_config
    if (
        not cfg.get("year_name")
        or not cfg.get("acc_file")
        or not cfg.get("acc_sheet")
        or not cfg.get("acc_col")
        or not cfg.get("scan_file")
        or not cfg.get("scan_sheet")
        or not cfg.get("scan_col")
    ):
        st.info("No spreadsheets found yet. Open **Admin Page** or click **Refresh** once files are added to Drive.")
        st.stop()

    year_files, _ = fetch_year_xlsx_files(
        year_folders[cfg["year_name"]], _cache_bust=st.session_state.cache_bust
    )

    st.caption(
        f"Mode: **{cfg.get('selection_mode', 'Select All')}** | "
        f"Year: **{cfg['year_name']}** | "
        f"Accession: **{cfg['acc_file']} ({cfg['acc_sheet']} → {cfg['acc_col']})** | "
        f"Scans: **{cfg['scan_file']} ({cfg['scan_sheet']} → {cfg['scan_col']})**"
    )

    df_acc = load_xlsx_sheet(year_files[cfg["acc_file"]], cfg["acc_sheet"])
    df_scan = load_xlsx_sheet(year_files[cfg["scan_file"]], cfg["scan_sheet"])

    df_chk = (
        load_xlsx_sheet(year_files[cfg["chk_file"]], cfg["chk_sheet"])
        if cfg.get("chk_file") in year_files and cfg.get("chk_sheet")
        else pd.DataFrame()
    )
    df_weed = (
        load_xlsx_sheet(year_files[cfg["weed_file"]], cfg["weed_sheet"])
        if cfg.get("weed_file") in year_files and cfg.get("weed_sheet")
        else pd.DataFrame()
    )

    reconciled_df, df_unreg = run_reconciliation(
        df_acc=df_acc,
        acc_col=cfg["acc_col"],
        df_scan=df_scan,
        scan_col=cfg["scan_col"],
        df_chk=df_chk,
        chk_col=cfg.get("chk_col"),
        df_weed=df_weed,
        weed_col=cfg.get("weed_col"),
    )

    # Filter Controls
    with st.container(border=True):
        st.markdown("**Dashboard Filters**")
        f1, f2, f3 = st.columns([1.4, 1.4, 1.2])
        with f1:
            status_options = ["All"] + sorted(reconciled_df["Verification_Status"].unique().tolist())
            status_filter = st.selectbox("Verification Status", status_options)
        with f2:
            series_options = ["All"] + sorted(reconciled_df["Series"].unique().tolist())
            series_filter = st.selectbox("Accession Series", series_options)
        with f3:
            search_query = st.text_input("Search Accession / Text", placeholder="e.g. A102 or title")

    filtered_df = reconciled_df.copy()
    if status_filter != "All":
        filtered_df = filtered_df[filtered_df["Verification_Status"] == status_filter]
    if series_filter != "All":
        filtered_df = filtered_df[filtered_df["Series"] == series_filter]
    if search_query.strip():
        q = search_query.strip().lower()
        mask = filtered_df.apply(
            lambda r: r.astype(str).str.lower().str.contains(q, na=False).any(),
            axis=1,
        )
        filtered_df = filtered_df[mask]

    # Top KPIs (computed on filtered selection)
    total_books = len(filtered_df)
    verified_cnt = (filtered_df["Verification_Status"] == "Verified: Present on Shelf").sum()
    checked_cnt = (filtered_df["Verification_Status"] == "Accounted: Checked Out").sum()
    weeded_cnt = (filtered_df["Verification_Status"] == "Accounted: Weeded Out").sum()
    missing_cnt = (filtered_df["Verification_Status"] == "Missing / Untraced").sum()
    anomaly_cnt = filtered_df["Verification_Status"].str.startswith("Anomaly").sum()

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Total Accessioned", f"{total_books:,}")
    k2.metric("Verified on Shelf", f"{verified_cnt:,}")
    k3.metric("Checked Out", f"{checked_cnt:,}")
    k4.metric("Weeded Out", f"{weeded_cnt:,}")
    k5.metric("Missing / Untraced", f"{missing_cnt:,}")
    k6.metric("Anomalies / Unregistered", f"{anomaly_cnt + len(df_unreg):,}")

    # Status Breakdown & Series Breakdown
    summary_df = (
        filtered_df["Verification_Status"]
        .value_counts()
        .rename_axis("Status")
        .reset_index(name="Book_Count")
    )
    summary_df["Share (%)"] = (
        (summary_df["Book_Count"] / total_books * 100).round(2) if total_books > 0 else 0.0
    )

    series_summary_df = (
        filtered_df.groupby(["Series", "Verification_Status"])
        .size()
        .unstack(fill_value=0)
    )
    series_summary_df["Total"] = series_summary_df.sum(axis=1)
    series_summary_df = series_summary_df.sort_values("Total", ascending=False).reset_index()

    c_chart, c_tbl = st.columns([1.4, 1.6])
    with c_chart:
        with st.container(border=True):
            st.markdown("**Verification Breakdown by Status**")
            if not summary_df.empty:
                st.bar_chart(summary_df.set_index("Status")["Book_Count"], height=230)
            else:
                st.info("No records match the current filter.")
    with c_tbl:
        with st.container(border=True):
            st.markdown("**Audit Summary Table**")
            st.dataframe(summary_df, use_container_width=True, hide_index=True, height=230)

    with st.container(border=True):
        st.markdown("**Series-Wise Breakdown (SEROES \"A\", ASB, AAC, ASOLA, ASL, SERIED C, DONATION)**")
        st.dataframe(series_summary_df, use_container_width=True, hide_index=True)

    st.dataframe(filtered_df.drop(columns=["_KEY"]), use_container_width=True, height=380)

    if not df_unreg.empty:
        with st.expander(f"Unregistered Scanned Barcodes ({len(df_unreg)})"):
            st.dataframe(df_unreg, use_container_width=True)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Audit_Summary", index=False)
        series_summary_df.to_excel(writer, sheet_name="Series_Summary", index=False)
        reconciled_df[reconciled_df["Verification_Status"] == "Missing / Untraced"].drop(
            columns=["_KEY"]
        ).to_excel(writer, sheet_name="Missing_Books", index=False)
        reconciled_df[
            reconciled_df["Verification_Status"].str.startswith("Anomaly")
        ].drop(columns=["_KEY"]).to_excel(writer, sheet_name="Anomalies", index=False)
        if not df_unreg.empty:
            df_unreg.to_excel(writer, sheet_name="Unregistered_Scans", index=False)
        filtered_df.drop(columns=["_KEY"]).to_excel(
            writer, sheet_name="Filtered_Reconciliation", index=False
        )

    st.download_button(
        label=f"Download {cfg['year_name']} Stock Verification Report (.xlsx)",
        data=output.getvalue(),
        file_name=f"Stock_Verification_{cfg['year_name']}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
