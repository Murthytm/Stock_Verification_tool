import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Library Stock Verification Tool", layout="wide")
st.title("Library Stock Verification & Missing Books Identifier")


def load_uploaded_file(uploaded_file) -> pd.DataFrame:
    if uploaded_file.name.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file, dtype=str)
    return pd.read_excel(uploaded_file, dtype=str)


def clean_id(series: pd.Series) -> pd.Series:
    return (
        series.fillna("")
        .astype(str)
        .str.replace(r"[\r\n]+", "", regex=True)
        .str.strip()
        .str.upper()
    )


with st.sidebar:
    st.header("1. Upload Files")
    acc_file = st.file_uploader("e-Accession Register (.xlsx / .csv)", type=["xlsx", "csv"])
    chk_file = st.file_uploader("Checked-Out Books (.xlsx / .csv)", type=["xlsx", "csv"])
    weed_file = st.file_uploader("Weed-Out Books (.xlsx / .csv)", type=["xlsx", "csv"])
    scan_file = st.file_uploader("Physically Scanned Books (.xlsx / .csv)", type=["xlsx", "csv"])

if acc_file and scan_file:
    df_acc = load_uploaded_file(acc_file)
    df_scan = load_uploaded_file(scan_file)
    df_chk = load_uploaded_file(chk_file) if chk_file else pd.DataFrame()
    df_weed = load_uploaded_file(weed_file) if weed_file else pd.DataFrame()

    st.subheader("2. Map ID / Accession Columns")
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

    st.subheader("4. Filter & Download Report")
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
    st.info("Upload at least the **e-Accession Register** and **Physically Scanned Books** files in the sidebar.")
