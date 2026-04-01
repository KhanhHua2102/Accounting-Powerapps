import streamlit as st
import pandas as pd
import re
import io
import zipfile
from datetime import datetime
from pypdf import PdfReader, PdfWriter

st.set_page_config(page_title="ADM Tools", page_icon="📊", layout="centered")

# ---------------------------------------------------------------------------
# Minimal custom CSS
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
    .block-container { max-width: 720px; padding-top: 2rem; }
    .stTabs [data-baseweb="tab-list"] { gap: 8px; }
    .stTabs [data-baseweb="tab"] {
        padding: 10px 24px; border-radius: 8px 8px 0 0;
    }
    div[data-testid="stFileUploader"] {
        border: 2px dashed #c0c0c0; border-radius: 12px; padding: 1rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("ADM Tools")
st.caption("Upload files, process, download results.")

# ═══════════════════════════════════════════════════════════════════════════
# PAYMENT ANALYSIS HELPERS
# ═══════════════════════════════════════════════════════════════════════════

PAYING_COMPANY_IDS = [
    "CVN00180", "CVN00009", "CVN00422", "CVN00397", "CVN00339",
    "CVN00475", "CVN00021", "CVN00336", "CVN00122", "CVN00019",
    "CVN00338", "CVN00471", "CVN00020",
]


def parse_number(value):
    if pd.isna(value) or value == "" or value == 0:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    value_str = str(value).strip()
    is_negative = value_str.startswith("(") and value_str.endswith(")")
    if is_negative:
        value_str = value_str[1:-1]
    value_str = value_str.replace(",", "").replace('"', "")
    try:
        result = float(value_str)
        return -result if is_negative else result
    except ValueError:
        return 0.0


def parse_date(date_str):
    if pd.isna(date_str) or date_str == "":
        return None
    date_str = str(date_str).strip()
    for fmt in ["%d/%m/%y", "%m/%d/%Y", "%d/%m/%Y", "%Y-%m-%d"]:
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return None


def extract_trade_id_and_batch(external_doc_no):
    if pd.isna(external_doc_no) or external_doc_no == "":
        return None, None
    parts = str(external_doc_no).split("-")
    if len(parts) >= 2:
        return parts[0].strip(), parts[1].strip()
    return None, None


def parse_gos_batch_number(batch_str):
    if pd.isna(batch_str) or batch_str == "":
        return None
    return str(batch_str).replace('"', "").replace(",", "").strip()


def run_payment_analysis(cle_file, gos_file):
    """Run the full payment analysis and return an Excel bytes buffer."""
    today = datetime.now()

    cle_df = pd.read_csv(cle_file)
    gos_df = pd.read_csv(gos_file, skiprows=5)

    # Filter CLE
    cle_df["External Document No."] = cle_df["External Document No."].astype(str)
    cle_filtered = cle_df[cle_df["External Document No."].str[:3] == "ADM"].copy()

    # Extract IDs
    cle_filtered["Trade ID"] = cle_filtered["External Document No."].apply(
        lambda x: extract_trade_id_and_batch(x)[0]
    )
    cle_filtered["CLE_Batch"] = cle_filtered["External Document No."].apply(
        lambda x: extract_trade_id_and_batch(x)[1]
    )

    # Parse CLE numbers
    for col, src in [
        ("Remaining Amount Parsed", "Remaining Amount"),
        ("Original Amount Parsed", "Original Amount"),
        ("Amount Parsed", "Amount"),
    ]:
        cle_filtered[col] = cle_filtered[src].apply(parse_number)

    # Process GOS
    gos_df["Batch_Parsed"] = gos_df["Settlement Batch Number"].apply(parse_gos_batch_number)
    gos_df["Trade ID"] = gos_df["Trade ID"].astype(str).str.strip()
    gos_df["Company ID"] = gos_df["Company ID"].astype(str).str.strip()

    for col, src in [
        ("Settlement Amount Parsed", "Settlement Amount"),
        ("Settlement Tax Parsed", "Settlement Tax"),
        ("Settlement Total Parsed", "Settlement Total"),
    ]:
        gos_df[col] = gos_df[src].apply(parse_number)

    gos_df["Due Date Parsed"] = gos_df["Due Date"].apply(parse_date)
    gos_df["Days Overdue"] = gos_df["Due Date Parsed"].apply(
        lambda x: (today - x).days if x else None
    )
    gos_df["Is Prepaid"] = gos_df["Payment Term"].apply(
        lambda v: "pre" in str(v).lower() if pd.notna(v) and v != "" else False
    )

    # Merge
    merged_df = pd.merge(
        gos_df,
        cle_filtered[
            ["Trade ID", "CLE_Batch", "Remaining Amount Parsed",
             "Original Amount Parsed", "Amount Parsed",
             "Customer No.", "Customer Name", "External Document No."]
        ],
        left_on=["Trade ID", "Batch_Parsed"],
        right_on=["Trade ID", "CLE_Batch"],
        how="inner",
    )

    # Classify
    def classify_case(row):
        remaining = row["Remaining Amount Parsed"]
        original = row["Original Amount Parsed"]
        settlement_tax = abs(row["Settlement Tax Parsed"])
        is_prepaid = row["Is Prepaid"]
        is_paying = row["Company ID"] in PAYING_COMPANY_IDS
        tol = 1.0

        if is_prepaid:
            if abs(remaining) < tol:
                return "B1.1", 0
            elif is_paying:
                return "B1", 0
            else:
                return "B2", settlement_tax
        else:
            if abs(remaining) < tol:
                return "A1", 0
            elif abs(remaining - original) < tol:
                return ("A2.1", 0) if is_paying else ("A2.2", settlement_tax)
            elif abs(remaining - settlement_tax) < tol or abs(abs(remaining) - settlement_tax) < tol:
                return "A3", settlement_tax
            else:
                return ("A_OTHER_PAY", 0) if is_paying else ("A_OTHER_NO_PAY", settlement_tax)

    merged_df[["Case", "Tax Due"]] = merged_df.apply(
        lambda r: pd.Series(classify_case(r)), axis=1
    )

    attention_df = merged_df[merged_df["Case"].isin(["A2.2", "A3", "B2"])].copy()

    # Summaries
    summary_df = (
        attention_df.groupby(["Company ID", "Company Name", "Trade ID", "Case"])
        .agg({
            "Tax Due": "sum",
            "Settlement Amount Parsed": "sum",
            "Settlement Tax Parsed": "sum",
            "Settlement Total Parsed": "sum",
            "Days Overdue": "max",
            "Batch_Parsed": "count",
        })
        .reset_index()
        .rename(columns={
            "Batch_Parsed": "Line Count",
            "Settlement Amount Parsed": "Total Settlement Amount",
            "Settlement Tax Parsed": "Total Settlement Tax",
            "Settlement Total Parsed": "Total Settlement",
        })
    )

    customer_summary = (
        attention_df.groupby(["Company ID", "Company Name"])
        .agg({"Tax Due": "sum", "Settlement Tax Parsed": "sum", "Trade ID": "nunique"})
        .reset_index()
        .rename(columns={
            "Tax Due": "Total Tax Due",
            "Settlement Tax Parsed": "Total Settlement Tax",
            "Trade ID": "Trade Count",
        })
    )

    detail_cols = [
        "Company ID", "Company Name", "Trade ID", "Batch_Parsed",
        "External Document No.", "Case", "Remaining Amount Parsed",
        "Original Amount Parsed", "Settlement Amount Parsed",
        "Settlement Tax Parsed", "Settlement Total Parsed", "Tax Due",
        "Due Date", "Days Overdue", "Payment Term", "Commodity", "Comment",
    ]
    detail_cols_exist = [c for c in detail_cols if c in merged_df.columns]

    # Write Excel to buffer
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        merged_df.to_excel(writer, sheet_name="All Records", index=False)
        if len(attention_df) > 0:
            attention_df[detail_cols_exist].to_excel(writer, sheet_name="Attention Detail", index=False)
        summary_df.to_excel(writer, sheet_name="Summary by Trade", index=False)
        customer_summary.to_excel(writer, sheet_name="Customer Summary", index=False)
    buf.seek(0)

    stats = {
        "total_linked": len(merged_df),
        "attention": len(attention_df),
        "case_counts": merged_df["Case"].value_counts().to_dict(),
    }
    return buf, stats


# ═══════════════════════════════════════════════════════════════════════════
# TRANSACTION SPLIT HELPERS
# ═══════════════════════════════════════════════════════════════════════════

def sanitize_filename(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*]', "_", name).strip()


def extract_reference(page) -> str | None:
    text = page.extract_text()
    if not text:
        return None
    lines = text.split("\n")
    for label in ["Customer Reference", "Bank Reference"]:
        for i, line in enumerate(lines):
            if label in line:
                parts = line.split(label)
                if len(parts) > 1 and parts[1].strip():
                    return sanitize_filename(parts[1].strip())
                for j in range(i + 1, len(lines)):
                    if lines[j].strip():
                        return sanitize_filename(lines[j].strip())
    return None


def extract_reference_code(text: str) -> str:
    match = re.search(r"[A-Z]{2}\d+|\d{6,}", text)
    return match.group() if match else text


def split_pdf_by_reference(pdf_file) -> io.BytesIO:
    """Split PDF by customer/bank reference. Returns a zip buffer."""
    reader = PdfReader(pdf_file)
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, page in enumerate(reader.pages, start=1):
            writer = PdfWriter()
            writer.add_page(page)
            ref = extract_reference(page)
            filename = f"{extract_reference_code(ref)}.pdf" if ref else f"page_{i}.pdf"
            page_buf = io.BytesIO()
            writer.write(page_buf)
            page_buf.seek(0)
            zf.writestr(f"Transaction Details/{filename}", page_buf.read())
    zip_buf.seek(0)
    return zip_buf, len(reader.pages)


def extract_amount(page) -> int | None:
    text = page.extract_text()
    if not text:
        return None
    lines = text.split("\n")
    for i, line in enumerate(lines):
        if "Amount" in line and "Transaction Date" in line:
            for j in range(i + 1, min(i + 3, len(lines))):
                match = re.match(r"([\d,]+)\s*VND", lines[j].strip())
                if match:
                    return int(match.group(1).replace(",", ""))
    return None


def load_amount_mapping(excel_file) -> dict:
    df = pd.read_excel(excel_file)
    amount_col = "Amount"
    filename_col = df.columns[11]  # Column L
    mapping = {}
    for _, row in df.iterrows():
        try:
            mapping[int(row[amount_col])] = str(row[filename_col])
        except (ValueError, TypeError):
            continue
    return mapping


def split_pdf_by_amount(pdf_file, excel_file) -> io.BytesIO:
    """Split PDF using Excel amount mapping. Returns a zip buffer."""
    reader = PdfReader(pdf_file)
    amount_map = load_amount_mapping(excel_file)
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, page in enumerate(reader.pages, start=1):
            writer = PdfWriter()
            writer.add_page(page)
            amount = extract_amount(page)
            if amount and amount in amount_map:
                filename = f"{sanitize_filename(amount_map[amount])}.pdf"
            else:
                filename = f"page_{i}.pdf"
            page_buf = io.BytesIO()
            writer.write(page_buf)
            page_buf.seek(0)
            zf.writestr(f"Transaction Details/{filename}", page_buf.read())
    zip_buf.seek(0)
    return zip_buf, len(reader.pages)


# ═══════════════════════════════════════════════════════════════════════════
# UI — THREE TABS
# ═══════════════════════════════════════════════════════════════════════════

tab1, tab2, tab3 = st.tabs([
    "Payment Analysis",
    "PDF Split — by Reference",
    "PDF Split — by Amount",
])

# ── Tab 1: Payment Analysis ──────────────────────────────────────────────
with tab1:
    st.subheader("Payment Analysis")
    st.markdown("Upload **CLE.csv** and **GOS.csv** to classify payment cases and identify outstanding tax.")

    col1, col2 = st.columns(2)
    with col1:
        cle_file = st.file_uploader("CLE.csv", type=["csv"], key="cle")
    with col2:
        gos_file = st.file_uploader("GOS.csv", type=["csv"], key="gos")

    if cle_file and gos_file:
        if st.button("Run Analysis", type="primary", key="run_pa"):
            with st.spinner("Processing..."):
                try:
                    excel_buf, stats = run_payment_analysis(cle_file, gos_file)
                    st.success(
                        f"Done — **{stats['total_linked']}** linked records, "
                        f"**{stats['attention']}** attention cases."
                    )

                    # Show case distribution
                    with st.expander("Case distribution"):
                        for case, count in sorted(stats["case_counts"].items()):
                            st.write(f"**{case}**: {count}")

                    st.download_button(
                        "Download payment_analysis.xlsx",
                        data=excel_buf,
                        file_name="payment_analysis.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                    )
                except Exception as e:
                    st.error(f"Error: {e}")

# ── Tab 2: PDF Split by Reference ────────────────────────────────────────
with tab2:
    st.subheader("PDF Split — by Reference")
    st.markdown("Upload a multi-page **transaction PDF**. Each page is saved as a separate file named by its Customer/Bank Reference.")

    pdf_file = st.file_uploader("Transaction PDF", type=["pdf"], key="pdf_ref")

    if pdf_file:
        if st.button("Split PDF", type="primary", key="run_split1"):
            with st.spinner("Splitting..."):
                try:
                    zip_buf, page_count = split_pdf_by_reference(pdf_file)
                    st.success(f"Split **{page_count}** pages.")
                    st.download_button(
                        "Download ZIP",
                        data=zip_buf,
                        file_name="transaction_details.zip",
                        mime="application/zip",
                        type="primary",
                    )
                except Exception as e:
                    st.error(f"Error: {e}")

# ── Tab 3: PDF Split by Amount ───────────────────────────────────────────
with tab3:
    st.subheader("PDF Split — by Amount")
    st.markdown("Upload a **credit PDF** and an **Excel mapping file**. Pages are matched by amount and renamed using Column L from the Excel file.")

    col1, col2 = st.columns(2)
    with col1:
        credit_pdf = st.file_uploader("Credit PDF", type=["pdf"], key="pdf_amt")
    with col2:
        credit_xlsx = st.file_uploader("Mapping Excel", type=["xlsx"], key="xlsx_amt")

    if credit_pdf and credit_xlsx:
        if st.button("Split PDF", type="primary", key="run_split2"):
            with st.spinner("Splitting..."):
                try:
                    zip_buf, page_count = split_pdf_by_amount(credit_pdf, credit_xlsx)
                    st.success(f"Split **{page_count}** pages.")
                    st.download_button(
                        "Download ZIP",
                        data=zip_buf,
                        file_name="transaction_details.zip",
                        mime="application/zip",
                        type="primary",
                    )
                except Exception as e:
                    st.error(f"Error: {e}")
