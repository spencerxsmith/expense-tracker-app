import io
import re
from datetime import datetime
from typing import Dict, List

import pandas as pd
import pdfplumber
import streamlit as st
from fuzzywuzzy import process

# --------------------------
# CONFIG / PAGE SETUP
# --------------------------
st.set_page_config(page_title="Expense Tracker AI", layout="centered")
st.title("Expense Tracker AI")
st.caption("Upload PDF statement(s) + your Kev.csv → get a categorized Excel file (Numbers compatible).")

with st.expander("Instructions", expanded=False):
    st.markdown(
        "- Upload one or more **PDF statements** (tables parse best).\n"
        "- Upload your **Kev.csv** category mapping (`Category: merchant1, merchant2, ...`).\n"
        "- Adjust the fuzzy match threshold if needed.\n"
        "- Download the processed `.xlsx` file (open directly in Apple Numbers)."
    )

# --------------------------
# UPLOADS
# --------------------------
uploaded_pdfs = st.file_uploader("PDF statement(s)", type=["pdf"], accept_multiple_files=True)
uploaded_csv = st.file_uploader("Category mapping (Kev.csv)", type=["csv"])

colA, colB = st.columns(2)
with colA:
    fuzzy_threshold = st.slider("Fuzzy match threshold", min_value=60, max_value=95, value=72, step=1)
with colB:
    parser_mode = st.selectbox(
        "Parser mode",
        ["Auto (tables → fallback to text)", "Tables only", "Text fallback only"],
        index=0
    )

run_btn = st.button("Process")

# --------------------------
# HELPERS
# --------------------------

def load_category_mapping(csv_bytes: bytes) -> Dict[str, List[str]]:
    """Load Kev.csv into dict {category: [merchant_keywords]}"""
    lines = csv_bytes.decode("utf-8", errors="ignore").splitlines()
    mapping = {}
    for raw in lines:
        if ":" not in raw:
            continue
        cat, merchants = raw.split(":", 1)
        cat = cat.strip()
        kw = [m.strip().lower() for m in merchants.split(",") if m.strip()]
        if cat and kw:
            mapping[cat] = kw
    return mapping

# normalize merchant names
_norm_rx = re.compile(r"[^a-z0-9 ]")
def normalize_merchant(name: str) -> str:
    name = name.lower()
    name = _norm_rx.sub("", name)
    name = re.sub(r"\s+", " ", name).strip()
    name = re.sub(r"#\d+", "", name).strip()
    return name

# parse amounts safely
_amount_rx = re.compile(r"^-?\$?\(?\d[\d,]*\.?\d*\)?$")
def parse_amount(x: str):
    x = x.strip()
    if not _amount_rx.match(x):
        return None
    x = x.replace("$", "").replace(",", "")
    if x.startswith("(") and x.endswith(")"):
        x = "-" + x[1:-1]
    return float(x)

# coerce date strings
def coerce_date(x: str) -> str:
    x = x.strip()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y"):
        try:
            return datetime.strptime(x, fmt).strftime("%Y-%m-%d")
        except Exception:
            continue
    try:
        return pd.to_datetime(x, errors="coerce").strftime("%Y-%m-%d")
    except Exception:
        return x

# extract tables from PDFs
def extract_tables_with_pdfplumber(pdf_fp) -> List[List[str]]:
    rows: list = []
    with pdfplumber.open(pdf_fp) as pdf:
        for page in pdf.pages:
            page_rows = []

            def extract_with_settings(settings):
                try:
                    tbls = page.extract_tables(table_settings=settings) or []
                    out = []
                    for tbl in tbls:
                        if not tbl or len(tbl) < 2:
                            continue
                        for r in tbl[1:]:
                            if r and len(r) >= 3:
                                out.append(r[:3])
                    return out
                except Exception:
                    return []

            if parser_mode in ("Auto (tables → fallback to text)", "Tables only"):
                settings_lines = {"vertical_strategy": "lines", "horizontal_strategy": "lines"}
                page_rows = extract_with_settings(settings_lines)

            if (parser_mode == "Auto (tables → fallback to text)" and not page_rows) or parser_mode == "Text fallback only":
                settings_text = {"vertical_strategy": "text", "horizontal_strategy": "text"}
                page_rows = extract_with_settings(settings_text)

            rows.extend(page_rows)
    return rows

# regex fallback when tables not found
_txn_line_rx = re.compile(
    r"^(?P<date>(\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{2,4}))\s+"
    r"(?P<merchant>.+?)\s+"
    r"(?P<amount>-?\$?\(?\d[\d,]*\.?\d*\)?)$"
)
def extract_text_fallback(pdf_fp) -> List[List[str]]:
    rows: list = []
    with pdfplumber.open(pdf_fp) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            for line in text.splitlines():
                m = _txn_line_rx.match(line.strip())
                if m:
                    rows.append([m.group("date"), m.group("merchant"), m.group("amount")])
    return rows

# build dataframe
def build_dataframe_from_rows(raw_rows):
    df = pd.DataFrame(raw_rows, columns=["Date", "Merchant", "Amount"])
    df["Date"] = df["Date"].astype(str).apply(coerce_date)
    df["Merchant"] = df["Merchant"].astype(str).str.strip()
    df["Amount"] = df["Amount"].astype(str).apply(parse_amount)
    df = df.dropna(subset=["Amount"])
    return df

# categorization
def categorize_df(df: pd.DataFrame, cat_map: Dict[str, List[str]], threshold: int) -> pd.DataFrame:
    all_keywords: List[tuple] = [(kw, cat) for cat, kws in cat_map.items() for kw in kws]

    def pick_category(merchant: str) -> str:
        norm = normalize_merchant(merchant)
        if not all_keywords:
            return "Uncategorized"
        best_kw, score = process.extractOne(norm, [k for k, _ in all_keywords])
        if score >= threshold:
            for k, c in all_keywords:
                if k == best_kw:
                    return c
        return "Uncategorized"

    df["Category"] = df["Merchant"].apply(pick_category)
    return df

# output to Excel
def to_excel_bytes(df_tx: pd.DataFrame) -> bytes:
    totals = df_tx.groupby("Category", dropna=False)["Amount"].sum().reset_index()
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_tx.to_excel(writer, sheet_name="Raw Transactions", index=False)
        totals.to_excel(writer, sheet_name="Totals by Category", index=False)
    buf.seek(0)
    return buf.read()

# --------------------------
# MAIN RUN
# --------------------------
if run_btn:
    if not uploaded_pdfs:
        st.error("Please upload at least one PDF.")
        st.stop()
    if not uploaded_csv:
        st.error("Please upload your Kev.csv category mapping.")
        st.stop()

    try:
        cat_map = load_category_mapping(uploaded_csv.read())
        if not cat_map:
            st.warning("Parsed category mapping is empty. Check Kev.csv format.")

        all_frames = []
        for f in uploaded_pdfs:
            rows = extract_tables_with_pdfplumber(f)
            if not rows and parser_mode in ("Auto (tables → fallback to text)", "Text fallback only"):
                f.seek(0)
                rows = extract_text_fallback(f)

            if not rows:
                st.warning(f"No rows detected in: {f.name}. Try switching parser mode or check PDF formatting.")
                continue

            df = build_dataframe_from_rows(rows)
            df = categorize_df(df, cat_map, threshold=fuzzy_threshold)
            df.insert(0, "Source File", f.name)
            all_frames.append(df)

        if not all_frames:
            st.error("No transactions extracted from any PDFs.")
            st.stop()

        out_df = pd.concat(all_frames, ignore_index=True)

        st.success(f"Parsed {len(out_df)} transactions.")
        st.dataframe(out_df.head(20), use_container_width=True)

        xlsx_bytes = to_excel_bytes(out_df)
        st.download_button(
            "Download Excel (.xlsx)",
            data=xlsx_bytes,
            file_name="processed_statement.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.exception(e)
        st.error("Processing failed. See error above. Check your CSV format or PDF structure.")
