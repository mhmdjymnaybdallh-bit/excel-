"""
PortOps: Logistics Data Engine
=============================
A comprehensive single-file Streamlit application for logistics data processing.
Modules: Data Laundry, Smart Merge, Logistics Calc, Batch Ops, Audit Tools, PDF Unlocker.

Tech: streamlit, pandas, streamlit-option-menu, pdfplumber, thefuzz, deepdiff.
No custom CSS or HTML styling — default Streamlit UI only.
"""

import io
import re
import zipfile
from typing import Optional

import pandas as pd
import streamlit as st
from streamlit_option_menu import option_menu
from thefuzz import process
from deepdiff import DeepDiff
import pdfplumber

# ---------------------------------------------------------------------------
# Session state keys (persist dataframes across re-runs and navigation)
# ---------------------------------------------------------------------------
KEY_LAUNDRY_DF = "portops_laundry_df"
KEY_MERGE_MAIN = "portops_merge_main"
KEY_MERGE_REF = "portops_merge_ref"
KEY_MERGE_RESULT = "portops_merge_result"
KEY_LOGISTICS_DF = "portops_logistics_df"
KEY_BATCH_SPLIT_DF = "portops_batch_split_df"
KEY_BATCH_AGG_DF = "portops_batch_agg_df"
KEY_AUDIT_ISO_DF = "portops_audit_iso_df"
KEY_AUDIT_FUZZ_A = "portops_audit_fuzz_a"
KEY_AUDIT_FUZZ_B = "portops_audit_fuzz_b"
KEY_PDF_DF = "portops_pdf_df"
KEY_LANG = "portops_lang"

# ---------------------------------------------------------------------------
# Translations: English (en) and Arabic (ar). Keys: app_title, nav_*, desc_*, common strings.
# ---------------------------------------------------------------------------
TRANSLATIONS = {
    "en": {
        "app_title": "PortOps: Logistics Data Engine",
        "nav_laundry": "Data Laundry",
        "nav_merge": "Smart Merge",
        "nav_logistics": "Logistics Calc",
        "nav_batch": "Batch Ops",
        "nav_audit": "Audit Tools",
        "nav_pdf": "PDF Unlocker",
        "title_laundry": "Data Laundry (The Cleaner)",
        "title_merge": "Smart Merge (The Integrator)",
        "title_logistics": "Logistics Calc (The Accountant)",
        "title_batch": "Batch Ops (The Time Saver)",
        "title_audit": "Audit Tools (The Inspector)",
        "title_pdf": "PDF Unlocker (The Extractor)",
        "desc_laundry": "Clean and profile your data: upload CSV or Excel, convert headers to snake_case, remove duplicate rows, fill missing values (0 or N/A), trim whitespace, and view row count, column types, and missing value counts.",
        "desc_merge": "Combine two files (Main and Reference) by choosing which columns to match. Select one or many sheets from the Main Excel; the merged file keeps the same sheet names. Join is case-insensitive (e.g. cabri = CABRI) and duplicate full rows are kept once.",
        "desc_logistics": "Calculate demurrage or penalty fees: pick Start and End date columns, set free days and daily fee. The tool adds Days_Stayed and Total_Penalty (charged only when stay exceeds free days).",
        "desc_batch": "Splitter: upload one large file and split it by a column (e.g. Shipping Line) into multiple Excel files, then download as one ZIP. Aggregator: upload multiple Excel files and combine them into one master file with a Source_File column.",
        "desc_audit": "ISO 6346 Validator: check container numbers and list only invalid ones. Fuzzy Matcher: compare two files on a text column with a similarity threshold. Deep Diff: compare two datasets and see detailed differences.",
        "desc_pdf": "Extract all tables from a PDF into a single DataFrame and download as Excel.",
        "please_upload": "Please upload a file first.",
        "language": "Language",
    },
    "ar": {
        "app_title": "PortOps: محرك بيانات اللوجستيات",
        "nav_laundry": "غسيل البيانات",
        "nav_merge": "دمج ذكي",
        "nav_batch": "عمليات دفعة",
        "nav_logistics": "حساب اللوجستيات",
        "nav_audit": "أدوات التدقيق",
        "nav_pdf": "فتح PDF",
        "title_laundry": "غسيل البيانات (المنظّف)",
        "title_merge": "دمج ذكي (المدمج)",
        "title_logistics": "حساب اللوجستيات (المحاسب)",
        "title_batch": "عمليات دفعة (توفير الوقت)",
        "title_audit": "أدوات التدقيق (المفتش)",
        "title_pdf": "فتح PDF (المستخرج)",
        "desc_laundry": "تنظيف البيانات وملف التعريف: رفع CSV أو Excel، تحويل العناوين إلى snake_case، إزالة الصفوف المكررة، تعبئة القيم المفقودة (0 أو N/A)، قص المسافات، وعرض عدد الصفوف ونوع الأعمدة وعدد القيم المفقودة.",
        "desc_merge": "دمج ملفين (رئيسي ومرجعي) باختيار الأعمدة المطابقة. اختر ورقة أو عدة أوراق من ملف Excel الرئيسي؛ الملف المدمج يحافظ على أسماء الأوراق. الربط غير حساس لحالة الأحرف (مثلاً cabri = CABRI) والصفوف المكررة الكاملة تظهر مرة واحدة.",
        "desc_logistics": "حساب رسوم التأخير أو الغرامات: اختر أعمدة تاريخ البداية والنهاية، وحدد الأيام المجانية والرسم اليومي. الأداة تضيف أيام البقاء والغرامة الإجمالية (تُحسب فقط عند تجاوز الأيام المجانية).",
        "desc_batch": "المقسم: رفع ملف كبير وتقسيمه حسب عمود (مثلاً خط الشحن) إلى عدة ملفات Excel وتنزيلها كملف ZIP واحد. المجمّع: رفع عدة ملفات Excel ودمجها في ملف رئيسي واحد مع عمود مصدر الملف.",
        "desc_audit": "التحقق من ISO 6346: التحقق من أرقام الحاويات وعرض غير الصالحة فقط. المطابق التقريبي: مقارنة ملفين على عمود نصي بحد تشابه. المقارنة العميقة: مقارنة مجموعتي بيانات وعرض الفروقات.",
        "desc_pdf": "استخراج كل الجداول من PDF إلى جدول بيانات واحد وتنزيلها كملف Excel.",
        "please_upload": "يرجى رفع ملف أولاً.",
        "language": "اللغة",
    },
}


def _lang():
    """Current UI language from session state (en or ar)."""
    return st.session_state.get(KEY_LANG, "en")


def t(key: str) -> str:
    """Return translated string for current language. Fallback to English if key missing."""
    lang = _lang()
    return TRANSLATIONS.get(lang, TRANSLATIONS["en"]).get(key, TRANSLATIONS["en"].get(key, key))


def _ensure_session_state():
    """Initialize session state keys for dataframes and language if not present."""
    if KEY_LANG not in st.session_state:
        st.session_state[KEY_LANG] = "en"
    for key in (
        KEY_LAUNDRY_DF, KEY_MERGE_MAIN, KEY_MERGE_REF, KEY_MERGE_RESULT,
        KEY_LOGISTICS_DF, KEY_BATCH_SPLIT_DF, KEY_BATCH_AGG_DF,
        KEY_AUDIT_ISO_DF, KEY_AUDIT_FUZZ_A, KEY_AUDIT_FUZZ_B, KEY_PDF_DF,
    ):
        if key not in st.session_state:
            st.session_state[key] = None


# ---------------------------------------------------------------------------
# Data loading helpers
# ---------------------------------------------------------------------------

def load_csv_or_excel(uploaded_file) -> Optional[pd.DataFrame]:
    """
    Load a single CSV or Excel file from an UploadedFile into a DataFrame.
    Returns None on failure or invalid type.
    """
    if uploaded_file is None:
        return None
    try:
        name = (uploaded_file.name or "").lower()
        if name.endswith(".csv"):
            return pd.read_csv(uploaded_file)
        if name.endswith(".xlsx") or name.endswith(".xls"):
            return pd.read_excel(uploaded_file)
    except Exception:
        pass
    return None


def _normalize_str_series(s: pd.Series) -> pd.Series:
    """Normalize a series for case-insensitive comparison: strings to lower."""
    if s.dtype == object or (hasattr(s.dtype, "name") and s.dtype.name == "string"):
        return s.astype(str).str.lower()
    return s


def _dedupe_rows_case_insensitive(df: pd.DataFrame) -> pd.DataFrame:
    """
    Remove duplicate rows treating strings as case-insensitive (e.g. 'cabri' and 'CABRI' are the same).
    Keeps first occurrence; original casing is preserved in output.
    """
    if df.empty:
        return df
    normalized = df.copy()
    for c in normalized.columns:
        if normalized[c].dtype == object or getattr(normalized[c].dtype, "name", None) == "string":
            normalized[c] = normalized[c].astype(str).str.lower()
    keep_mask = ~normalized.duplicated(keep="first")
    return df.loc[keep_mask].reset_index(drop=True)


def load_file_as_sheets(uploaded_file):
    """
    Load uploaded file as a dict of sheet_name -> DataFrame.
    - Excel: returns all sheets (sheet_name -> df).
    - CSV: returns {"Data": single DataFrame}.
    Returns None on failure.
    """
    if uploaded_file is None:
        return None
    try:
        name = (uploaded_file.name or "").lower()
        if name.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
            return {"Data": df} if df is not None else None
        if name.endswith(".xlsx") or name.endswith(".xls"):
            all_sheets = pd.read_excel(uploaded_file, sheet_name=None)
            return dict(all_sheets) if all_sheets else None
    except Exception:
        pass
    return None


def to_snake_case(s: str) -> str:
    """Convert a string to snake_case (e.g. 'Ship Name' -> 'ship_name')."""
    s = re.sub(r"[^\w\s]", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    s = re.sub(r"\s", "_", s).lower()
    return s or "column"


# ---------------------------------------------------------------------------
# ISO 6346 check digit (official algorithm for container numbers)
# ---------------------------------------------------------------------------

# Letter-to-number mapping; multiples of 11 are skipped (11, 22, 33).
_ISO6346_LETTER_MAP = {
    "A": 10, "B": 12, "C": 13, "D": 14, "E": 15, "F": 16, "G": 17, "H": 18,
    "I": 19, "J": 20, "K": 21, "L": 23, "M": 24, "N": 25, "O": 26, "P": 27,
    "Q": 28, "R": 29, "S": 30, "T": 31, "U": 32, "V": 34, "W": 35, "X": 36,
    "Y": 37, "Z": 38,
}


def _iso6346_char_value(c: str) -> Optional[int]:
    """Return numeric value for one character (letter or digit) per ISO 6346."""
    if not c or len(c) != 1:
        return None
    if c.isdigit():
        return int(c)
    return _ISO6346_LETTER_MAP.get(c.upper())


def iso6346_is_valid(container_number: str) -> bool:
    """
    Validate container number using ISO 6346 check digit.
    Expects 11 characters: 4 letters + 6 digits + 1 check digit.
    Returns True only if the check digit matches.
    """
    if not container_number or not isinstance(container_number, str):
        return False
    # Normalize: alphanumeric only, uppercase
    raw = re.sub(r"[^A-Za-z0-9]", "", str(container_number)).upper()
    if len(raw) != 11:
        return False
    # First 10 characters contribute to the check digit
    total = 0
    for i, char in enumerate(raw[:10]):
        val = _iso6346_char_value(char)
        if val is None:
            return False
        total += val * (2 ** i)
    # Check digit: remainder when divided by 11; if 10, use 0
    expected_check = total % 11
    if expected_check == 10:
        expected_check = 0
    actual_check = raw[10]
    if not actual_check.isdigit():
        return False
    return int(actual_check) == expected_check


# ---------------------------------------------------------------------------
# 1. Data Laundry (The Cleaner)
# ---------------------------------------------------------------------------

def page_data_laundry():
    """Data cleaning and profiling: upload CSV/Excel, snake_case, dedup, fill missing, trim, stats."""
    st.header(t("title_laundry"))
    st.caption(t("desc_laundry"))
    _ensure_session_state()

    uploaded = st.file_uploader(
        "Upload CSV or Excel",
        type=["csv", "xlsx", "xls"],
        key="laundry_upload",
    )
    if uploaded is None:
        st.info(t("please_upload"))
        return

    df = load_csv_or_excel(uploaded)
    if df is None:
        st.error("Could not load the file. Ensure it is a valid CSV or Excel.")
        return

    st.session_state[KEY_LAUNDRY_DF] = df.copy()
    df = st.session_state[KEY_LAUNDRY_DF]

    # ---- Stats (row count, column types, missing count) ----
    st.subheader("Profile")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.metric("Rows", len(df))
    with c2:
        st.metric("Columns", len(df.columns))
    with c3:
        missing = df.isna().sum().sum()
        st.metric("Missing values", int(missing))
    st.caption("Column types")
    st.dataframe(pd.DataFrame({
        "column": df.columns,
        "dtype": [str(df[c].dtype) for c in df.columns],
        "missing": df.isna().sum().values,
    }), use_container_width=True)

    # ---- Options ----
    snake_headers = st.checkbox("Convert headers to snake_case", value=False)
    if snake_headers:
        new_cols = [to_snake_case(str(c)) for c in df.columns]
        df.columns = new_cols
        st.session_state[KEY_LAUNDRY_DF] = df
        st.success("Headers converted to snake_case.")

    st.subheader("Tools")
    # Remove duplicates (simple: subset=None, keep='first')
    if st.button("Remove Duplicates (entire row)"):
        before = len(df)
        df = df.drop_duplicates(keep="first")
        st.session_state[KEY_LAUNDRY_DF] = df
        st.success(f"Removed {before - len(df)} duplicate row(s).")

    # Fill missing
    fill_opt = st.radio(
        "Fill missing values with",
        ["None (skip)", "0", "N/A"],
        horizontal=True,
        key="laundry_fill",
    )
    if st.button("Apply Fill Missing"):
        if fill_opt == "0":
            df = df.fillna(0)
        elif fill_opt == "N/A":
            df = df.fillna("N/A")
        if fill_opt != "None (skip)":
            st.session_state[KEY_LAUNDRY_DF] = df
            st.success("Missing values filled.")

    # Trim whitespace (object/string columns)
    if st.button("Trim Whitespace"):
        for col in df.select_dtypes(include=["object"]).columns:
            df[col] = df[col].astype(str).str.strip()
        st.session_state[KEY_LAUNDRY_DF] = df
        st.success("Whitespace trimmed.")

    st.subheader("Current data")
    st.dataframe(st.session_state[KEY_LAUNDRY_DF], use_container_width=True)

    # Download
    buf = io.BytesIO()
    st.session_state[KEY_LAUNDRY_DF].to_csv(buf, index=False)
    st.download_button(
        "Download as CSV",
        data=buf.getvalue(),
        file_name="portops_laundry_output.csv",
        mime="text/csv",
        key="laundry_dl",
    )


# ---------------------------------------------------------------------------
# 2. Smart Merge (The Integrator)
# ---------------------------------------------------------------------------

def page_smart_merge():
    """
    Left join Main file (one or many sheets) with Reference file (one sheet).
    - Choose which column(s) in File A match which column(s) in File B (multi-column join).
    - Choose one or many sheets from Main Excel; Reference = one sheet.
    - Merged Excel has one sheet per selected Main sheet, same sheet names.
    """
    st.header(t("title_merge"))
    st.caption(t("desc_merge"))
    _ensure_session_state()

    col_a, col_b = st.columns(2)
    with col_a:
        main_file = st.file_uploader("Main File (File A)", type=["csv", "xlsx", "xls"], key="merge_main")
    with col_b:
        ref_file = st.file_uploader("Reference File (File B)", type=["csv", "xlsx", "xls"], key="merge_ref")

    if main_file is None:
        st.info(t("please_upload"))
        return
    main_sheets = load_file_as_sheets(main_file)
    if main_sheets is None or not main_sheets:
        st.error("Could not load Main File.")
        return
    main_sheet_names = list(main_sheets.keys())

    if ref_file is None:
        st.info(t("please_upload"))
        return
    ref_sheets = load_file_as_sheets(ref_file)
    if ref_sheets is None or not ref_sheets:
        st.error("Could not load Reference File.")
        return
    ref_sheet_names = list(ref_sheets.keys())

    # ---- Sheet selection ----
    st.subheader("Sheet selection")
    selected_main_sheets = st.multiselect(
        "Main File (A): select one or more sheets to merge",
        options=main_sheet_names,
        default=main_sheet_names[0:1] if main_sheet_names else [],
        key="merge_main_sheets",
    )
    if not selected_main_sheets:
        st.warning("Select at least one sheet from Main File.")
        return

    ref_sheet = st.selectbox(
        "Reference File (B): select one sheet (used for all main sheets)",
        options=ref_sheet_names,
        key="merge_ref_sheet",
    )
    df_ref = ref_sheets[ref_sheet]

    # ---- Column mapping: which column in A matches which in B ----
    st.subheader("Column mapping (join keys)")
    st.caption("Choose which column(s) in File A match which column(s) in File B. Order must match (1st with 1st, 2nd with 2nd).")
    cols_a = list(main_sheets[selected_main_sheets[0]].columns)
    cols_b = list(df_ref.columns)
    num_pairs = st.number_input("Number of key column pairs", min_value=1, max_value=min(len(cols_a), len(cols_b), 10), value=1, step=1, key="merge_num_pairs")
    left_on = []
    right_on = []
    for i in range(int(num_pairs)):
        c1, c2 = st.columns(2)
        with c1:
            left_on.append(st.selectbox(f"File A column (pair {i+1})", options=cols_a, key=f"merge_left_{i}"))
        with c2:
            right_on.append(st.selectbox(f"File B column (pair {i+1})", options=cols_b, key=f"merge_right_{i}"))

    if st.button("Merge (combine both files, case-insensitive match & dedup)"):
        result_sheets = {}
        for sh_name in selected_main_sheets:
            df_main = main_sheets[sh_name].copy()
            df_ref_copy = df_ref.copy()
            # Temporary normalized key columns for case-insensitive join (e.g. "cabri" = "CABRI")
            tmp_left = [f"_merge_key_{i}" for i in range(len(left_on))]
            tmp_right = [f"_merge_key_{i}" for i in range(len(right_on))]
            for i, (la, ra) in enumerate(zip(left_on, right_on)):
                df_main[tmp_left[i]] = df_main[la].astype(str).str.lower()
                df_ref_copy[tmp_right[i]] = df_ref_copy[ra].astype(str).str.lower()
            # Outer join: include rows from both files; match on normalized keys
            merged = pd.merge(
                df_main, df_ref_copy, left_on=tmp_left, right_on=tmp_right, how="outer", suffixes=("", "_ref")
            )
            merged = merged.drop(columns=[c for c in tmp_left if c in merged.columns])
            # Merge the two key columns (Main and Ref) into one column, named after Main File column
            for la, ra in zip(left_on, right_on):
                ref_col = None
                for c in merged.columns:
                    if c == ra or c == ra + "_ref":
                        ref_col = c
                        break
                if ref_col is None or ref_col == la:
                    continue
                if la in merged.columns:
                    merged[la] = merged[la].fillna(merged[ref_col])
                else:
                    merged[la] = merged[ref_col]
                merged = merged.drop(columns=[ref_col])
            # Remove duplicate full rows (case-insensitive): same entire row in both → keep once
            merged = _dedupe_rows_case_insensitive(merged)
            result_sheets[sh_name] = merged
        st.session_state[KEY_MERGE_RESULT] = result_sheets
        total_rows = sum(len(d) for d in result_sheets.values())
        st.success(f"Merged {len(result_sheets)} sheet(s), {total_rows} total rows (case-insensitive keys; full-row dedup).")

    result = st.session_state.get(KEY_MERGE_RESULT)
    if result is None:
        return

    # result is dict sheet_name -> DataFrame (one or many sheets)
    is_multi = len(result) > 1
    first_df = next(iter(result.values()))
    all_cols = list(first_df.columns)

    st.subheader("Choose columns for merged file")
    selected_cols = st.multiselect(
        "Select columns to include (default: all)",
        options=all_cols,
        default=all_cols,
        key="merge_col_picker",
    )
    if not selected_cols:
        st.warning("Select at least one column.")
        return

    result_filtered = {name: df[selected_cols].copy() for name, df in result.items()}

    if is_multi:
        sheet_to_preview = st.selectbox("Preview sheet", options=list(result_filtered.keys()), key="merge_preview_sheet")
        st.subheader("Merged result")
        st.dataframe(result_filtered[sheet_to_preview], use_container_width=True)
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            for sh_name, df in result_filtered.items():
                df.to_excel(writer, sheet_name=sh_name[:31], index=False)
        buf.seek(0)
        st.download_button(
            "Download merged Excel (multiple sheets)",
            data=buf.getvalue(),
            file_name="portops_merge_output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="merge_dl",
        )
    else:
        single = result_filtered[next(iter(result_filtered))]
        st.subheader("Merged result")
        st.dataframe(single, use_container_width=True)
        buf_csv = io.BytesIO()
        single.to_csv(buf_csv, index=False)
        st.download_button(
            "Download merged CSV",
            data=buf_csv.getvalue(),
            file_name="portops_merge_output.csv",
            mime="text/csv",
            key="merge_dl_csv",
        )
        buf_xlsx = io.BytesIO()
        single.to_excel(buf_xlsx, index=False, engine="openpyxl")
        st.download_button(
            "Download merged Excel",
            data=buf_xlsx.getvalue(),
            file_name="portops_merge_output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="merge_dl_xlsx",
        )


# ---------------------------------------------------------------------------
# 3. Logistics Calc (The Accountant)
# ---------------------------------------------------------------------------

def page_logistics_calc():
    """Demurrage/fees: start/end date columns, free days, daily fee; add Days_Stayed and Total_Penalty."""
    st.header(t("title_logistics"))
    st.caption(t("desc_logistics"))
    _ensure_session_state()

    uploaded = st.file_uploader("Upload file", type=["csv", "xlsx", "xls"], key="logistics_upload")
    if uploaded is None:
        st.info(t("please_upload"))
        return

    df = load_csv_or_excel(uploaded)
    if df is None:
        st.error("Could not load the file.")
        return

    st.session_state[KEY_LOGISTICS_DF] = df.copy()
    df = st.session_state[KEY_LOGISTICS_DF]

    start_col = st.selectbox("Start Date column", options=list(df.columns), key="log_start_col")
    end_col = st.selectbox("End Date column", options=list(df.columns), key="log_end_col")
    free_days = st.number_input("Free Days", min_value=0, value=0, step=1, key="log_free_days")
    daily_fee = st.number_input("Daily Fee", min_value=0.0, value=0.0, step=0.01, format="%.2f", key="log_daily_fee")

    if st.button("Calculate Demurrage / Penalty"):
        df = st.session_state[KEY_LOGISTICS_DF].copy()
        try:
            df["_start_dt"] = pd.to_datetime(df[start_col], errors="coerce")
            df["_end_dt"] = pd.to_datetime(df[end_col], errors="coerce")
        except Exception as e:
            st.error(f"Date conversion failed: {e}")
            return
        df["Duration"] = (df["_end_dt"] - df["_start_dt"]).dt.days
        df["Days_Stayed"] = df["Duration"]
        # Penalty only when duration > free_days
        excess = (df["Duration"] - free_days).clip(lower=0)
        df["Total_Penalty"] = (excess * daily_fee).round(2)
        df = df.drop(columns=["_start_dt", "_end_dt"])
        st.session_state[KEY_LOGISTICS_DF] = df
        st.success("Calculated. Columns added: Days_Stayed, Total_Penalty.")

    st.subheader("Result")
    st.dataframe(st.session_state[KEY_LOGISTICS_DF], use_container_width=True)
    buf = io.BytesIO()
    st.session_state[KEY_LOGISTICS_DF].to_csv(buf, index=False)
    st.download_button(
        "Download result CSV",
        data=buf.getvalue(),
        file_name="portops_logistics_output.csv",
        mime="text/csv",
        key="logistics_dl",
    )


# ---------------------------------------------------------------------------
# 4. Batch Ops (The Time Saver)
# ---------------------------------------------------------------------------

def page_batch_ops():
    """Tab A: Split one file by column into multiple Excels in one ZIP. Tab B: Concatenate Excels with Source_File."""
    st.header(t("title_batch"))
    st.caption(t("desc_batch"))
    _ensure_session_state()

    tab_split, tab_agg = st.tabs(["Splitter", "Aggregator"])

    with tab_split:
        st.subheader("Splitter")
        split_file = st.file_uploader("Upload file to split", type=["csv", "xlsx", "xls"], key="batch_split_file")
        if split_file is not None:
            df = load_csv_or_excel(split_file)
            if df is not None:
                st.session_state[KEY_BATCH_SPLIT_DF] = df
                split_col = st.selectbox(
                    "Split by column (unique values)",
                    options=list(df.columns),
                    key="batch_split_col",
                )
                if st.button("Split and download ZIP", key="batch_split_btn"):
                    zip_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for val in df[split_col].dropna().unique().astype(str):
                            sub = df[df[split_col].astype(str) == val]
                            out = io.BytesIO()
                            sub.to_excel(out, index=False)
                            zf.writestr(f"{split_col}_{val}.xlsx", out.getvalue())
                    zip_buf.seek(0)
                    st.download_button(
                        "Download ZIP",
                        data=zip_buf.getvalue(),
                        file_name="portops_split_output.zip",
                        mime="application/zip",
                        key="batch_split_dl",
                    )
            else:
                st.error("Could not load file.")
        else:
            st.info(t("please_upload"))

    with tab_agg:
        st.subheader("Aggregator")
        agg_files = st.file_uploader(
            "Upload multiple Excel files",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key="batch_agg_files",
        )
        if agg_files:
            if st.button("Concatenate", key="batch_agg_btn"):
                frames = []
                for f in agg_files:
                    d = pd.read_excel(f)
                    d["Source_File"] = f.name
                    frames.append(d)
                master = pd.concat(frames, ignore_index=True)
                st.session_state[KEY_BATCH_AGG_DF] = master
                st.success(f"Combined {len(agg_files)} files into {len(master)} rows.")
            result = st.session_state.get(KEY_BATCH_AGG_DF)
            if result is not None:
                st.dataframe(result, use_container_width=True)
                buf = io.BytesIO()
                result.to_excel(buf, index=False)
                st.download_button(
                    "Download Master Excel",
                    data=buf.getvalue(),
                    file_name="portops_aggregator_master.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="batch_agg_dl",
                )
        else:
            st.info("Please upload one or more Excel files.")


# ---------------------------------------------------------------------------
# 5. Audit Tools (The Inspector)
# ---------------------------------------------------------------------------

def page_audit_tools():
    """Tab A: ISO 6346 container validator (show only invalid). Tab B: Fuzzy matcher. Tab C: Deep Diff."""
    st.header(t("title_audit"))
    st.caption(t("desc_audit"))
    _ensure_session_state()

    tab_iso, tab_fuzz, tab_diff = st.tabs(["ISO 6346 Validator", "Fuzzy Matcher", "Deep Diff"])

    with tab_iso:
        st.subheader("ISO 6346 Validator")
        iso_file = st.file_uploader("Upload file with container numbers", type=["csv", "xlsx", "xls"], key="audit_iso_file")
        if iso_file is not None:
            df = load_csv_or_excel(iso_file)
            if df is not None:
                container_col = st.selectbox(
                    "Container Number column",
                    options=list(df.columns),
                    key="audit_iso_col",
                )
                if st.button("Validate (show invalid only)", key="audit_iso_btn"):
                    series = df[container_col].astype(str)
                    invalid_mask = ~series.apply(iso6346_is_valid)
                    invalid_df = df[invalid_mask]
                    st.session_state[KEY_AUDIT_ISO_DF] = invalid_df
                    st.caption(f"Invalid container numbers: {len(invalid_df)}")
                result = st.session_state.get(KEY_AUDIT_ISO_DF)
                if result is not None and len(result) > 0:
                    st.dataframe(result, use_container_width=True)
                    buf = io.BytesIO()
                    result.to_csv(buf, index=False)
                    st.download_button(
                        "Download invalid list CSV",
                        data=buf.getvalue(),
                        file_name="portops_invalid_containers.csv",
                        mime="text/csv",
                        key="audit_iso_dl",
                    )
                elif result is not None and len(result) == 0:
                    st.success("No invalid container numbers found.")
            else:
                st.error("Could not load file.")
        else:
            st.info("Please upload a file with a container number column.")

    with tab_fuzz:
        st.subheader("Fuzzy Matcher")
        fa = st.file_uploader("File A (reference list)", type=["csv", "xlsx", "xls"], key="audit_fuzz_fa")
        fb = st.file_uploader("File B (to match)", type=["csv", "xlsx", "xls"], key="audit_fuzz_fb")
        threshold = st.slider("Similarity threshold (%)", 80, 100, 90, key="audit_fuzz_thresh") / 100.0
        if fa and fb:
            df_a = load_csv_or_excel(fa)
            df_b = load_csv_or_excel(fb)
            if df_a is not None and df_b is not None:
                col_a = st.selectbox("Text column (File A)", options=list(df_a.columns), key="audit_fuzz_col_a")
                col_b = st.selectbox("Text column (File B)", options=list(df_b.columns), key="audit_fuzz_col_b")
                if st.button("Run fuzzy match", key="audit_fuzz_btn"):
                    choices = df_a[col_a].dropna().astype(str).unique().tolist()
                    matches = []
                    for idx, row in df_b.iterrows():
                        val_b = str(row[col_b]) if pd.notna(row[col_b]) else ""
                        if not val_b:
                            continue
                        res = process.extractOne(val_b, choices)
                        if res and res[1] >= threshold * 100:  # extractOne returns score 0-100
                            matches.append({
                                "File_B_Value": val_b,
                                "File_A_Match": res[0],
                                "Score": res[1],
                            })
                    match_df = pd.DataFrame(matches)
                    st.dataframe(match_df, use_container_width=True)
                    if len(match_df) > 0:
                        buf = io.BytesIO()
                        match_df.to_csv(buf, index=False)
                        st.download_button(
                            "Download matches CSV",
                            data=buf.getvalue(),
                            file_name="portops_fuzzy_matches.csv",
                            mime="text/csv",
                            key="audit_fuzz_dl",
                        )
            else:
                st.error("Could not load one or both files.")
        else:
            st.info("Upload File A and File B, then select text columns.")

    with tab_diff:
        st.subheader("Deep Diff")
        diff_a = st.file_uploader("Dataset A", type=["csv", "xlsx", "xls"], key="audit_diff_a")
        diff_b = st.file_uploader("Dataset B", type=["csv", "xlsx", "xls"], key="audit_diff_b")
        if diff_a and diff_b:
            da = load_csv_or_excel(diff_a)
            db = load_csv_or_excel(diff_b)
            if da is not None and db is not None:
                if st.button("Compare (Deep Diff)", key="audit_diff_btn"):
                    # Compare as dicts (e.g. records) for meaningful diff
                    d1 = da.to_dict("records")
                    d2 = db.to_dict("records")
                    diff = DeepDiff(d1, d2, ignore_order=False)
                    st.text(str(diff))
            else:
                st.error("Could not load one or both files.")
        else:
            st.info("Upload two datasets to compare.")


# ---------------------------------------------------------------------------
# 6. PDF Unlocker (The Extractor)
# ---------------------------------------------------------------------------

def page_pdf_unlocker():
    """Extract tables from PDF with pdfplumber; output as downloadable Excel."""
    st.header(t("title_pdf"))
    st.caption(t("desc_pdf"))
    _ensure_session_state()

    pdf_file = st.file_uploader("Upload PDF", type=["pdf"], key="pdf_upload")
    if pdf_file is None:
        st.info(t("please_upload"))
        return

    if st.button("Extract tables", key="pdf_extract_btn"):
        try:
            all_tables = []
            with pdfplumber.open(pdf_file) as pdf:
                for page in pdf.pages:
                    tables = page.extract_tables()
                    if tables:
                        for tab in tables:
                            if tab and len(tab) > 0:
                                n_cols = len(tab[0]) if tab[0] is not None else 0
                                headers = tab[0] if (tab[0] is not None and n_cols > 0) else [f"Col_{i}" for i in range(n_cols)]
                                all_tables.append(pd.DataFrame(tab[1:], columns=headers))
            if all_tables:
                df = pd.concat(all_tables, ignore_index=True)
                st.session_state[KEY_PDF_DF] = df
                st.success(f"Extracted {len(df)} rows from {len(all_tables)} table(s).")
            else:
                st.warning("No tables found in the PDF.")
                st.session_state[KEY_PDF_DF] = None
        except Exception as e:
            st.error(f"Extraction failed: {e}")
            st.session_state[KEY_PDF_DF] = None

    result = st.session_state.get(KEY_PDF_DF)
    if result is not None:
        st.dataframe(result, use_container_width=True)
        buf = io.BytesIO()
        result.to_excel(buf, index=False)
        st.download_button(
            "Download as Excel",
            data=buf.getvalue(),
            file_name="portops_pdf_tables.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="pdf_dl",
        )


# ---------------------------------------------------------------------------
# Main app: sidebar navigation + page router
# ---------------------------------------------------------------------------

def main():
    st.set_page_config(page_title="PortOps: Logistics Data Engine", layout="wide")
    _ensure_session_state()
    st.title(t("app_title"))

    with st.sidebar:
        lang_options = ["en", "ar"]
        current = st.session_state.get(KEY_LANG, "en")
        try:
            lang_index = lang_options.index(current)
        except ValueError:
            lang_index = 0
        st.selectbox(
            t("language"),
            options=lang_options,
            format_func=lambda x: "English" if x == "en" else "العربية",
            index=lang_index,
            key=KEY_LANG,
        )
        nav_items = [
            t("nav_laundry"),
            t("nav_merge"),
            t("nav_logistics"),
            t("nav_batch"),
            t("nav_audit"),
            t("nav_pdf"),
        ]
        page = option_menu(
            "Navigation",
            nav_items,
            icons=["droplet", "arrow-left-right", "calculator", "collection", "search", "file-pdf"],
            default_index=0,
        )

    if page == t("nav_laundry"):
        page_data_laundry()
    elif page == t("nav_merge"):
        page_smart_merge()
    elif page == t("nav_logistics"):
        page_logistics_calc()
    elif page == t("nav_batch"):
        page_batch_ops()
    elif page == t("nav_audit"):
        page_audit_tools()
    elif page == t("nav_pdf"):
        page_pdf_unlocker()


if __name__ == "__main__":
    main()
