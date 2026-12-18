"""
========================================================================================
PAN INDIA MIS to PAN INDIA TCS Reconciliation Script
========================================================================================
Performs an automated data reconciliation between:
  1. PAN India TCS (Primary Key: TCS Application ID / TCS Applicantion ID / APPLICATION ID)
  2. PAN India MIS Manual (Primary Key: TCS ID / Application ID)

Performs a full outer merge, handles missing values, cleans numeric and date types,
and exports a single formatted Excel workbook with exactly three sheets:
  - Sheet 1: 'Matching' - IDs present in both files with critical columns side-by-side
                          (suffixes '_TCS' and '_MIS' for overlapping columns).
  - Sheet 2: 'Missing in MIS' - IDs in PAN India TCS but missing in MIS (only TCS columns).
  - Sheet 3: 'Missing in TCS' - IDs in MIS file but missing in PAN India TCS (only MIS columns).
========================================================================================
"""

import os
import sys
import glob
import re
import argparse
import warnings
from datetime import date, datetime
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Suppress minor openpyxl & pandas styling warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
warnings.filterwarnings("ignore", category=FutureWarning)


# ======================================================================================
# 1. FILE & HEADER DETECTION HELPERS
# ======================================================================================
def find_matching_file(patterns, base_dir=".", exclude_keywords=None):
    """Finds the first existing file matching any glob pattern, respecting exclusions."""
    if exclude_keywords is None:
        exclude_keywords = []

    for pattern in patterns:
        matches = glob.glob(os.path.join(base_dir, pattern))
        valid_matches = []
        for m in matches:
            bname = os.path.basename(m).lower()
            if bname.startswith("~$") or "reconciliation" in bname or "result" in bname:
                continue
            if any(ex.lower() in bname for ex in exclude_keywords):
                continue
            valid_matches.append(m)

        if valid_matches:
            return valid_matches[0]
    return None


def select_best_sheet(xl, file_role="TCS"):
    """Picks the primary data worksheet (e.g. Month tracker 'Oct 2026' or 'TAB1')."""
    sheet_names = xl.sheet_names
    if len(sheet_names) == 1:
        return sheet_names[0]

    month_keywords = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec', '202']
    skip_keywords = ['pivot', 'summary', 'cheque', 'pdd', 'rcs', 'bcs', 'login & sanction']

    # 1. Check for month-year pattern sheets (e.g. 'Oct 2026')
    for s in sheet_names:
        s_lower = s.lower().strip()
        if any(m in s_lower for m in month_keywords) and not any(sk in s_lower for sk in skip_keywords):
            return s

    # 2. Check for role-specific tab names
    for s in sheet_names:
        s_lower = s.lower().strip()
        if any(k in s_lower for k in ['tab1', 'status', 'master', 'data', 'tracker', 'pan india']):
            if not any(sk in s_lower for sk in skip_keywords):
                return s

    # 3. Fallback: inspect sheets with most rows that aren't pivot/summary
    best_sheet = sheet_names[0]
    max_rows = -1
    for s in sheet_names:
        s_lower = s.lower().strip()
        if any(sk in s_lower for sk in ['pivot', 'summary', 'cheque']):
            continue
        try:
            ws = xl.book[s]
            if ws.max_row > max_rows:
                max_rows = ws.max_row
                best_sheet = s
        except Exception:
            continue

    return best_sheet


def detect_header_row_and_load(filepath, file_role="TCS", preferred_sheet=None):
    """
    Intelligently identifies the worksheet and true header row in an Excel/CSV file.
    Tolerates top metadata banners, title rows, and typos like 'Applicantion' instead of 'Application'.
    """
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: '{filepath}'")

    is_excel = filepath.lower().endswith(('.xlsx', '.xls', '.xlsm'))

    if not is_excel:
        preview = pd.read_csv(filepath, header=None, nrows=30)
        header_row = _find_best_header_in_preview(preview)
        df = pd.read_csv(filepath, header=header_row)
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how='all').reset_index(drop=True)
        return df, "CSV", header_row

    xl = pd.ExcelFile(filepath)
    if preferred_sheet and preferred_sheet in xl.sheet_names:
        selected_sheet = preferred_sheet
    else:
        selected_sheet = select_best_sheet(xl, file_role=file_role)

    preview = pd.read_excel(filepath, sheet_name=selected_sheet, header=None, nrows=30)
    header_row = _find_best_header_in_preview(preview)

    # Load dataset with identified header row
    df = pd.read_excel(filepath, sheet_name=selected_sheet, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how='all').reset_index(drop=True)
    return df, selected_sheet, header_row


def _find_best_header_in_preview(preview_df):
    """Finds row index that contains column headers."""
    best_row = 0
    max_score = -1

    for idx, row in preview_df.iterrows():
        row_vals = [str(v).strip().upper() for v in row if pd.notna(v) and str(v).strip() != '']
        if len(row_vals) < 3:
            continue

        # Check for Primary Key indicators (including 'APPLICANTION' typo)
        has_id = any(
            re.search(r'TCS.*(?:ID|APP)|APP.*ID|APPLICATION|APPLICANTION', v)
            for v in row_vals
        )
        # Check for core business column names
        core_cols = [
            'REGION', 'BRANCH', 'BRANCH NAME', 'LOCATION', 'STATUS',
            'CURRENT APPLICATION STATUS', 'FINAL STATUS', 'CUSTOMER NAME',
            'APPLICANT NAME', 'LOAN AMOUNT', 'LOGIN LOAN AMOUNT'
        ]
        core_matches = sum(1 for v in row_vals if any(c in v for c in core_cols))

        score = (10 if has_id else 0) + (core_matches * 3) + min(len(row_vals), 50)
        if (has_id or core_matches >= 2) and score > max_score:
            max_score = score
            best_row = idx

    return best_row


def find_column_by_candidates(columns, candidate_names):
    """Finds a column matching candidate names, ignoring case, punctuation, and typos."""
    normalized_cols = {re.sub(r'[^A-Z0-9]', '', str(c).upper()): c for c in columns}

    # 1. Exact alphanumeric match
    for cand in candidate_names:
        norm_cand = re.sub(r'[^A-Z0-9]', '', cand.upper())
        if norm_cand in normalized_cols:
            return normalized_cols[norm_cand]

    # 2. Substring match
    for cand in candidate_names:
        norm_cand = re.sub(r'[^A-Z0-9]', '', cand.upper())
        for norm_col, orig_col in normalized_cols.items():
            if norm_cand in norm_col:
                return orig_col

    # 3. Regex / Typo tolerance for 'Application' vs 'Applicantion'
    for c in columns:
        c_upper = str(c).upper()
        for cand in candidate_names:
            cand_pattern = cand.upper().replace("APPLICATION", "APPLICANT?ION")
            if re.search(cand_pattern, c_upper):
                return c

    return None


def detect_primary_key_column(columns, file_role="TCS"):
    """Specifically identifies the TCS Application ID or TCS ID primary key column."""
    if file_role == "TCS":
        candidates = [
            "TCS Applicantion ID", "TCS Application ID", "TCS Application No",
            "TCS ID", "Application ID", "APPLICATION_ID", "APP ID"
        ]
    else:
        candidates = [
            "TCS ID", "TCS_ID", "Application ID", "TCS Application ID",
            "TCS Applicantion ID", "Application No", "APP ID"
        ]

    matched = find_column_by_candidates(columns, candidates)
    if matched:
        return matched

    # Fallback regex search
    for c in columns:
        c_clean = re.sub(r'[^A-Z0-9]', '', str(c).upper())
        if 'TCS' in c_clean and ('ID' in c_clean or 'APP' in c_clean):
            return c

    for c in columns:
        c_clean = re.sub(r'[^A-Z0-9]', '', str(c).upper())
        if 'APP' in c_clean and 'ID' in c_clean:
            return c

    for c in columns:
        c_clean = re.sub(r'[^A-Z0-9]', '', str(c).upper())
        if c_clean == 'ID' or c_clean.endswith('ID'):
            return c

    return None


# ======================================================================================
# 2. DATA VALUE CLEANING HELPERS
# ======================================================================================
def clean_key_series(series):
    """Standardizes primary keys: strips spaces, uppercases, drops trailing .0 from float conversions."""
    def _clean(val):
        if pd.isna(val) or val is None:
            return ""
        s = str(val).strip()
        if s.lower() in ('nan', 'none', 'nat', '<na>', '-', ''):
            return ""
        if s.endswith('.0'):
            s = s[:-2].strip()
        return re.sub(r'\s+', ' ', s).upper()
    return series.apply(_clean)


def clean_phone_number(val):
    """
    Formats contact numbers cleanly as 10-digit strings.
    If a cell contains multiple contact numbers (delimited or concatenated),
    extracts and separates each 10-digit number with ', '.
    """
    if pd.isna(val) or val is None:
        return ""
    if isinstance(val, float) and not np.isnan(val) and val.is_integer():
        s = str(int(val))
    elif isinstance(val, int):
        s = str(val)
    else:
        s = str(val).strip()

    if s.lower() in ('nan', 'none', 'nat', '<na>', '-', ''):
        return ""
    if s.endswith('.0'):
        s = s[:-2].strip()

    def _normalize_single(digits):
        if len(digits) == 12 and digits.startswith('91'):
            return digits[2:]
        if len(digits) == 11 and digits.startswith('0'):
            return digits[1:]
        return digits

    raw_chunks = re.split(r'[,;/|\r\n&]+', s)
    extracted = []
    seen = set()

    def _add_num(num_str):
        if num_str and num_str not in seen:
            seen.add(num_str)
            extracted.append(num_str)

    for chunk in raw_chunks:
        chunk = chunk.strip()
        if chunk.endswith('.0'):
            chunk = chunk[:-2].strip()
        if not chunk:
            continue
        sub_tokens = re.findall(r'(?<!\d)(?:\+?91[\s\-]?|0)?\d{10}(?!\d)', chunk)
        if len(sub_tokens) >= 2:
            for st_tok in sub_tokens:
                _add_num(_normalize_single(re.sub(r'[^\d]', '', st_tok)))
            continue

        digits = re.sub(r'[^\d]', '', chunk)
        if not digits:
            continue
        if len(digits) >= 20 and len(digits) % 10 == 0:
            for i in range(0, len(digits), 10):
                _add_num(digits[i:i + 10])
        elif len(digits) > 12:
            matches = re.findall(r'(?:91|0)?([6-9]\d{9})', digits)
            if len(matches) >= 2:
                for m in matches:
                    _add_num(m)
            else:
                for i in range(0, len(digits), 10):
                    _add_num(digits[i:i + 10])
        else:
            _add_num(_normalize_single(digits))

    return ", ".join(extracted)


def normalize_dataframe_phones(df, exclude_cols=None):
    """Applies clean_phone_number across any contact/mobile/phone columns in a DataFrame."""
    exclude_set = set(exclude_cols or [])
    for col in df.columns:
        if col in exclude_set:
            continue
        col_upper = str(col).upper()
        if any(k in col_upper for k in ('CONTACT', 'MOBILE', 'PHONE')) and not any(
            bad in col_upper for bad in ('EMAIL', 'STATUS', 'DATE', 'COUNT', 'REMARK', 'TYPE')
        ):
            df[col] = df[col].apply(clean_phone_number)



def format_date_value(val):
    """Safely parses dates into datetime.date objects for DD-MM-YYYY Excel formatting."""
    if pd.isna(val) or val is None:
        return None
    if isinstance(val, pd.Timestamp):
        return val.date()
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if not s or s.lower() in ('nan', 'none', 'nat', '-', 'na', 'n/a'):
        return None
    try:
        num = float(s)
        if 20000 <= num <= 80000:
            return (pd.to_datetime('1899-12-30') + pd.to_timedelta(num, unit='D')).date()
    except (ValueError, TypeError):
        pass
    for fmt in (
        '%d-%m-%Y', '%d/%m/%Y', '%d-%m-%y', '%d/%m/%y',
        '%d-%b-%Y', '%d-%b-%y', '%Y-%m-%d', '%Y/%m/%d',
        '%d %b %Y', '%d %b %y', '%d.%m.%Y', '%d.%m.%y',
    ):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    try:
        return pd.to_datetime(s, dayfirst=True).date()
    except Exception:
        try:
            return pd.to_datetime(s).date()
        except Exception:
            return s


def is_date_column(df, col_name):
    """Return True if a column holds dates by dtype, cell values, or header name."""
    series = df[col_name]
    if pd.api.types.is_datetime64_any_dtype(series):
        return True
    col_clean = re.sub(r'[^a-z0-9]+', ' ', str(col_name).lower()).strip()
    if re.search(r'\b(date|dt)\b', col_clean) and not any(
        bad in col_clean for bad in ('tat', 'days', 'update by', 'updated by', 'count')
    ):
        return True
    sample = series.dropna().head(20)
    if not sample.empty and all(isinstance(v, (pd.Timestamp, datetime, date)) for v in sample):
        return True
    return False


def normalize_dataframe_dates(df, extra_date_cols=None):
    """Convert all detected date columns in a DataFrame to datetime.date objects."""
    date_cols = set(extra_date_cols or [])
    for col in df.columns:
        if col in date_cols or is_date_column(df, col):
            df[col] = df[col].apply(format_date_value)
            date_cols.add(col)
    return date_cols


def clean_numeric_value(val):
    """Converts amounts/numeric values to float, returning NaN if invalid."""
    if pd.isna(val) or val is None:
        return np.nan
    s = str(val).strip().replace(',', '').replace('%', '')
    try:
        return float(s)
    except (ValueError, TypeError):
        return np.nan


def normalize_roi_series(series):
    """
    Normalizes ROI values to percentage points (e.g., 16.75 for 16.75%).
    Detects Excel decimal storage (e.g. 0.1675 -> 16.75) vs whole-number storage (16.75).
    Returns (normalized_series, was_decimal_scaled).
    """
    nums = series.apply(clean_numeric_value)
    valid = nums.dropna()
    valid_pos = valid[valid > 0]
    if not valid_pos.empty and float(valid_pos.median()) <= 1.0:
        return nums * 100.0, True
    return nums, False


# ======================================================================================
# 3. CORE RECONCILIATION WORKFLOW
# ======================================================================================
def reconcile_datasets(tcs_path=None, mis_path=None, output_path=None, sheet_tcs=None, sheet_mis=None):
    print("=" * 80)
    print("      PAN INDIA MIS to PAN INDIA TCS DATA RECONCILIATION")
    print("=" * 80)

    # 1. Discover or validate input file paths
    if tcs_path is None:
        tcs_candidates = [
            '*PAN*India*TCS*.xlsx', '*PAN*India*TCS*.csv',
            '*PAN*TCS*.xlsx', '*PAN*TCS*.csv',
            'PAN_India_TCS.xlsx', 'TCS_Export.xlsx',
            '*TCS*.xlsx', '*TCS*.csv',
            '*Export*.xlsx', '*Site*.xlsx'
        ]
        tcs_path = find_matching_file(tcs_candidates, exclude_keywords=['mis', 'manual'])
        if not tcs_path:
            raise FileNotFoundError(
                "Could not locate 'PAN India TCS' file in current directory.\n"
                "Please place your PAN India TCS Excel file here or pass its path via: --tcs <path>"
            )

    if mis_path is None:
        mis_candidates = [
            '*PAN*India*MIS*.xlsx', '*PAN*India*MIS*.csv',
            '*PAN*MIS*.xlsx', '*PAN*MIS*.csv',
            'PAN_India_MIS.xlsx', 'Manual_PAN_MIS.xlsx',
            '*Manual*.xlsx', '*Manual*.csv',
            '*MIS*.xlsx', '*MIS*.csv'
        ]
        mis_path = find_matching_file(mis_candidates, exclude_keywords=['tcs'])
        if not mis_path:
            raise FileNotFoundError(
                "Could not locate 'PAN India MIS Manual' file in current directory.\n"
                "Please place the PAN India MIS Excel file here or pass its path via: --mis <path>"
            )

    if output_path is None:
        output_path = "Reconciliation_Results.xlsx"

    print(f"\n[1/5] Loading Input Datasets:")
    print(f"      -> PAN India TCS File   : {tcs_path}")
    print(f"      -> PAN India MIS File   : {mis_path}")
    print(f"      -> Output Destination   : {output_path}")

    # 2. Load PAN India TCS with intelligent header detection
    df_tcs, tcs_sheet, tcs_hdr_row = detect_header_row_and_load(tcs_path, file_role="TCS", preferred_sheet=sheet_tcs)
    print(f"      [TCS] Loaded sheet '{tcs_sheet}' (header row {tcs_hdr_row + 1}): {len(df_tcs):,} rows, {len(df_tcs.columns)} cols")

    # 3. Load MIS Manual with intelligent header detection
    df_mis, mis_sheet, mis_hdr_row = detect_header_row_and_load(mis_path, file_role="MIS", preferred_sheet=sheet_mis)
    print(f"      [MIS] Loaded sheet '{mis_sheet}' (header row {mis_hdr_row + 1}): {len(df_mis):,} rows, {len(df_mis.columns)} cols")

    # 4. Identify Primary Key columns
    tcs_pk_col = detect_primary_key_column(df_tcs.columns, file_role="TCS")
    if not tcs_pk_col:
        raise ValueError(f"Could not find primary key 'TCS Application ID' in PAN India TCS file. Available columns: {list(df_tcs.columns)[:15]}")

    mis_pk_col = detect_primary_key_column(df_mis.columns, file_role="MIS")
    if not mis_pk_col:
        raise ValueError(f"Could not find primary key 'TCS ID' in PAN India MIS Manual. Available columns: {list(df_mis.columns)[:15]}")

    print(f"\n[2/5] Primary Key Identification:")
    print(f"      -> PAN India TCS Primary Key Column : '{tcs_pk_col}'")
    print(f"      -> PAN India MIS Primary Key Column : '{mis_pk_col}'")

    # Standardize primary keys for joining
    df_tcs['reco_key'] = clean_key_series(df_tcs[tcs_pk_col])
    df_mis['reco_key'] = clean_key_series(df_mis[mis_pk_col])

    # Filter out empty keys
    df_tcs = df_tcs[df_tcs['reco_key'] != ""].copy()
    df_mis = df_mis[df_mis['reco_key'] != ""].copy()

    # Retain original copies for sheets 2 and 3
    tcs_original_cols = [c for c in df_tcs.columns if c != 'reco_key']
    mis_original_cols = [c for c in df_mis.columns if c != 'reco_key']

    # 5. Perform Full Outer Merge
    print(f"\n[3/5] Performing Full Outer Merge on Application IDs...")
    
    tcs_renamed = {c: f"{c}_TCS" for c in tcs_original_cols}
    mis_renamed = {c: f"{c}_MIS" for c in mis_original_cols}

    df_tcs_prep = df_tcs.rename(columns=tcs_renamed)
    df_mis_prep = df_mis.rename(columns=mis_renamed)

    merged = pd.merge(df_tcs_prep, df_mis_prep, on='reco_key', how='outer', indicator=True)

    # ==================================================================================
    # 6. BUILD SHEET 1: MATCHING (IDs PRESENT IN BOTH FILES)
    # ==================================================================================
    print(f"[4/5] Constructing Three Dedicated Sheets...")
    df_matching_raw = merged[merged['_merge'] == 'both'].copy()

    # Mapping critical columns side-by-side
    critical_pair_definitions = [
        ("Location", ["Location", "RBE LOCATION", "Branch Name", "Branch", "Region"], ["Location", "Branch", "Region"], "text"),
        ("Branch", ["Branch Name", "BRANCH NAME", "Branch", "BRANCH CODE"], ["Branch"], "text"),
        ("Region", ["Region", "STATE"], ["Region"], "text"),
        ("Customer Name", ["Applicant Name (Customer)", "CUSTOMER NAME", "Customer Name"], ["Customer Name", "Applicant Name (Customer)"], "text"),
        ("Applicant Contact No", ["Applicant Contact No (Customer)", "PRIMARY APPLICANT CONTACT NUMBER", "Contact No", "Mobile"], ["Applicant Contact No (Customer)", "Contact No", "Mobile"], "phone"),
        ("Login Loan Amount", ["Login Loan Amount", "LOAN REQUEST AMOUNT", "LOAN AMOUNT"], ["Login Loan Amount", "ATS login Amt"], "currency"),
        ("Current Application Status", ["Current Application Status", "STATUS", "Status"], ["Status", "Current Application Status"], "text"),
        ("Final Status", ["Final Status", "STATUS", "LEVEL"], ["Final Status", "Status"], "text"),
        ("Sanction Volume", ["Sanction Volume", "FINAL SANCTION AMOUNT", "INPRICIPLE AMOUNT"], ["Sanction Volume", "ATS Sanction Amt"], "currency"),
        ("TAT", ["TAT", "Overall TAT", "LOGIN TIME IN DAYS", "Decision - Sanction/ Rejection TAT"], ["TAT", "Overall TAT"], "numeric"),
        ("Decision Date", ["Aham Decision Date", "DATE OF SANCTION", "DATE OF INPRINCIPLE", "Decision Date"], ["Decision Date"], "date"),
        ("Login ROI", ["Login ROI", "ROI", "ROI (%)"], ["Login ROI", "ROI (%)"], "percentage"),
        ("Disbursement Date", ["Disb. Date", "Date of FIRST DISBURSEMENT"], ["Disb. Date"], "date"),
        ("Disbursement Volume", ["Disb. Volume", "TOTAL DISBURSEMENT", "TO BE DISBURSED"], ["Disb. Volume"], "currency"),
        ("Reject Reason", ["Reject Reason", "REJECT REASON"], ["Primary - Reject Reason", "Reject Reason"], "text"),
        ("Remarks", ["Remarks", "REJECT REMARKS"], ["Remarks"], "text"),
    ]

    matching_cols = ['Application ID']
    df_matching = pd.DataFrame()
    df_matching['Application ID'] = df_matching_raw['reco_key']

    used_tcs_cols = set()
    used_mis_cols = set()

    roi_tcs_scaled = False
    roi_mis_scaled = False

    for label, tcs_candidates, mis_candidates, fmt_type in critical_pair_definitions:
        tcs_matched_col = find_column_by_candidates(tcs_original_cols, tcs_candidates)
        mis_matched_col = find_column_by_candidates(mis_original_cols, mis_candidates)

        tcs_alias = f"{label}_TCS"
        mis_alias = f"{label}_MIS"

        if tcs_matched_col and f"{tcs_matched_col}_TCS" in df_matching_raw.columns:
            s_tcs = df_matching_raw[f"{tcs_matched_col}_TCS"]
            used_tcs_cols.add(f"{tcs_matched_col}_TCS")
        else:
            s_tcs = pd.Series("", index=df_matching_raw.index)

        if mis_matched_col and f"{mis_matched_col}_MIS" in df_matching_raw.columns:
            s_mis = df_matching_raw[f"{mis_matched_col}_MIS"]
            used_mis_cols.add(f"{mis_matched_col}_MIS")
        else:
            s_mis = pd.Series("", index=df_matching_raw.index)

        if fmt_type == "phone":
            df_matching[tcs_alias] = s_tcs.apply(clean_phone_number)
            df_matching[mis_alias] = s_mis.apply(clean_phone_number)
        elif fmt_type == "date":
            df_matching[tcs_alias] = s_tcs.apply(format_date_value)
            df_matching[mis_alias] = s_mis.apply(format_date_value)
        elif fmt_type == "percentage":
            df_matching[tcs_alias], roi_tcs_scaled = normalize_roi_series(s_tcs)
            df_matching[mis_alias], roi_mis_scaled = normalize_roi_series(s_mis)
        elif fmt_type in ("currency", "numeric"):
            df_matching[tcs_alias] = s_tcs.apply(clean_numeric_value)
            df_matching[mis_alias] = s_mis.apply(clean_numeric_value)
        else:
            df_matching[tcs_alias] = s_tcs.astype(str).replace(['nan', 'None', '<NA>', 'NaN'], '').str.strip()
            df_matching[mis_alias] = s_mis.astype(str).replace(['nan', 'None', '<NA>', 'NaN'], '').str.strip()

        matching_cols.extend([tcs_alias, mis_alias])

    # Status Alignment & Variance Audit Columns
    def _normalize_stage(val_str):
        u = str(val_str or '').upper().strip()
        if not u or u in ('NAN', 'NONE', '<NA>', '-'):
            return ''
        if any(k in u for k in ('LOAN BOOK', 'DISBURS')):
            return 'DISBURSED'
        if 'SANCTION' in u:
            return 'SANCTIONED'
        if 'REJECT' in u:
            return 'REJECTED'
        if any(k in u for k in ('WIP', 'IN PROGRESS', 'UNDER PROCESS', 'LOGIN', 'CREDIT')):
            return 'WIP'
        if u in ('CURRENT', 'SPILL'):
            return 'COHORT_TAG'
        return u

    def _calc_status_match(row):
        tcs_raw = row.get('Final Status_TCS', '') or row.get('Current Application Status_TCS', '')
        mis_stage_raw = row.get('Final Status_MIS', '')
        mis_curr_raw = row.get('Current Application Status_MIS', '')

        tcs_norm = _normalize_stage(tcs_raw)
        mis_norm = _normalize_stage(mis_stage_raw)

        # If MIS Final Status holds a cohort tag ('Current'/'Spill'), check Current Application Status_MIS as fallback
        if mis_norm == 'COHORT_TAG':
            alt_norm = _normalize_stage(mis_curr_raw)
            if alt_norm and alt_norm != 'COHORT_TAG':
                mis_norm = alt_norm
            else:
                return 'Cohort Label Only (MIS Current/Spill)'

        if not tcs_norm or not mis_norm:
            return 'Pending / Missing'
        if tcs_norm == mis_norm:
            return 'Match'
        return 'Mismatch'

    df_matching['Status_Match_Flag'] = df_matching.apply(_calc_status_match, axis=1)
    df_matching['Loan_Amount_Variance'] = df_matching['Login Loan Amount_TCS'].fillna(0.0) - df_matching['Login Loan Amount_MIS'].fillna(0.0)
    df_matching['Sanction_Volume_Variance'] = df_matching['Sanction Volume_TCS'].fillna(0.0) - df_matching['Sanction Volume_MIS'].fillna(0.0)
    df_matching['Disbursement_Volume_Variance'] = df_matching['Disbursement Volume_TCS'].fillna(0.0) - df_matching['Disbursement Volume_MIS'].fillna(0.0)

    audit_cols = [
        'Status_Match_Flag',
        'Loan_Amount_Variance',
        'Sanction_Volume_Variance',
        'Disbursement_Volume_Variance',
    ]

    # Retain all remaining columns from both files
    remaining_tcs = [c for c in df_tcs_prep.columns if c != 'reco_key' and c not in used_tcs_cols]
    remaining_mis = [c for c in df_mis_prep.columns if c != 'reco_key' and c not in used_mis_cols]

    for c in remaining_tcs:
        df_matching[c] = df_matching_raw[c]
    for c in remaining_mis:
        df_matching[c] = df_matching_raw[c]

    final_matching_ordered_cols = matching_cols + audit_cols + remaining_tcs + remaining_mis
    df_matching = df_matching[final_matching_ordered_cols]
    normalize_dataframe_phones(
        df_matching,
        exclude_cols=['Applicant Contact No_TCS', 'Applicant Contact No_MIS'],
    )
    matching_date_cols = normalize_dataframe_dates(
        df_matching,
        extra_date_cols=[
            'Decision Date_TCS', 'Decision Date_MIS',
            'Disbursement Date_TCS', 'Disbursement Date_MIS',
        ],
    )

    # ==================================================================================
    # 7. BUILD SHEET 2: MISSING IN MIS (NOT MATCHING)
    # ==================================================================================
    # IDs found in PAN India TCS but missing in the MIS file
    df_missing_mis_raw = merged[merged['_merge'] == 'left_only'].copy()
    
    # Drop entirely empty MIS columns
    mis_cols_in_merged = [c for c in df_mis_prep.columns if c != 'reco_key']
    cols_to_drop_mis = [c for c in mis_cols_in_merged if c in df_missing_mis_raw.columns] + ['_merge']
    df_missing_mis = df_missing_mis_raw.drop(columns=cols_to_drop_mis)

    # Revert column names back to original TCS column headers
    revert_tcs_names = {f"{c}_TCS": c for c in tcs_original_cols}
    df_missing_mis = df_missing_mis.rename(columns=revert_tcs_names)
    if 'reco_key' in df_missing_mis.columns:
        df_missing_mis = df_missing_mis.drop(columns=['reco_key'])

    tcs_phone_col = find_column_by_candidates(df_missing_mis.columns, ["Applicant Contact No (Customer)", "PRIMARY APPLICANT CONTACT NUMBER", "Contact No", "Mobile"])
    if tcs_phone_col:
        df_missing_mis[tcs_phone_col] = df_missing_mis[tcs_phone_col].apply(clean_phone_number)
    normalize_dataframe_phones(df_missing_mis, exclude_cols=[tcs_phone_col] if tcs_phone_col else None)
    missing_mis_date_cols = normalize_dataframe_dates(df_missing_mis)

    # ==================================================================================
    # 8. BUILD SHEET 3: MISSING IN TCS (NOT MATCHING)
    # ==================================================================================
    # IDs found in PAN India MIS file but missing in PAN India TCS
    df_missing_tcs_raw = merged[merged['_merge'] == 'right_only'].copy()

    # Drop entirely empty TCS columns
    tcs_cols_in_merged = [c for c in df_tcs_prep.columns if c != 'reco_key']
    cols_to_drop_tcs = [c for c in tcs_cols_in_merged if c in df_missing_tcs_raw.columns] + ['_merge']
    df_missing_tcs = df_missing_tcs_raw.drop(columns=cols_to_drop_tcs)

    # Revert column names back to original MIS column headers
    revert_mis_names = {f"{c}_MIS": c for c in mis_original_cols}
    df_missing_tcs = df_missing_tcs.rename(columns=revert_mis_names)
    if 'reco_key' in df_missing_tcs.columns:
        df_missing_tcs = df_missing_tcs.drop(columns=['reco_key'])

    mis_phone_col = find_column_by_candidates(df_missing_tcs.columns, ["Applicant Contact No (Customer)", "Contact No", "Mobile"])
    if mis_phone_col:
        df_missing_tcs[mis_phone_col] = df_missing_tcs[mis_phone_col].apply(clean_phone_number)
    normalize_dataframe_phones(df_missing_tcs, exclude_cols=[mis_phone_col] if mis_phone_col else None)
    missing_tcs_date_cols = normalize_dataframe_dates(df_missing_tcs)

    # ==================================================================================
    # 8B. BUILD SUMMARY ANALYTICS & CREDIT MANAGER EMAIL DRAFT
    # ==================================================================================
    def _col_sum(df, col_name):
        if col_name not in df.columns or df.empty:
            return 0.0
        vals = df[col_name].apply(clean_numeric_value)
        return float(vals.fillna(0.0).sum())

    def _col_mean(df, col_name, min_val=None, max_val=None):
        if col_name not in df.columns or df.empty:
            return np.nan
        vals = df[col_name].apply(clean_numeric_value).dropna()
        if min_val is not None:
            vals = vals[vals >= min_val]
        if max_val is not None:
            vals = vals[vals <= max_val]
        return float(vals.mean()) if not vals.empty else np.nan

    def _count_invalid_range(df, col_name, min_val=0.0, max_val=3650.0):
        if col_name not in df.columns or df.empty:
            return 0
        vals = df[col_name].apply(clean_numeric_value).dropna()
        return int(((vals < min_val) | (vals > max_val)).sum())

    def _col_nonzero_count(df, col_name):
        if col_name not in df.columns or df.empty:
            return 0
        vals = df[col_name].apply(clean_numeric_value).fillna(0.0)
        return int((vals > 0).sum())

    def _find_missing_col(df, candidates):
        return find_column_by_candidates(df.columns, candidates) if not df.empty else None

    total_unique_ids = len(merged['reco_key'].unique())
    tcs_dup_rows = max(0, len(df_tcs) - df_tcs['reco_key'].nunique())
    mis_dup_rows = max(0, len(df_mis) - df_mis['reco_key'].nunique())
    matched_count = len(df_matching)
    missing_mis_count = len(df_missing_mis)
    missing_tcs_count = len(df_missing_tcs)

    status_match_count = int((df_matching['Status_Match_Flag'] == 'Match').sum())
    status_mismatch_count = int((df_matching['Status_Match_Flag'] == 'Mismatch').sum())
    status_cohort_count = int((df_matching['Status_Match_Flag'] == 'Cohort Label Only (MIS Current/Spill)').sum())
    status_pending_count = int((df_matching['Status_Match_Flag'] == 'Pending / Missing').sum())

    # Field-by-field discrepancy counts across paired columns in Matching
    field_discrepancy_rows = []
    for label, _, _, fmt_type in critical_pair_definitions:
        c_tcs = f"{label}_TCS"
        c_mis = f"{label}_MIS"
        if c_tcs not in df_matching.columns or c_mis not in df_matching.columns or df_matching.empty:
            continue
        if fmt_type in ("currency", "numeric", "percentage"):
            v_tcs = df_matching[c_tcs].apply(clean_numeric_value)
            v_mis = df_matching[c_mis].apply(clean_numeric_value)
            if fmt_type == "percentage":
                both_mask = v_tcs.notna() & v_mis.notna()
                both_pop = int(both_mask.sum())
                diff_cnt = int((both_mask & ((v_tcs - v_mis).abs() > 0.05)).sum())
            else:
                v_tcs_f = v_tcs.fillna(0.0)
                v_mis_f = v_mis.fillna(0.0)
                diff_cnt = int(((v_tcs_f - v_mis_f).abs() > 0.01).sum())
                both_pop = int((v_tcs.notna() & v_mis.notna()).sum())
        elif fmt_type == "date":
            s_t = df_matching[c_tcs].apply(lambda x: x.strftime('%d-%m-%Y') if isinstance(x, (date, datetime)) else str(x or '').strip())
            s_m = df_matching[c_mis].apply(lambda x: x.strftime('%d-%m-%Y') if isinstance(x, (date, datetime)) else str(x or '').strip())
            both_mask = (s_t != '') & (s_m != '')
            both_pop = int(both_mask.sum())
            diff_cnt = int((both_mask & (s_t != s_m)).sum())
        else:
            s_t = df_matching[c_tcs].fillna('').astype(str).str.strip().str.upper()
            s_m = df_matching[c_mis].fillna('').astype(str).str.strip().str.upper()
            both_mask = (s_t != '') & (s_m != '')
            both_pop = int(both_mask.sum())
            diff_cnt = int((both_mask & (s_t != s_m)).sum())
        field_discrepancy_rows.append((label, both_pop, diff_cnt))

    # Financial & volume metrics (Matched + Unmatched)
    miss_mis_login_col = _find_missing_col(df_missing_mis, ["Login Loan Amount", "LOAN REQUEST AMOUNT", "LOAN AMOUNT"])
    miss_mis_sanc_col = _find_missing_col(df_missing_mis, ["Sanction Volume", "FINAL SANCTION AMOUNT", "INPRICIPLE AMOUNT"])
    miss_mis_disb_col = _find_missing_col(df_missing_mis, ["Disb. Volume", "TOTAL DISBURSEMENT", "TO BE DISBURSED"])
    miss_mis_reg_col = _find_missing_col(df_missing_mis, ["Region", "STATE", "Branch Name", "Branch"])
    miss_mis_rej_col = _find_missing_col(df_missing_mis, ["Reject Reason", "REJECT REASON"])

    miss_tcs_login_col = _find_missing_col(df_missing_tcs, ["Login Loan Amount", "ATS login Amt", "LOAN AMOUNT"])
    miss_tcs_sanc_col = _find_missing_col(df_missing_tcs, ["Sanction Volume", "ATS Sanction Amt", "FINAL SANCTION AMOUNT"])
    miss_tcs_disb_col = _find_missing_col(df_missing_tcs, ["Disb. Volume", "TOTAL DISBURSEMENT"])
    miss_tcs_reg_col = _find_missing_col(df_missing_tcs, ["Region", "Branch", "Location"])
    miss_tcs_rej_col = _find_missing_col(df_missing_tcs, ["Primary - Reject Reason", "Reject Reason"])

    m_login_tcs = _col_sum(df_matching, 'Login Loan Amount_TCS')
    m_login_mis = _col_sum(df_matching, 'Login Loan Amount_MIS')
    m_sanc_tcs = _col_sum(df_matching, 'Sanction Volume_TCS')
    m_sanc_mis = _col_sum(df_matching, 'Sanction Volume_MIS')
    m_disb_tcs = _col_sum(df_matching, 'Disbursement Volume_TCS')
    m_disb_mis = _col_sum(df_matching, 'Disbursement Volume_MIS')

    u_login_tcs = _col_sum(df_missing_mis, miss_mis_login_col) if miss_mis_login_col else 0.0
    u_sanc_tcs = _col_sum(df_missing_mis, miss_mis_sanc_col) if miss_mis_sanc_col else 0.0
    u_disb_tcs = _col_sum(df_missing_mis, miss_mis_disb_col) if miss_mis_disb_col else 0.0

    u_login_mis = _col_sum(df_missing_tcs, miss_tcs_login_col) if miss_tcs_login_col else 0.0
    u_sanc_mis = _col_sum(df_missing_tcs, miss_tcs_sanc_col) if miss_tcs_sanc_col else 0.0
    u_disb_mis = _col_sum(df_missing_tcs, miss_tcs_disb_col) if miss_tcs_disb_col else 0.0

    avg_tat_tcs = _col_mean(df_matching, 'TAT_TCS', min_val=0.0, max_val=3650.0)
    avg_tat_mis = _col_mean(df_matching, 'TAT_MIS', min_val=0.0, max_val=3650.0)
    invalid_tat_tcs = _count_invalid_range(df_matching, 'TAT_TCS', min_val=0.0, max_val=3650.0)
    invalid_tat_mis = _count_invalid_range(df_matching, 'TAT_MIS', min_val=0.0, max_val=3650.0)
    avg_roi_tcs = _col_mean(df_matching, 'Login ROI_TCS', min_val=0.01, max_val=100.0)
    avg_roi_mis = _col_mean(df_matching, 'Login ROI_MIS', min_val=0.01, max_val=100.0)

    # Date window across all normalized date columns
    all_dates = []
    for dframe, dcols in (
        (df_matching, matching_date_cols),
        (df_missing_mis, missing_mis_date_cols),
        (df_missing_tcs, missing_tcs_date_cols),
    ):
        for dc in dcols:
            if dc in dframe.columns:
                all_dates.extend([v for v in dframe[dc] if isinstance(v, (date, datetime))])
    all_dates_norm = [v.date() if isinstance(v, datetime) else v for v in all_dates]
    min_date_str = min(all_dates_norm).strftime('%d-%m-%Y') if all_dates_norm else 'N/A'
    max_date_str = max(all_dates_norm).strftime('%d-%m-%Y') if all_dates_norm else 'N/A'

    # Region-wise summary across Matched, Missing in MIS, Missing in TCS
    region_stats = {}
    def _ensure_reg(rname):
        key = re.sub(r'\s*-\s*', '-', str(rname or '').strip()) or 'Unspecified'
        if key not in region_stats:
            region_stats[key] = {
                'matched': 0, 'match': 0, 'mismatch': 0, 'cohort': 0,
                'miss_mis': 0, 'miss_tcs': 0,
                'matched_sanc_tcs': 0.0, 'matched_sanc_mis': 0.0,
                'sanc_tcs': 0.0, 'sanc_mis': 0.0,
            }
        return region_stats[key]

    for _, row in df_matching.iterrows():
        rname = row.get('Region_TCS') or row.get('Region_MIS') or row.get('Branch_TCS') or row.get('Branch_MIS') or 'Unspecified'
        st = _ensure_reg(rname)
        st['matched'] += 1
        flag = row.get('Status_Match_Flag')
        if flag == 'Match':
            st['match'] += 1
        elif flag == 'Mismatch':
            st['mismatch'] += 1
        elif flag == 'Cohort Label Only (MIS Current/Spill)':
            st['cohort'] += 1
        v_t = clean_numeric_value(row.get('Sanction Volume_TCS'))
        v_m = clean_numeric_value(row.get('Sanction Volume_MIS'))
        vt_f = 0.0 if pd.isna(v_t) else v_t
        vm_f = 0.0 if pd.isna(v_m) else v_m
        st['matched_sanc_tcs'] += vt_f
        st['matched_sanc_mis'] += vm_f
        st['sanc_tcs'] += vt_f
        st['sanc_mis'] += vm_f

    for _, row in df_missing_mis.iterrows():
        rname = row.get(miss_mis_reg_col) if miss_mis_reg_col else 'Unspecified'
        st = _ensure_reg(rname)
        st['miss_mis'] += 1
        if miss_mis_sanc_col:
            v_t = clean_numeric_value(row.get(miss_mis_sanc_col))
            st['sanc_tcs'] += 0.0 if pd.isna(v_t) else v_t

    for _, row in df_missing_tcs.iterrows():
        rname = row.get(miss_tcs_reg_col) if miss_tcs_reg_col else 'Unspecified'
        st = _ensure_reg(rname)
        st['miss_tcs'] += 1
        if miss_tcs_sanc_col:
            v_m = clean_numeric_value(row.get(miss_tcs_sanc_col))
            st['sanc_mis'] += 0.0 if pd.isna(v_m) else v_m

    # Top status mismatch & cohort tag pairs
    mismatch_df = df_matching[df_matching['Status_Match_Flag'].isin(['Mismatch', 'Cohort Label Only (MIS Current/Spill)'])]
    top_mismatch_pairs = []
    if not mismatch_df.empty:
        pair_counts = (
            mismatch_df.assign(
                _t=mismatch_df['Final Status_TCS'].fillna('').astype(str).str.strip().replace('', '(Blank)'),
                _m=mismatch_df['Final Status_MIS'].fillna('').astype(str).str.strip().replace('', '(Blank)'),
            )
            .groupby(['_t', '_m'])
            .size()
            .sort_values(ascending=False)
            .head(8)
        )
        top_mismatch_pairs = [(k[0], k[1], int(v)) for k, v in pair_counts.items()]

    reject_counts = {}
    for ser in (
        df_matching.get('Reject Reason_TCS'),
        df_matching.get('Reject Reason_MIS'),
        df_missing_mis[miss_mis_rej_col] if miss_mis_rej_col else None,
        df_missing_tcs[miss_tcs_rej_col] if miss_tcs_rej_col else None,
    ):
        if ser is None:
            continue
        for val in ser.dropna().astype(str):
            cleaned_r = val.strip()
            if cleaned_r and cleaned_r.lower() not in ('nan', 'none', '-', 'na', 'n/a'):
                reject_counts[cleaned_r] = reject_counts.get(cleaned_r, 0) + 1
    top_rejects = sorted(reject_counts.items(), key=lambda x: x[1], reverse=True)[:8]

    # Column completeness audit across all columns present in each sheet
    column_coverage_rows = []
    for s_label, dframe in (
        ('Matching', df_matching),
        ('Missing in MIS', df_missing_mis),
        ('Missing in TCS', df_missing_tcs),
    ):
        total_r = len(dframe)
        for col in dframe.columns:
            if total_r == 0:
                pop = 0
            else:
                ser = dframe[col]
                pop = int(
                    ser.apply(
                        lambda x: False if (x is None or (isinstance(x, float) and pd.isna(x)) or str(x).strip() in ('', 'nan', 'None', '<NA>')) else True
                    ).sum()
                )
            pct = (pop / total_r) if total_r > 0 else 0.0
            column_coverage_rows.append((s_label, str(col), total_r, pop, pct))

    # Build Executive Email Draft (IT Team, Credit Head & Operations Head)
    report_date_str = datetime.now().strftime('%d-%m-%Y')
    match_pct = (matched_count / total_unique_ids * 100.0) if total_unique_ids else 0.0
    miss_mis_pct = (missing_mis_count / total_unique_ids * 100.0) if total_unique_ids else 0.0
    miss_tcs_pct = (missing_tcs_count / total_unique_ids * 100.0) if total_unique_ids else 0.0

    loan_var_cnt = next((d for lbl, _, d in field_discrepancy_rows if lbl == 'Login Loan Amount'), 0)
    sanc_var_cnt = next((d for lbl, _, d in field_discrepancy_rows if lbl == 'Sanction Volume'), 0)
    disb_var_cnt = next((d for lbl, _, d in field_discrepancy_rows if lbl == 'Disbursement Volume'), 0)
    roi_var_cnt = next((d for lbl, _, d in field_discrepancy_rows if lbl == 'Login ROI'), 0)
    date_var_cnt = sum(d for lbl, _, d in field_discrepancy_rows if 'Date' in lbl)

    tat_t_str = f"{avg_tat_tcs:.1f} days" if not np.isnan(avg_tat_tcs) else "N/A"
    tat_m_str = f"{avg_tat_mis:.1f} days" if not np.isnan(avg_tat_mis) else "N/A"
    tat_line = f"- Average Valid TAT (0-3650d)   : TCS {tat_t_str} vs. MIS {tat_m_str}"
    if invalid_tat_tcs > 0 or invalid_tat_mis > 0:
        tat_line += f" (Excluded invalid/blank-date TAT rows: TCS={invalid_tat_tcs}, MIS={invalid_tat_mis})"

    roi_t_str = f"{avg_roi_tcs:.2f}%" if not np.isnan(avg_roi_tcs) else "N/A"
    roi_m_str = f"{avg_roi_mis:.2f}%" if not np.isnan(avg_roi_mis) else "N/A"
    roi_note = ""
    if roi_mis_scaled or roi_tcs_scaled:
        scaled_sides = "/".join(s for s, f in (("TCS", roi_tcs_scaled), ("MIS", roi_mis_scaled)) if f)
        roi_note = f" [Normalized {scaled_sides} decimal % -> x100]"
    roi_line = f"- Average Login ROI             : TCS {roi_t_str} vs. MIS {roi_m_str} (Diff rows: {roi_var_cnt:,}){roi_note}"

    top_regions_sorted = sorted(
        region_stats.items(),
        key=lambda kv: kv[1]['mismatch'] + kv[1]['cohort'] + kv[1]['miss_mis'] + kv[1]['miss_tcs'],
        reverse=True,
    )[:5]
    region_bullets = "\n".join(
        f"  * {reg}: Matched={st['matched']:,} (Stage Mismatch={st['mismatch']:,}, Cohort Tag={st['cohort']:,}), "
        f"Missing in MIS={st['miss_mis']:,}, Missing in TCS={st['miss_tcs']:,}, "
        f"Matched Sanc Var={st['matched_sanc_tcs'] - st['matched_sanc_mis']:,.2f}, "
        f"Total Net Gap={st['sanc_tcs'] - st['sanc_mis']:,.2f}"
        for reg, st in top_regions_sorted
    ) or "  * No region breakdown available"

    mismatch_bullets = "\n".join(
        f"  * TCS '{t_s}' vs MIS '{m_s}': {cnt:,} case(s)"
        for t_s, m_s, cnt in top_mismatch_pairs[:5]
    ) or "  * None (all matched records aligned or pending)"

    reject_bullets = "\n".join(
        f"  * {r_txt}: {cnt:,} occurrence(s)"
        for r_txt, cnt in top_rejects[:5]
    ) or "  * None recorded"

    system_findings = []
    if status_cohort_count > 0:
        system_findings.append(
            f"- Status Definition Gap (IT/Ops): {status_cohort_count:,} matched cases show TCS workflow stage "
            f"(e.g. 'WIP'/'Loan Book') vs MIS cohort tag ('Current'/'Spill'). MIS needs a dedicated Stage column mapped to TCS."
        )
    if roi_mis_scaled or roi_tcs_scaled:
        system_findings.append(
            "- ROI Format Mismatch (IT/MIS): TCS exports Login ROI as whole number (e.g. 16.75) while MIS stores decimal % "
            "(e.g. 0.1675); normalized x100 in reconciliation. Standardize export format."
        )
    if invalid_tat_mis > 0 or invalid_tat_tcs > 0:
        system_findings.append(
            f"- Blank-Date TAT Formula Error (MIS/IT): {invalid_tat_mis:,} MIS row(s) and {invalid_tat_tcs:,} TCS row(s) "
            "have negative/invalid TAT values (caused by blank Decision Date subtracting Login Date). Guard Excel TAT formulas with IF(Decision_Date=\"\",\"\",...)."
        )
    if loan_var_cnt > 0 and abs(m_login_tcs - m_login_mis) < 0.01:
        system_findings.append(
            f"- Offset Amount Variances: Login Loan Amount shows {loan_var_cnt:,} row-level differences even though net sum variance is 0.00 "
            "(positive and negative row variances offset each other; see Sheet 'Matching')."
        )
    findings_block = "\n".join(system_findings) if system_findings else "- No structural/format anomalies detected across paired columns."

    email_subject = (
        f"PAN India MIS vs. TCS Reconciliation & System Gap Summary ({report_date_str}) - "
        f"{total_unique_ids:,} IDs | {missing_mis_count + missing_tcs_count:,} Missing | "
        f"{status_mismatch_count + status_cohort_count:,} Status Diffs"
    )
    email_body = (
        f"Subject: {email_subject}\n\n"
        f"Dear Credit Head, Operations Head & IT Team,\n\n"
        f"Please find attached the PAN India MIS vs. PAN India TCS Reconciliation Report "
        f"({os.path.basename(output_path)}), covering dates {min_date_str} to {max_date_str}.\n\n"
        f"1. OVERALL APPLICATION ID RECONCILIATION (WHAT MATCHES vs. WHAT IS MISSING)\n"
        f"- Total Unique Application IDs  : {total_unique_ids:,} (TCS Rows: {len(df_tcs):,}, MIS Rows: {len(df_mis):,})\n"
        f"- Matched in Both ('Matching')  : {matched_count:,} ({match_pct:.1f}%)\n"
        f"- In TCS Only ('Missing in MIS'): {missing_mis_count:,} ({miss_mis_pct:.1f}%) -> Logged in TCS, not yet updated in Manual MIS\n"
        f"- In MIS Only ('Missing in TCS'): {missing_tcs_count:,} ({miss_tcs_pct:.1f}%) -> Present in Manual MIS, missing from TCS export\n"
        f"- Duplicate Key Rows            : TCS={tcs_dup_rows:,}, MIS={mis_dup_rows:,}\n\n"
        f"2. MATCHED RECORD AUDIT (STATUS, AMOUNTS, DATES, TAT & ROI)\n"
        f"- Stage Aligned (Match)         : {status_match_count:,}\n"
        f"- True Stage Mismatch           : {status_mismatch_count:,}\n"
        f"- Cohort Tag Only (Current/Spill): {status_cohort_count:,}\n"
        f"- Pending / Blank Status        : {status_pending_count:,}\n"
        f"- Row-Level Amount Variances    : Login Amt={loan_var_cnt:,}, Sanction Vol={sanc_var_cnt:,}, Disb Vol={disb_var_cnt:,}\n"
        f"- Decision / Disb Date Mismatch : {date_var_cnt:,}\n"
        f"{tat_line}\n"
        f"{roi_line}\n\n"
        f"3. FINANCIAL VOLUME SUMMARY (TCS vs. MIS)\n"
        f"- Matched Login Loan Amount     : TCS {m_login_tcs:,.2f} vs MIS {m_login_mis:,.2f} (Var: {m_login_tcs - m_login_mis:,.2f})\n"
        f"- Matched Sanction Volume       : TCS {m_sanc_tcs:,.2f} vs MIS {m_sanc_mis:,.2f} (Var: {m_sanc_tcs - m_sanc_mis:,.2f})\n"
        f"- Matched Disbursement Volume   : TCS {m_disb_tcs:,.2f} vs MIS {m_disb_mis:,.2f} (Var: {m_disb_tcs - m_disb_mis:,.2f})\n"
        f"- Unmatched Sanction Vol        : Missing in MIS={u_sanc_tcs:,.2f} | Missing in TCS={u_sanc_mis:,.2f}\n\n"
        f"4. KEY SYSTEM / DATA DIFFERENCES IDENTIFIED (FOR IT & MIS CORRECTION)\n"
        f"{findings_block}\n\n"
        f"5. TOP REGIONS & STATUS PATTERNS\n"
        f"Regions:\n"
        f"{region_bullets}\n"
        f"Status Patterns:\n"
        f"{mismatch_bullets}\n"
        f"Top Reject Reasons:\n"
        f"{reject_bullets}\n\n"
        f"ACTION REQUIRED:\n"
        f"- IT / TCS Team : Align TCS Status taxonomy & ROI export format with MIS; verify why {missing_tcs_count:,} MIS IDs are absent from TCS export.\n"
        f"- Ops / MIS Team: Update {missing_mis_count:,} TCS IDs into MIS; separate Cohort ('Current'/'Spill') from Loan Stage; fix blank-date TAT formulas.\n"
        f"- Credit Team   : Review {sanc_var_cnt:,} Sanction Volume variances and {loan_var_cnt:,} Login Amount row variances in Sheet 'Matching'.\n\n"
        f"Regards,\n"
        f"MIS & Operations"
    )

    out_dir = os.path.dirname(os.path.abspath(output_path))
    mail_draft_path = os.path.join(out_dir, "Credit_Manager_Mail_Draft.txt")
    with open(mail_draft_path, "w", encoding="utf-8") as mf:
        mf.write(email_body)

    print(f"      -> Sheet 0 'Summary'               : Executive KPIs, Variance, Region & Mail Draft")
    print(f"      -> Sheet 1 'Matching'              : {len(df_matching):,} records, {len(df_matching.columns)} columns")
    print(f"      -> Sheet 2 'Missing in MIS'        : {len(df_missing_mis):,} records, {len(df_missing_mis.columns)} columns (TCS-only)")
    print(f"      -> Sheet 3 'Missing in TCS'        : {len(df_missing_tcs):,} records, {len(df_missing_tcs.columns)} columns (MIS-only)")

    # ==================================================================================
    # 9. EXCEL STYLING & EXPORT WITH OPENPYXL
    # ==================================================================================
    print(f"\n[5/5] Exporting Formatted Excel Workbook to '{output_path}'...")

    c_navy_dark    = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid") # TCS headers
    c_emerald_dark = PatternFill(start_color="1E4D2B", end_color="1E4D2B", fill_type="solid") # MIS headers
    c_amber_dark   = PatternFill(start_color="B9770E", end_color="B9770E", fill_type="solid") # Variance/Audit
    c_crimson_dark = PatternFill(start_color="900C3F", end_color="900C3F", fill_type="solid") # Missing in MIS
    c_purple_dark  = PatternFill(start_color="5B2C6F", end_color="5B2C6F", fill_type="solid") # Missing in TCS
    c_id_header    = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid") # ID header

    fill_match    = PatternFill(start_color="D4EFDF", end_color="D4EFDF", fill_type="solid") # Soft green
    fill_mismatch = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid") # Soft red

    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold   = Font(name="Calibri", size=10, bold=True)
    font_data   = Font(name="Calibri", size=10)

    thin_border = Border(
        left=Side(style='thin', color='E0E0E0'),
        right=Side(style='thin', color='E0E0E0'),
        top=Side(style='thin', color='E0E0E0'),
        bottom=Side(style='thin', color='E0E0E0')
    )

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # Create Summary sheet first
        wb = writer.book
        ws_sum = wb.create_sheet(title='Summary')

        df_matching.to_excel(writer, sheet_name='Matching', index=False)
        df_missing_mis.to_excel(writer, sheet_name='Missing in MIS', index=False)
        df_missing_tcs.to_excel(writer, sheet_name='Missing in TCS', index=False)

        # Populate Summary Sheet
        fill_sec = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
        fill_subhdr = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
        fill_zebra = PatternFill(start_color="F4F6F9", end_color="F4F6F9", fill_type="solid")
        fill_mail = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
        font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        font_sec = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        sum_border = Border(
            left=Side(style='thin', color='CBD5E1'),
            right=Side(style='thin', color='CBD5E1'),
            top=Side(style='thin', color='CBD5E1'),
            bottom=Side(style='thin', color='CBD5E1'),
        )

        # Title Banner
        ws_sum.merge_cells("A1:I1")
        t_cell = ws_sum.cell(row=1, column=1, value="PAN INDIA MIS vs. PAN INDIA TCS — CREDIT MANAGER RECONCILIATION SUMMARY")
        t_cell.font = font_title
        t_cell.fill = fill_sec
        t_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws_sum.row_dimensions[1].height = 28

        ws_sum.cell(row=2, column=1, value="Report Date").font = font_bold
        d_cell = ws_sum.cell(row=2, column=2, value=datetime.now().date())
        d_cell.number_format = "dd-mm-yyyy"
        d_cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_sum.cell(row=2, column=3, value="Data Date Range").font = font_bold
        ws_sum.cell(row=2, column=4, value=f"{min_date_str} to {max_date_str}")
        ws_sum.cell(row=2, column=5, value="TCS File").font = font_bold
        ws_sum.cell(row=2, column=6, value=os.path.basename(tcs_path))
        ws_sum.cell(row=2, column=7, value="MIS File").font = font_bold
        ws_sum.cell(row=2, column=8, value=os.path.basename(mis_path))

        cur_r = 4

        def _write_sum_section(title_text, headers, rows_data, num_cols=None, pct_cols=None):
            nonlocal cur_r
            num_cols = set(num_cols or ())
            pct_cols = set(pct_cols or ())
            max_c = max(len(headers), 6)
            ws_sum.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=max_c)
            sc = ws_sum.cell(row=cur_r, column=1, value=title_text)
            sc.font = font_sec
            sc.fill = fill_sec
            sc.alignment = Alignment(horizontal="left", vertical="center")
            ws_sum.row_dimensions[cur_r].height = 22
            cur_r += 1

            for c_i, h_txt in enumerate(headers, start=1):
                hc = ws_sum.cell(row=cur_r, column=c_i, value=h_txt)
                hc.font = font_header
                hc.fill = fill_subhdr
                hc.border = sum_border
                hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cur_r += 1

            for r_off, r_vals in enumerate(rows_data):
                for c_i, val in enumerate(r_vals, start=1):
                    dc = ws_sum.cell(row=cur_r, column=c_i, value=val)
                    dc.font = font_data
                    dc.border = sum_border
                    if r_off % 2 == 1:
                        dc.fill = fill_zebra
                    if c_i in pct_cols and isinstance(val, (int, float)):
                        dc.number_format = "0.0%"
                        dc.alignment = Alignment(horizontal="right", vertical="center")
                    elif c_i in num_cols and isinstance(val, (int, float)):
                        dc.number_format = "#,##0.00" if isinstance(val, float) else "#,##0"
                        dc.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        dc.alignment = Alignment(horizontal="left", vertical="center")
                cur_r += 1
            cur_r += 1

        # Section 1: Overall Reconciliation
        _write_sum_section(
            "1. OVERALL APPLICATION ID RECONCILIATION",
            ["Metric", "Count", "Share (%)", "Plain-English Meaning / Action"],
            [
                ["Total TCS Rows Loaded (Non-Empty Key)", len(df_tcs), "", f"Duplicate Key Rows in TCS: {tcs_dup_rows:,}"],
                ["Total MIS Rows Loaded (Non-Empty Key)", len(df_mis), "", f"Duplicate Key Rows in MIS: {mis_dup_rows:,}"],
                ["Total Unique Application IDs Reconciled", total_unique_ids, 1.0, "Combined unique Application IDs across TCS and MIS"],
                ["Matched in Both (Sheet 'Matching')", matched_count, (matched_count / total_unique_ids if total_unique_ids else 0.0), "Present in both TCS & MIS — audited column-by-column"],
                ["Missing in MIS (Sheet 'Missing in MIS')", missing_mis_count, (missing_mis_count / total_unique_ids if total_unique_ids else 0.0), "Logged in TCS, not yet entered in Manual MIS (Ops to update)"],
                ["Missing in TCS (Sheet 'Missing in TCS')", missing_tcs_count, (missing_tcs_count / total_unique_ids if total_unique_ids else 0.0), "In Manual MIS only, absent from TCS export (IT/Ops to verify)"],
                ["Status Aligned (Match)", status_match_count, (status_match_count / matched_count if matched_count else 0.0), "Loan stage matches between TCS & MIS"],
                ["True Stage Mismatch", status_mismatch_count, (status_mismatch_count / matched_count if matched_count else 0.0), "Different loan stages between TCS & MIS (Credit/Ops review)"],
                ["Cohort Label Only (MIS Current/Spill)", status_cohort_count, (status_cohort_count / matched_count if matched_count else 0.0), "MIS Final Status holds 'Current'/'Spill' cohort tag instead of stage"],
                ["Status Pending / Missing", status_pending_count, (status_pending_count / matched_count if matched_count else 0.0), "Status blank on TCS or MIS"],
            ],
            num_cols={2},
            pct_cols={3},
        )

        # Section 2: Financial & Volume Comparison
        _write_sum_section(
            "2. FINANCIAL & OPERATIONAL METRICS (TCS vs. MIS)",
            ["Metric", "Matched TCS", "Matched MIS", "Matched Variance (TCS - MIS)", "Missing in MIS (TCS Only)", "Missing in TCS (MIS Only)"],
            [
                ["Login Loan Amount", m_login_tcs, m_login_mis, m_login_tcs - m_login_mis, u_login_tcs, u_login_mis],
                ["Sanction Volume", m_sanc_tcs, m_sanc_mis, m_sanc_tcs - m_sanc_mis, u_sanc_tcs, u_sanc_mis],
                ["Disbursement Volume", m_disb_tcs, m_disb_mis, m_disb_tcs - m_disb_mis, u_disb_tcs, u_disb_mis],
                ["Average Valid TAT (0-3650 Days)", 0.0 if np.isnan(avg_tat_tcs) else round(avg_tat_tcs, 2), 0.0 if np.isnan(avg_tat_mis) else round(avg_tat_mis, 2), (0.0 if (np.isnan(avg_tat_tcs) or np.isnan(avg_tat_mis)) else round(avg_tat_tcs - avg_tat_mis, 2)), f"Invalid TAT rows: {invalid_tat_tcs}", f"Invalid TAT rows: {invalid_tat_mis}"],
                ["Average Login ROI (%)", 0.0 if np.isnan(avg_roi_tcs) else round(avg_roi_tcs, 2), 0.0 if np.isnan(avg_roi_mis) else round(avg_roi_mis, 2), (0.0 if (np.isnan(avg_roi_tcs) or np.isnan(avg_roi_mis)) else round(avg_roi_tcs - avg_roi_mis, 2)), "Decimal->% scaled" if roi_tcs_scaled else "Whole %", "Decimal->% scaled" if roi_mis_scaled else "Whole %"],
            ],
            num_cols={2, 3, 4, 5, 6},
        )

        # Section 3: Field-by-Field Discrepancy Audit
        _write_sum_section(
            "3. COLUMN-BY-COLUMN DISCREPANCY AUDIT (MATCHING SHEET)",
            ["Paired Field", "Both Sides Populated", "Mismatched Records", "Mismatch Rate (%)"],
            [
                [lbl, both_pop, diff_cnt, (diff_cnt / both_pop if both_pop else 0.0)]
                for lbl, both_pop, diff_cnt in field_discrepancy_rows
            ],
            num_cols={2, 3},
            pct_cols={4},
        )

        # Section 4: Region-Wise Breakdown
        region_rows = [
            [
                reg,
                st['matched'],
                st['match'],
                st['mismatch'],
                st['cohort'],
                st['miss_mis'],
                st['miss_tcs'],
                st['matched_sanc_tcs'] - st['matched_sanc_mis'],
                st['sanc_tcs'] - st['sanc_mis'],
            ]
            for reg, st in sorted(region_stats.items(), key=lambda kv: kv[1]['matched'] + kv[1]['miss_mis'] + kv[1]['miss_tcs'], reverse=True)
        ]
        if region_rows:
            _write_sum_section(
                "4. REGION-WISE RECONCILIATION BREAKDOWN",
                ["Region", "Matched", "Stage Match", "Stage Mismatch", "Cohort Only", "Missing in MIS", "Missing in TCS", "Matched Sanc Var", "Total Net Gap (incl. Unmatched)"],
                region_rows,
                num_cols={2, 3, 4, 5, 6, 7, 8, 9},
            )

        # Section 5: Status Mismatch Pairs & Top Reject Reasons
        if top_mismatch_pairs:
            _write_sum_section(
                "5. TOP STATUS MISMATCH PATTERNS (TCS vs. MIS)",
                ["Final Status (TCS)", "Final Status (MIS)", "Case Count"],
                [[t_s, m_s, cnt] for t_s, m_s, cnt in top_mismatch_pairs],
                num_cols={3},
            )

        if top_rejects:
            _write_sum_section(
                "6. TOP REJECT REASONS OBSERVED",
                ["Reject Reason", "Occurrences"],
                [[r_txt, cnt] for r_txt, cnt in top_rejects],
                num_cols={2},
            )

        # Section 7: All Columns Completeness Audit
        _write_sum_section(
            "7. ALL-COLUMN DATA COMPLETENESS AUDIT",
            ["Sheet", "Column Name", "Total Rows", "Populated Rows", "Fill Rate (%)"],
            column_coverage_rows,
            num_cols={3, 4},
            pct_cols={5},
        )

        # Section 8: Embedded Executive Email Draft (IT, Credit Head & Ops Head)
        ws_sum.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=9)
        mc_hdr = ws_sum.cell(row=cur_r, column=1, value="8. READY-TO-SEND EMAIL DRAFT FOR IT, CREDIT HEAD & OPS HEAD (ALSO SAVED AS Credit_Manager_Mail_Draft.txt)")
        mc_hdr.font = font_sec
        mc_hdr.fill = fill_sec
        mc_hdr.alignment = Alignment(horizontal="left", vertical="center")
        ws_sum.row_dimensions[cur_r].height = 22
        cur_r += 1

        for line in email_body.splitlines():
            ws_sum.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=9)
            lc = ws_sum.cell(row=cur_r, column=1, value=line)
            lc.font = font_bold if line.startswith(("Subject:", "1.", "2.", "3.", "4.", "5.", "ACTION REQUIRED:")) else font_data
            lc.fill = fill_mail
            lc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cur_r += 1

        ws_sum.freeze_panes = 'A4'
        for col_i in range(1, 10):
            col_ltr = get_column_letter(col_i)
            ws_sum.column_dimensions[col_ltr].width = 32 if col_i == 1 else 20

        sheet_configs = [
            (wb['Matching'], c_navy_dark, df_matching, matching_date_cols),
            (wb['Missing in MIS'], c_crimson_dark, df_missing_mis, missing_mis_date_cols),
            (wb['Missing in TCS'], c_purple_dark, df_missing_tcs, missing_tcs_date_cols)
        ]

        align_date = Alignment(horizontal="right", vertical="center")

        for ws, default_fill, df_source, date_cols_set in sheet_configs:
            is_matching = (ws.title == 'Matching')

            # Set pane freeze and auto-filter exactly once
            ws.freeze_panes = 'A2'
            if ws.max_row > 1 and ws.max_column > 0:
                ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

            # Format header row
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=1, column=col_idx)
                cname = str(cell.value or '')
                cell.font = font_header
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

                if is_matching:
                    if cname == 'Application ID':
                        cell.fill = c_id_header
                    elif cname.endswith('_TCS'):
                        cell.fill = c_navy_dark
                    elif cname.endswith('_MIS'):
                        cell.fill = c_emerald_dark
                    elif 'Variance' in cname or 'Flag' in cname:
                        cell.fill = c_amber_dark
                    else:
                        cell.fill = c_id_header
                else:
                    cell.fill = default_fill

            # Format data rows and apply borders
            stat_col_idx = None
            date_col_indices = {
                idx for idx, col in enumerate(df_source.columns, start=1) if col in date_cols_set
            }
            if is_matching:
                for idx, col in enumerate(df_source.columns, start=1):
                    if col == 'Status_Match_Flag':
                        stat_col_idx = idx
                        break

            for r in range(2, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=r, column=c)
                    cell.border = thin_border
                    cell.font = font_data
                    if c in date_col_indices and isinstance(cell.value, (date, datetime)):
                        cell.number_format = "dd-mm-yyyy"
                        cell.alignment = align_date

                if is_matching and stat_col_idx:
                    stat_cell = ws.cell(row=r, column=stat_col_idx)
                    if stat_cell.value == 'Match':
                        stat_cell.fill = fill_match
                        stat_cell.font = font_bold
                    elif stat_cell.value == 'Mismatch':
                        stat_cell.fill = fill_mismatch
                        stat_cell.font = font_bold
                    elif stat_cell.value == 'Cohort Label Only (MIS Current/Spill)':
                        stat_cell.fill = PatternFill(start_color="FCF3CF", end_color="FCF3CF", fill_type="solid")
                        stat_cell.font = font_bold

            # Auto-adjust column widths
            for col in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col[:100]:
                    val_str = str(cell.value or '')
                    if '\n' in val_str:
                        val_str = max(val_str.split('\n'), key=len)
                    max_len = max(max_len, len(val_str))
                ws.column_dimensions[col_letter].width = max(min(max_len + 4, 40), 12)

    total_unique_ids = len(merged['reco_key'].unique())
    matched_count = len(df_matching)
    missing_mis_count = len(df_missing_mis)
    missing_tcs_count = len(df_missing_tcs)
    status_match_count = (df_matching['Status_Match_Flag'] == 'Match').sum()
    status_mismatch_count = (df_matching['Status_Match_Flag'] == 'Mismatch').sum()

    print("=" * 80)
    print("                      RECONCILIATION SUMMARY REPORT")
    print("=" * 80)
    print(f" Total Unique Application IDs Processed : {total_unique_ids:,}")
    print(f" [Sheet 0] Executive Summary + Draft    : Included in Workbook")
    print(f" [Sheet 1] Matched in Both Datasets     : {matched_count:,}")
    print(f"   --> Stage Aligned (Match)            : {status_match_count:,}")
    print(f"   --> True Stage Mismatch              : {status_mismatch_count:,}")
    print(f"   --> Cohort Tag Only (Current/Spill)  : {status_cohort_count:,}")
    print(f" [Sheet 2] Missing in MIS (In TCS Only) : {missing_mis_count:,}")
    print(f" [Sheet 3] Missing in TCS (In MIS Only) : {missing_tcs_count:,}")
    print("=" * 80)
    print("Reconciliation completed successfully!")
    print(f"Excel Output saved to: {os.path.abspath(output_path)}")
    print(f"Email Draft saved to : {mail_draft_path}\n")
    print("-" * 80)
    print(email_body)
    print("-" * 80 + "\n")


# ======================================================================================
# 4. ENTRY POINT
# ======================================================================================
if __name__ == '__main__':
    parser = argparse.ArgumentParser(
        description="Reconcile PAN India TCS and PAN India MIS Manual Excel files."
    )
    parser.add_argument(
        '--tcs', 
        type=str, 
        default=None, 
        help="Path to the PAN India TCS file (.xlsx/.csv). If omitted, auto-detects in current folder."
    )
    parser.add_argument(
        '--mis', 
        type=str, 
        default=None, 
        help="Path to the PAN India MIS Manual file (.xlsx/.csv). If omitted, auto-detects in current folder."
    )
    parser.add_argument(
        '--output', 
        type=str, 
        default="Reconciliation_Results.xlsx", 
        help="Path for output Excel file (default: Reconciliation_Results.xlsx)"
    )
    parser.add_argument(
        '--sheet-tcs',
        type=str,
        default=None,
        help="Sheet name to use from PAN India TCS file (optional)"
    )
    parser.add_argument(
        '--sheet-mis',
        type=str,
        default=None,
        help="Sheet name to use from PAN India MIS file (optional)"
    )

    args = parser.parse_args()

    try:
        reconcile_datasets(
            tcs_path=args.tcs,
            mis_path=args.mis,
            output_path=args.output,
            sheet_tcs=args.sheet_tcs,
            sheet_mis=args.sheet_mis
        )
    except FileNotFoundError as e:
        print(f"\n[ERROR] {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"\n[FATAL ERROR] An unexpected error occurred during reconciliation: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)
