"""
app.py — Corporate Enterprise Streamlit Web UI
Non-destructive web front-end & Zoho Mail OAuth2 dispatcher on top of the
existing Collection Efficiency & NPA Reconciliation pipeline.
"""

import base64
import csv
import datetime
import hmac
import html
import importlib.util
import io
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import streamlit as st
from PIL import Image

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

try:
    from bucket_builder import (
        BUCKETS,
        compute_month_end_bucket_summary,
        enhance_workbook_buckets,
        extract_bucket_summary_from_ce_workbook,
    )
    BUCKET_BUILDER_AVAILABLE = True
except ImportError:
    _bb_file = BASE_DIR / "bucket_builder.py"
    if _bb_file.exists():
        _bb_spec = importlib.util.spec_from_file_location("bucket_builder", _bb_file)
        if _bb_spec and _bb_spec.loader:
            _bb_mod = importlib.util.module_from_spec(_bb_spec)
            sys.modules["bucket_builder"] = _bb_mod
            _bb_spec.loader.exec_module(_bb_mod)
            BUCKETS = _bb_mod.BUCKETS
            compute_month_end_bucket_summary = _bb_mod.compute_month_end_bucket_summary
            enhance_workbook_buckets = _bb_mod.enhance_workbook_buckets
            extract_bucket_summary_from_ce_workbook = _bb_mod.extract_bucket_summary_from_ce_workbook
            BUCKET_BUILDER_AVAILABLE = True
        else:
            BUCKET_BUILDER_AVAILABLE = False
    else:
        BUCKET_BUILDER_AVAILABLE = False

if not BUCKET_BUILDER_AVAILABLE:
    BUCKETS = ["0-30", "31-60", "61-90", "90+", "Total"]
    compute_month_end_bucket_summary = None
    enhance_workbook_buckets = None
    extract_bucket_summary_from_ce_workbook = None

import excel_writer
from email_drafter import build_email_draft, format_inr
excel_writer = importlib.reload(excel_writer)
write_collection_workbook = excel_writer.write_collection_workbook
from loader import load_baseline_workbook, load_receipts
from reconciler import reconcile_daily
from zoho_mailer import ZohoMailClient, ZohoMailError, load_zoho_env, parse_recipients

CONFIG_PATH = BASE_DIR / "config.json"
ASSETS_DIR = BASE_DIR / "assets"
if os.name == "nt":
    ARCHIVE_OUTPUTS_DIR = Path(r"D:\Collection_Efficiency_Data\02_Daily_Outputs")
    LOGS_DIR = Path(r"D:\Collection_Efficiency_Data\03_Logs")
else:
    ARCHIVE_OUTPUTS_DIR = Path(tempfile.gettempdir()) / "collection_efficiency_outputs"
    LOGS_DIR = Path(tempfile.gettempdir()) / "collection_efficiency_logs"


# ---------------------------------------------------------------------------
# HELPERS: CONFIG, LOGO, LOGGING, FILENAME DATE PARSING & VALIDATION
# ---------------------------------------------------------------------------

def get_app_access_password() -> str:
    """Read APP_ACCESS_PASSWORD safely from st.secrets or os.environ without hardcoding."""
    try:
        secret_val = st.secrets["APP_ACCESS_PASSWORD"]
        if secret_val is not None:
            return str(secret_val).strip()
    except (FileNotFoundError, KeyError, Exception):
        pass
    return str(os.getenv("APP_ACCESS_PASSWORD", "")).strip()


def load_app_config() -> Dict[str, Any]:
    if CONFIG_PATH.exists():
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    return {
        "company_name": "AHAM Housing Finance",
        "email_signoff": "Operations",
        "receipt_columns": {
            "loan_id": "Account",
            "paid_amount": "Amount",
            "receipt_date": "Receipt Date",
        },
        "cleared_sheet_mode": "daily",
        "monthly_overrides": {
            "total_aum_cr": None,
            "total_cust_count": None,
            "current_month_demand_npa": None,
            "current_month_demand_std": None,
            "add_unmatched_to_current_month_coll": False,
        },
    }


def detect_logo_file() -> Optional[Path]:
    """Auto-detect company_logo.png or first image inside assets/."""
    if not ASSETS_DIR.exists():
        return None
    preferred = ASSETS_DIR / "company_logo.png"
    if preferred.exists():
        return preferred
    for ext in ("*.png", "*.jpg", "*.jpeg", "*.webp"):
        matches = sorted(ASSETS_DIR.glob(ext))
        if matches:
            return matches[0]
    return None


def get_logo_data_uri(logo_path: Optional[Path]) -> Optional[str]:
    """Encode logo image as a base64 data URI for inline HTML flex header rendering."""
    if not logo_path or not logo_path.exists():
        return None
    ext = logo_path.suffix.lower().lstrip(".")
    mime = "jpeg" if ext in ("jpg", "jpeg") else ext
    try:
        encoded = base64.b64encode(logo_path.read_bytes()).decode("ascii")
        return f"data:image/{mime};base64,{encoded}"
    except Exception:
        return None


def append_streamlit_log(run_date_str: str, message: str) -> None:
    """Append timestamped audit/mail log entry to D:\\Collection_Efficiency_Data\\03_Logs."""
    try:
        LOGS_DIR.mkdir(parents=True, exist_ok=True)
        log_path = LOGS_DIR / f"run_{run_date_str}.log"
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"[{ts}] [WEB_UI] {message}\n")
    except Exception:
        pass


def export_unmatched_csv(run_date_str: str, unmatched_receipts: list) -> Optional[Path]:
    """Save Unmatched_Receipts_DD-MM-YYYY.csv to D:\\Collection_Efficiency_Data\\03_Logs."""
    try:
        LOGS_DIR.mkdir(parents=True, exist_ok=True)
        out_csv = LOGS_DIR / f"Unmatched_Receipts_{run_date_str}.csv"
        with open(out_csv, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["Loan ID", "Paid Amount", "Receipt Date", "Status"])
            for r in unmatched_receipts:
                dt_val = r.get("receipt_date")
                dt_str = (
                    dt_val.strftime("%d-%m-%Y")
                    if isinstance(dt_val, (datetime.datetime, datetime.date))
                    else str(dt_val)
                )
                writer.writerow(
                    [r.get("loan_id", ""), f"{float(r.get('paid_amount', 0.0)):.2f}", dt_str, "Unmatched (Not in Pending Dues)"]
                )
        return out_csv
    except Exception:
        return None


def extract_date_from_filename(filename: str) -> Optional[datetime.date]:
    """
    Extract date from filename supporting DD-MM-YYYY, YYYY-MM-DD,
    DD_MM_YYYY, and DDMMYYYY patterns.
    """
    stem = Path(filename).stem

    # 1. YYYY-MM-DD or YYYY_MM_DD
    m_iso = re.search(r"(?<!\d)(\d{4})[-_](\d{2})[-_](\d{2})(?!\d)", stem)
    if m_iso:
        try:
            y, m, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
            if 2000 <= y <= 2100:
                return datetime.date(y, m, d)
        except ValueError:
            pass

    # 2. DD-MM-YYYY or DD_MM_YYYY
    m_dmy_sep = re.search(r"(?<!\d)(\d{2})[-_](\d{2})[-_](\d{4})(?!\d)", stem)
    if m_dmy_sep:
        try:
            d, m, y = int(m_dmy_sep.group(1)), int(m_dmy_sep.group(2)), int(m_dmy_sep.group(3))
            if 2000 <= y <= 2100:
                return datetime.date(y, m, d)
        except ValueError:
            pass

    # 3. Compact DDMMYYYY (or YYYYMMDD fallback if DDMMYYYY invalid)
    for m_compact in re.finditer(r"(?<!\d)(\d{8})(?!\d)", stem):
        digits = m_compact.group(1)
        # Try DDMMYYYY first per spec
        try:
            d, m, y = int(digits[0:2]), int(digits[2:4]), int(digits[4:8])
            if 2000 <= y <= 2100:
                return datetime.date(y, m, d)
        except ValueError:
            pass
        # Fallback YYYYMMDD
        try:
            y, m, d = int(digits[0:4]), int(digits[4:6]), int(digits[6:8])
            if 2000 <= y <= 2100:
                return datetime.date(y, m, d)
        except ValueError:
            pass

    return None


def _worksheet_has_ce_anchors(ws) -> bool:
    """Check first 35 rows of a worksheet for Pending Dues CE anchor headers."""
    row_limit = 35
    for idx, row in enumerate(ws.iter_rows(max_row=row_limit, values_only=True), start=1):
        row_vals = [str(v or "").strip().upper() for v in row[:35]]
        has_cust = any("CUSTOMER NAME" in v or "CUST NAME" in v for v in row_vals)
        has_arrear = any("LAST ARREAR" in v or "ARREAR DATE" in v for v in row_vals)
        has_dpd = any(v == "DPD" or " DPD" in v or "DPD " in v for v in row_vals)
        if has_cust and has_arrear and has_dpd:
            return True
    return False


def validate_baseline_upload(file_name: str, file_bytes: bytes) -> Tuple[bool, str]:
    """
    Validate that the uploaded file is a genuine Collection Efficiency workbook
    (contains 'Pending Dues' sheet or CE Pending Dues headers) and NOT a receipt file.
    """
    if not file_name.lower().endswith(".xlsx"):
        return False, "Baseline file must be an `.xlsx` workbook."

    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    except Exception as exc:
        return False, f"Unable to open workbook as `.xlsx`: {exc}"

    try:
        sheets = wb.sheetnames
        has_multi_sheets = (
            "Pending Dues" in sheets
            and "Collection Efficiency" in sheets
            and "Bucket Movement" in sheets
        )
        if has_multi_sheets:
            if _worksheet_has_ce_anchors(wb["Pending Dues"]):
                return True, f"Verified Multi-Sheet CE Baseline ({len(sheets)} sheets)."
            return False, "Sheet 'Pending Dues' is missing required headers ('CUSTOMER NAME', 'Last Arrear Date', 'DPD')."

        if "Pending Dues" in sheets and _worksheet_has_ce_anchors(wb["Pending Dues"]):
            return True, "Verified CE Baseline ('Pending Dues' sheet detected)."

        active_ws = wb.active
        if active_ws and _worksheet_has_ce_anchors(active_ws):
            return True, f"Verified Single-Sheet CE Baseline (sheet '{active_ws.title}')."

        return (
            False,
            "Invalid Baseline file: Could not find 'Pending Dues' sheet or CE headers "
            "('CUSTOMER NAME', 'Last Arrear Date', 'DPD'). Receipt files cannot be uploaded here.",
        )
    finally:
        wb.close()


def validate_receipt_upload(file_name: str, file_bytes: bytes) -> Tuple[bool, str]:
    """
    Validate that the uploaded receipt file is NOT a CE Baseline report
    and contains readable tabular receipt data.
    """
    ext = Path(file_name).suffix.lower()
    if ext not in (".xlsx", ".xls", ".csv"):
        return False, "Receipt file must be `.xlsx`, `.xls`, or `.csv`."

    if ext == ".csv":
        decoded = None
        for enc in ("utf-8-sig", "utf-8", "latin1"):
            try:
                decoded = file_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if decoded is None:
            return False, "Unable to decode CSV receipt file."

        rows = [r for r in csv.reader(io.StringIO(decoded)) if any(str(c).strip() for c in r)]
        if len(rows) < 2:
            return False, "CSV receipt file appears empty (needs header + at least 1 receipt row)."

        for row in rows[:20]:
            row_upper = [str(c or "").strip().upper() for c in row]
            if (
                any("CUSTOMER NAME" in v for v in row_upper)
                and any("LAST ARREAR" in v for v in row_upper)
                and any(v == "DPD" for v in row_upper)
            ):
                return False, "This CSV looks like a Collection Efficiency report, not a Receipt Extract."
        return True, f"Verified CSV Receipt Extract ({len(rows) - 1:,} rows)."

    # Legacy binary .xls check (OLE2 magic header)
    if ext == ".xls" and file_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return (
            False,
            "Legacy binary `.xls` format detected, which is not supported by openpyxl. "
            "Please save the receipt file as `.xlsx` or `.csv` and re-upload.",
        )

    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    except Exception as exc:
        return False, f"Unable to open receipt workbook: {exc}"

    try:
        sheets = wb.sheetnames
        if "Pending Dues" in sheets or "Collection Efficiency" in sheets or "Bucket Movement" in sheets:
            return (
                False,
                "This file contains Collection Efficiency sheets ('Pending Dues' / 'Collection Efficiency'). "
                "Please upload it in the Baseline Collection Efficiency Report card instead.",
            )
        ws = wb.active
        if ws and _worksheet_has_ce_anchors(ws):
            return (
                False,
                "This file contains Collection Efficiency headers ('CUSTOMER NAME', 'Last Arrear Date', 'DPD'). "
                "Please upload it in the Baseline Collection Efficiency Report card instead.",
            )

        non_empty_rows = 0
        if ws:
            for row in ws.iter_rows(max_row=25, values_only=True):
                if any(v is not None and str(v).strip() != "" for v in row):
                    non_empty_rows += 1
        if non_empty_rows < 2:
            return False, "Uploaded receipt workbook appears empty (requires header row + data rows)."

        return True, f"Verified Excel Receipt Extract (sheet '{ws.title}')."
    finally:
        wb.close()


def format_file_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def run_isolated_pipeline(
    baseline_bytes: bytes,
    baseline_name: str,
    receipt_bytes: bytes,
    receipt_name: str,
    target_date: datetime.date,
    config: Dict[str, Any],
    archive_copy: bool,
    baseline_date: Optional[datetime.date] = None,
    month_end_uploads: Optional[List[Tuple[str, bytes, datetime.date]]] = None,
) -> Dict[str, Any]:
    """
    Execute the full Collection Efficiency reconciliation inside an isolated
    tempfile.TemporaryDirectory() using the existing pipeline modules directly.
    """
    run_date_str = target_date.strftime("%d-%m-%Y")
    output_filename = f"Collection_Efficiency_{run_date_str}.xlsx"

    # 1. Extract Previous Baseline Bucket summary & compute Month-End Snapshot summaries
    previous_baseline_summary = None
    month_end_summaries: List[Dict[str, Any]] = []
    if BUCKET_BUILDER_AVAILABLE and extract_bucket_summary_from_ce_workbook is not None:
        previous_baseline_summary = extract_bucket_summary_from_ce_workbook(
            baseline_bytes, fallback_date=baseline_date
        )
        if compute_month_end_bucket_summary is not None:
            month_end_summaries = [
                compute_month_end_bucket_summary(f_bytes, f_name, snap_dt)
                for (f_name, f_bytes, snap_dt) in (month_end_uploads or [])
            ]

    with tempfile.TemporaryDirectory(prefix="ce_pipeline_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        baseline_tmp = tmp_path / baseline_name
        receipt_tmp = tmp_path / receipt_name
        output_tmp = tmp_path / output_filename

        baseline_tmp.write_bytes(baseline_bytes)
        receipt_tmp.write_bytes(receipt_bytes)

        receipts = load_receipts(receipt_tmp, config.get("receipt_columns", {}))
        baseline_data = load_baseline_workbook(baseline_tmp)

        detected_mode = baseline_data["mode"]
        mode_text = (
            "DAY 1 SINGLE-SHEET AUTO-SPLIT"
            if detected_mode == "SINGLE_SHEET"
            else "DAY 2+ MULTI-SHEET ROLLING"
        )

        input_customers = baseline_data["pending_dues"][0]
        input_total = len(input_customers)
        input_unique = len({c["loan_id"] for c in input_customers if c.get("loan_id")})
        input_dups = input_total - input_unique

        reconciled = reconcile_daily(baseline_data, receipts, target_date, config)
        kpi = reconciled["kpi_summary"]
        matched_accounts = sum(1 for c in input_customers if (c.get("paid_today") or 0.0) > 0.001)
        cleared_today = len(reconciled["today_cleared"])
        output_active_mem = len(reconciled["active_customers"])

        importlib.reload(excel_writer)
        excel_writer.write_collection_workbook(output_tmp, reconciled, target_date, ASSETS_DIR)

        # Enhance Bucket Movement sheet with side-by-side Previous Baseline + Month-End blocks
        base_output_bytes = output_tmp.read_bytes()
        if (
            BUCKET_BUILDER_AVAILABLE
            and enhance_workbook_buckets is not None
            and previous_baseline_summary is not None
        ):
            enhanced_bytes = enhance_workbook_buckets(
                xlsx_bytes=base_output_bytes,
                previous_baseline_summary=previous_baseline_summary,
                month_end_summaries=month_end_summaries or None,
            )
            output_tmp.write_bytes(enhanced_bytes)
        else:
            enhanced_bytes = base_output_bytes

        # Strict post-write verification directly from generated .xlsx
        verified_data = load_baseline_workbook(output_tmp)
        verified_output = len(verified_data["pending_dues"][0])
        expected_output = input_total - cleared_today
        variance = verified_output - expected_output
        audit_passed = (verified_output == output_active_mem == expected_output)

        audit = {
            "input_total": input_total,
            "input_unique": input_unique,
            "input_dups": input_dups,
            "receipts_loaded": len(receipts),
            "matched_accounts": matched_accounts,
            "cleared_today": cleared_today,
            "expected_output": expected_output,
            "verified_output": verified_output,
            "std_cases": max(0, verified_output - kpi["npa_cases"]),
            "variance": variance,
            "passed": audit_passed,
        }

        output_bytes = enhanced_bytes
        current_target_summary = None
        if BUCKET_BUILDER_AVAILABLE and extract_bucket_summary_from_ce_workbook is not None:
            current_target_summary = extract_bucket_summary_from_ce_workbook(
                output_bytes, fallback_date=target_date
            )

        archived_path: Optional[Path] = None
        if archive_copy:
            ARCHIVE_OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
            archived_path = ARCHIVE_OUTPUTS_DIR / output_filename
            shutil.copy2(output_tmp, archived_path)

    unmatched_csv_path = export_unmatched_csv(run_date_str, reconciled["unmatched_receipts"])
    email_draft = build_email_draft(
        run_date=target_date,
        output_filename=output_filename,
        reconciled=reconciled,
        audit=audit,
        config=config,
    )

    append_streamlit_log(
        run_date_str,
        f"Run Completed | Mode={mode_text} | Baseline={baseline_name} | Receipts={receipt_name} | "
        f"Input={input_total}, Cleared={cleared_today}, Output={verified_output}, "
        f"MonthEndSnapshots={len(month_end_summaries)} | Audit={'PASS' if audit_passed else 'FAIL'} | "
        f"Archived={archived_path is not None}",
    )

    return {
        "output_filename": output_filename,
        "output_bytes": output_bytes,
        "target_date": target_date,
        "run_date_str": run_date_str,
        "mode_text": mode_text,
        "kpi": kpi,
        "audit": audit,
        "email_draft": email_draft,
        "current_target_summary": current_target_summary,
        "previous_baseline_summary": previous_baseline_summary,
        "month_end_count": len(month_end_summaries),
        "archived_path": str(archived_path) if archived_path else None,
        "unmatched_csv_path": str(unmatched_csv_path) if unmatched_csv_path else None,
    }


# ---------------------------------------------------------------------------
# STREAMLIT UI & LAYOUT
# ---------------------------------------------------------------------------

def apply_enterprise_css() -> None:
    st.markdown(
        """
        <style>
        .block-container {
            padding-top: 3.2rem !important;
            padding-bottom: 1.5rem !important;
            max-width: 1400px;
        }
        .ce-topbar {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            padding: 10px 0 14px 0;
            border-bottom: 1px solid rgba(128,128,128,0.25);
            margin-bottom: 18px;
        }
        .ce-topbar-left {
            display: flex;
            align-items: center;
            gap: 14px;
            min-width: 0;
        }
        .ce-topbar-logo {
            height: 44px;
            width: auto;
            object-fit: contain;
            background: #ffffff;
            padding: 4px 8px;
            border-radius: 6px;
            flex-shrink: 0;
        }
        .ce-header-title {
            font-size: 1.45rem;
            font-weight: 700;
            line-height: 1.25;
            margin: 0;
            color: var(--text-color);
        }
        .ce-header-subtitle {
            font-size: 0.85rem;
            opacity: 0.78;
            margin: 2px 0 0 0;
            color: var(--text-color);
        }
        .ce-session-badge {
            background: var(--secondary-background-color);
            color: var(--text-color);
            border: 1px solid rgba(128,128,128,0.3);
            padding: 6px 14px;
            border-radius: 999px;
            font-size: 0.82rem;
            font-weight: 600;
            white-space: nowrap;
            flex-shrink: 0;
        }
        .ce-flow-badge {
            background: var(--secondary-background-color);
            color: var(--text-color);
            border: 1px solid rgba(128,128,128,0.3);
            border-radius: 8px;
            padding: 9px 12px;
            font-size: 0.84rem;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }
        .ce-card-heading {
            font-size: 1.10rem;
            font-weight: 700;
            color: var(--text-color);
            margin-bottom: 0.1rem;
        }
        .ce-attachment-pill {
            background: var(--secondary-background-color);
            border: 1px solid rgba(46,125,50,0.45);
            border-radius: 6px;
            padding: 0.5rem 0.8rem;
            font-size: 0.88rem;
            color: var(--text-color);
            font-weight: 600;
            margin-bottom: 0.65rem;
        }
        .ce-bucket-table {
            width: 100%;
            border-collapse: collapse;
            font-size: 0.84rem;
            margin: 6px 0 10px 0;
        }
        .ce-bucket-table th {
            background-color: #1F4E78;
            color: #FFFFFF;
            padding: 6px 8px;
            border: 1px solid rgba(128,128,128,0.3);
            text-align: right;
            font-weight: 700;
        }
        .ce-bucket-table th:first-child {
            text-align: left;
        }
        .ce-bucket-table td {
            padding: 5px 8px;
            border: 1px solid rgba(128,128,128,0.28);
            text-align: right;
            color: var(--text-color);
            background: transparent;
        }
        .ce-bucket-table td:first-child {
            text-align: left;
            font-weight: 600;
        }
        .ce-bucket-table tr.ce-row-highlight td {
            background: var(--secondary-background-color);
            font-weight: 700;
        }
        .ce-delta-badge {
            background: var(--secondary-background-color);
            border-left: 4px solid #1F4E78;
            border: 1px solid rgba(128,128,128,0.3);
            border-left-width: 4px;
            border-radius: 6px;
            padding: 6px 10px;
            font-size: 0.83rem;
            color: var(--text-color);
            font-weight: 600;
            margin-top: 4px;
        }
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.ce-login-marker) {
            max-width: 440px;
            margin: 2.5rem auto 0 auto;
        }
        .ce-login-header {
            text-align: center;
            margin-bottom: 14px;
        }
        .ce-login-logo {
            height: 52px;
            width: auto;
            object-fit: contain;
            background: #ffffff;
            padding: 5px 10px;
            border-radius: 6px;
            margin-bottom: 10px;
        }
        .ce-login-title {
            font-size: 1.22rem;
            font-weight: 700;
            line-height: 1.3;
            color: var(--text-color);
            margin: 0;
        }
        .ce-login-subtitle {
            font-size: 0.85rem;
            opacity: 0.8;
            color: var(--text-color);
            margin: 4px 0 0 0;
        }
        .ce-topbar-rule {
            border-bottom: 1px solid rgba(128,128,128,0.25);
            margin: 8px 0 18px 0;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _default_month_end_date(months_back: int) -> datetime.date:
    """Return the last calendar day of the month N months prior to today."""
    today = datetime.date.today()
    first_of_curr = today.replace(day=1)
    d = first_of_curr
    for _ in range(max(1, months_back)):
        last_prev = d - datetime.timedelta(days=1)
        d = last_prev.replace(day=1)
    # Next month's 1st minus 1 day = end of month
    if d.month == 12:
        return datetime.date(d.year, 12, 31)
    return datetime.date(d.year, d.month + 1, 1) - datetime.timedelta(days=1)


def render_bucket_comparison_table(summary: Dict[str, Any]) -> None:
    """Render a compact 6-row BucketWise comparison table inside the UI."""
    metrics = summary.get("metrics", {})
    cnt = metrics.get("Count", {})
    pos = metrics.get("POS (value)", {})
    aum = metrics.get("Total AUM", {})
    cust = metrics.get("Cust Count", {})
    pos_aum = metrics.get("POS/AUM", {})
    pct_cust = metrics.get("% in Cust Count", {})

    rows_spec = [
        ("Count", [f"{int(round(float(cnt.get(b, 0) or 0))):,}" for b in BUCKETS], False),
        ("POS (Cr.)", [f"{float(pos.get(b, 0.0) or 0.0):.2f}" for b in BUCKETS], False),
        ("Total AUM", [f"{float(aum.get(b, 0.0) or 0.0):.2f}" for b in BUCKETS], False),
        ("Cust Count", [f"{int(round(float(cust.get(b, 0) or 0))):,}" for b in BUCKETS], False),
        ("POS / AUM %", [f"{float(pos_aum.get(b, 0.0) or 0.0) * 100:.2f}%" for b in BUCKETS], True),
        ("% in Cust Count", [f"{float(pct_cust.get(b, 0.0) or 0.0) * 100:.2f}%" for b in BUCKETS], True),
    ]

    th_html = "".join(f"<th>{html.escape(h)}</th>" for h in (["Bucket"] + BUCKETS))
    tr_list = []
    for lbl, vals, highlight in rows_spec:
        cls = ' class="ce-row-highlight"' if highlight else ""
        tds = f"<td>{html.escape(lbl)}</td>" + "".join(
            f"<td>{html.escape(v)}</td>" for v in vals
        )
        tr_list.append(f"<tr{cls}>{tds}</tr>")

    st.markdown(
        f'<table class="ce-bucket-table">'
        f"<thead><tr>{th_html}</tr></thead>"
        f"<tbody>{''.join(tr_list)}</tbody>"
        f"</table>",
        unsafe_allow_html=True,
    )


def main() -> None:
    logo_path = detect_logo_file()
    page_icon = None
    if logo_path:
        try:
            page_icon = Image.open(logo_path)
        except Exception:
            page_icon = None

    st.set_page_config(
        page_title="Daily Collection Efficiency & NPA Reconciliation",
        page_icon=page_icon,
        layout="wide",
    )
    apply_enterprise_css()

    zoho_env = load_zoho_env()
    logo_uri = get_logo_data_uri(logo_path)

    # -----------------------------------------------------------------------
    # SHARED-PASSWORD ACCESS GATE
    # -----------------------------------------------------------------------
    if not st.session_state.get("portal_authenticated", False):
        expected_pw = get_app_access_password()
        _, login_col, _ = st.columns([1.2, 1.1, 1.2])
        with login_col:
            with st.container(border=True):
                login_logo_html = (
                    f'<img class="ce-login-logo" src="{logo_uri}" alt="AHAM Housing Finance Logo" />'
                    if logo_uri
                    else ""
                )
                st.markdown(
                    f'<div class="ce-login-marker ce-login-header">'
                    f'  {login_logo_html}'
                    f'  <div class="ce-login-title">Daily Collection Efficiency &amp; NPA Reconciliation</div>'
                    f'  <div class="ce-login-subtitle">Authorized Finance &amp; MIS Access Only</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
                with st.form("portal_login_form", clear_on_submit=False):
                    entered_pw = st.text_input("Enter Finance Access Password", type="password")
                    unlock_clicked = st.form_submit_button(
                        "Unlock Portal",
                        type="primary",
                        use_container_width=True,
                    )
                if unlock_clicked:
                    if expected_pw and hmac.compare_digest(entered_pw.strip(), expected_pw.strip()):
                        st.session_state["portal_authenticated"] = True
                        st.rerun()
                    else:
                        st.error("Invalid access password.")
        st.stop()

    config = load_app_config()
    active_sender = zoho_env.get("from_email") or "Not Configured (.env)"

    # Initialize persistent session state defaults
    if "baseline_date_input" not in st.session_state:
        st.session_state["baseline_date_input"] = datetime.date.today() - datetime.timedelta(days=1)
    if "receipt_date_input" not in st.session_state:
        st.session_state["receipt_date_input"] = datetime.date.today()
    if "target_date_input" not in st.session_state:
        st.session_state["target_date_input"] = datetime.date.today()
    if "mail_to" not in st.session_state:
        st.session_state["mail_to"] = zoho_env.get("default_to", "")
    if "mail_cc" not in st.session_state:
        st.session_state["mail_cc"] = zoho_env.get("default_cc", "")
    if "mail_bcc" not in st.session_state:
        st.session_state["mail_bcc"] = zoho_env.get("default_bcc", "")

    # -----------------------------------------------------------------------
    # TOP HEADER BAR
    # -----------------------------------------------------------------------
    logo_html = (
        f'<img class="ce-topbar-logo" src="{logo_uri}" alt="Company Logo" />'
        if logo_uri
        else ""
    )
    hdr_left, hdr_badge, hdr_lock = st.columns([5.6, 2.5, 1.1], vertical_alignment="center", gap="small")
    with hdr_left:
        st.markdown(
            f'<div class="ce-topbar-left">'
            f'  {logo_html}'
            f'  <div>'
            f'    <div class="ce-header-title">Daily Collection Efficiency &amp; NPA Reconciliation</div>'
            f'    <div class="ce-header-subtitle">MIS &amp; Portfolio Analytics</div>'
            f'  </div>'
            f'</div>',
            unsafe_allow_html=True,
        )
    with hdr_badge:
        st.markdown(
            f'<div style="text-align:right;">'
            f'  <span class="ce-session-badge">&#9679; Active Session: {html.escape(active_sender)}</span>'
            f'</div>',
            unsafe_allow_html=True,
        )
    with hdr_lock:
        if st.button("Lock Portal", key="lock_portal_btn", use_container_width=True):
            st.session_state["portal_authenticated"] = False
            st.rerun()
    st.markdown('<div class="ce-topbar-rule"></div>', unsafe_allow_html=True)

    # -----------------------------------------------------------------------
    # SECTION 1: SIDE-BY-SIDE UPLOAD CARDS
    # -----------------------------------------------------------------------
    col_left, col_right = st.columns(2, gap="large")

    baseline_valid = False
    baseline_bytes: Optional[bytes] = None
    baseline_name = ""

    with col_left:
        with st.container(border=True):
            st.markdown('<div class="ce-card-heading">Baseline Collection Efficiency Report</div>', unsafe_allow_html=True)
            st.caption("Note for Finance Team: Upload the previous saved Collection Efficiency report (.xlsx) here.")

            u_col, d_col = st.columns([1.6, 1.0], gap="medium", vertical_alignment="top")
            with u_col:
                baseline_file = st.file_uploader(
                    "Upload Previous CE Report (.xlsx)",
                    type=["xlsx"],
                    key="baseline_uploader",
                )

            if baseline_file is not None:
                baseline_name = baseline_file.name
                baseline_bytes = baseline_file.getvalue()
                file_sig = f"{baseline_name}:{len(baseline_bytes)}"
                if st.session_state.get("_last_baseline_sig") != file_sig:
                    st.session_state["_last_baseline_sig"] = file_sig
                    extracted_dt = extract_date_from_filename(baseline_name)
                    if extracted_dt:
                        st.session_state["baseline_date_input"] = extracted_dt

            with d_col:
                baseline_date = st.date_input(
                    "Baseline Report Date",
                    format="DD-MM-YYYY",
                    key="baseline_date_input",
                )

            if baseline_file is not None and baseline_bytes is not None:
                ok_base, msg_base = validate_baseline_upload(baseline_name, baseline_bytes)
                baseline_valid = ok_base
                if ok_base:
                    st.success(f"{msg_base} ({format_file_size(len(baseline_bytes))})")
                else:
                    st.error(msg_base)

    receipt_valid = False
    receipt_bytes: Optional[bytes] = None
    receipt_name = ""

    with col_right:
        with st.container(border=True):
            st.markdown('<div class="ce-card-heading">Daily Collection Receipt Extract</div>', unsafe_allow_html=True)
            st.caption("Note for Finance Team: Upload today's daily collection receipt file (.xlsx, .xls, or .csv) here.")

            u_col2, d_col2 = st.columns([1.6, 1.0], gap="medium", vertical_alignment="top")
            with u_col2:
                receipt_file = st.file_uploader(
                    "Upload Daily Receipts (.xlsx, .xls, .csv)",
                    type=["xlsx", "xls", "csv"],
                    key="receipt_uploader",
                )

            if receipt_file is not None:
                receipt_name = receipt_file.name
                receipt_bytes = receipt_file.getvalue()
                file_sig2 = f"{receipt_name}:{len(receipt_bytes)}"
                if st.session_state.get("_last_receipt_sig") != file_sig2:
                    st.session_state["_last_receipt_sig"] = file_sig2
                    extracted_rcpt_dt = extract_date_from_filename(receipt_name)
                    if extracted_rcpt_dt:
                        st.session_state["receipt_date_input"] = extracted_rcpt_dt

            with d_col2:
                receipt_date = st.date_input(
                    "Receipt Extract Date",
                    format="DD-MM-YYYY",
                    key="receipt_date_input",
                )

            if receipt_file is not None and receipt_bytes is not None:
                ok_rcpt, msg_rcpt = validate_receipt_upload(receipt_name, receipt_bytes)
                receipt_valid = ok_rcpt
                if ok_rcpt:
                    st.success(f"{msg_rcpt} ({format_file_size(len(receipt_bytes))})")
                else:
                    st.error(msg_rcpt)

    # -----------------------------------------------------------------------
    # SECTION 1B: HISTORICAL MONTH-END BUCKET SNAPSHOTS (DYNAMIC BUCKET BUILDER)
    # -----------------------------------------------------------------------
    month_end_uploads: List[Tuple[str, bytes, datetime.date]] = []
    month_end_errors = False

    if not BUCKET_BUILDER_AVAILABLE:
        st.info(
            "Bucket comparison & Historical Month-End Snapshots are disabled because `bucket_builder.py` "
            "is missing from this deployment. Upload `bucket_builder.py` alongside `app.py` to enable them."
        )
    else:
        with st.container(border=True):
            st.markdown(
                '<div class="ce-card-heading">Historical Month-End Bucket Snapshots (Dynamic Bucket Builder)</div>',
                unsafe_allow_html=True,
            )
            st.caption(
                "Optional: Upload up to 4 Month-End portfolio dumps (.xlsx, .xls, or .csv) to dynamically "
                "compute and replace the historical BucketWise blocks in the generated Excel workbook."
            )

            me_cols = st.columns(4, gap="medium")
            me_labels = [
                "Month-End File 1",
                "Month-End File 2",
                "Month-End File 3",
                "Month-End File 4 (Optional)",
            ]

            for idx, (m_col, m_label) in enumerate(zip(me_cols, me_labels), start=1):
                date_key = f"me_date_{idx}"
                sig_key = f"_last_me_sig_{idx}"
                if date_key not in st.session_state:
                    st.session_state[date_key] = _default_month_end_date(idx)

                with m_col:
                    with st.container(border=True):
                        st.markdown(f"**{m_label}**")
                        me_file = st.file_uploader(
                            "Upload Portfolio Dump",
                            type=["xlsx", "xls", "csv"],
                            key=f"me_uploader_{idx}",
                            label_visibility="collapsed",
                        )
                        if me_file is not None:
                            me_name = me_file.name
                            me_bytes = me_file.getvalue()
                            me_sig = f"{me_name}:{len(me_bytes)}"
                            if st.session_state.get(sig_key) != me_sig:
                                st.session_state[sig_key] = me_sig
                                ext_me_dt = extract_date_from_filename(me_name)
                                if ext_me_dt:
                                    st.session_state[date_key] = ext_me_dt

                        snap_dt = st.date_input(
                            "Snapshot Date",
                            format="DD-MM-YYYY",
                            key=date_key,
                        )

                        if me_file is not None:
                            me_name = me_file.name
                            me_bytes = me_file.getvalue()
                            ext = Path(me_name).suffix.lower()
                            if ext == ".xls" and me_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
                                st.error("Legacy binary .xls unsupported; save as .xlsx or .csv.")
                                month_end_errors = True
                            else:
                                month_end_uploads.append((me_name, me_bytes, snap_dt))
                                st.success(f"Ready ({format_file_size(len(me_bytes))})")

    # -----------------------------------------------------------------------
    # SECTION 2: REPORT GENERATION & TARGET DATE BAR
    # -----------------------------------------------------------------------
    with st.container(border=True):
        st.markdown('<div class="ce-card-heading">Report Generation &amp; Target Date</div>', unsafe_allow_html=True)

        c_date, c_flow, c_chk, c_btn = st.columns(
            [1.15, 2.35, 1.35, 1.25],
            gap="medium",
            vertical_alignment="bottom",
        )
        with c_date:
            target_date = st.date_input(
                "Target Report Date",
                format="DD-MM-YYYY",
                key="target_date_input",
            )

        b_str = baseline_date.strftime("%d-%m-%Y")
        r_str = receipt_date.strftime("%d-%m-%Y")
        t_str = target_date.strftime("%d-%m-%Y")
        date_guard_invalid = baseline_date >= target_date
        can_run = baseline_valid and receipt_valid and not date_guard_invalid and not month_end_errors

        with c_flow:
            flow_text = f"Flow: CE ({b_str}) + Receipts ({r_str}) \u2192 Collection_Efficiency_{t_str}.xlsx"
            st.markdown(
                f'<div class="ce-flow-badge" title="{html.escape(flow_text)}">'
                f'{html.escape(flow_text)}'
                f'</div>',
                unsafe_allow_html=True,
            )
        with c_chk:
            archive_copy = st.checkbox(
                "Archive copy to 02_Daily_Outputs",
                value=(os.name == "nt"),
                help=r"Saves a backup copy to D:\Collection_Efficiency_Data\02_Daily_Outputs (Windows local mode)",
                key="archive_checkbox",
            )
        with c_btn:
            run_clicked = st.button(
                "Run & Generate CE Output",
                type="primary",
                disabled=not can_run,
                use_container_width=True,
            )

        if date_guard_invalid:
            st.warning(
                f"Target Report Date ({t_str}) must be strictly after Baseline Report Date ({b_str}) "
                "to prevent double-deducting receipts."
            )

        if run_clicked and baseline_bytes is not None and receipt_bytes is not None:
            st.session_state.pop("last_mail_receipt", None)
            with st.spinner("Running reconciliation, live formulas & strict audit checks..."):
                try:
                    result = run_isolated_pipeline(
                        baseline_bytes=baseline_bytes,
                        baseline_name=baseline_name,
                        receipt_bytes=receipt_bytes,
                        receipt_name=receipt_name,
                        target_date=target_date,
                        config=config,
                        archive_copy=archive_copy,
                        baseline_date=baseline_date,
                        month_end_uploads=month_end_uploads,
                    )
                    st.session_state["ce_run_result"] = result

                    # Pre-populate Mail Subject & Body from email_drafter.py
                    draft = result["email_draft"]
                    st.session_state["mail_subject"] = draft["subject"]
                    raw_text = draft["text"]
                    body_start = raw_text.find("Dear Team,")
                    st.session_state["mail_body"] = raw_text[body_start:] if body_start != -1 else raw_text
                    st.session_state.pop("last_mail_receipt", None)

                    if not result["audit"]["passed"]:
                        st.error(
                            f"Strict Account Audit Failed (Variance: {result['audit']['variance']:+d}). "
                            "Please inspect the generated output carefully."
                        )
                    else:
                        st.success(f"Generated {result['output_filename']} successfully.")
                except Exception as exc:
                    st.error(f"Reconciliation failed: {exc}")

    # -----------------------------------------------------------------------
    # SECTION 2B & 3: BUCKET COMPARISON + OUTPUT DOWNLOAD & SEND MAIL WORKSPACE
    # -----------------------------------------------------------------------
    run_result: Optional[Dict[str, Any]] = st.session_state.get("ce_run_result")
    if run_result:
        curr_bucket = run_result.get("current_target_summary")
        prev_bucket = run_result.get("previous_baseline_summary")
        if curr_bucket and prev_bucket:
            with st.container(border=True):
                st.markdown(
                    '<div class="ce-card-heading">Bucket-Wise Portfolio Comparison (Today vs. Previous Baseline)</div>',
                    unsafe_allow_html=True,
                )
                b_left, b_right = st.columns(2, gap="large")
                with b_left:
                    st.markdown(f"**Target Date Bucket: {curr_bucket['date_str']} (Current)**")
                    render_bucket_comparison_table(curr_bucket)

                    curr_cnt = int(curr_bucket["metrics"]["Count"].get("Total", 0) or 0)
                    prev_cnt = int(prev_bucket["metrics"]["Count"].get("Total", 0) or 0)
                    curr_pos = float(curr_bucket["metrics"]["POS (value)"].get("Total", 0.0) or 0.0)
                    prev_pos = float(prev_bucket["metrics"]["POS (value)"].get("Total", 0.0) or 0.0)
                    delta_cnt = curr_cnt - prev_cnt
                    delta_pos = curr_pos - prev_pos
                    cnt_pct = (delta_cnt / prev_cnt * 100.0) if prev_cnt > 0 else 0.0
                    pos_pct = (delta_pos / prev_pos * 100.0) if prev_pos > 0 else 0.0
                    st.markdown(
                        f'<div class="ce-delta-badge">'
                        f'Day-over-Day Change &mdash; Total Count: <code>{delta_cnt:+d} ({cnt_pct:+.2f}%)</code> | '
                        f'Total Overdue POS: <code>{delta_pos:+.2f} Cr. ({pos_pct:+.2f}%)</code>'
                        f'</div>',
                        unsafe_allow_html=True,
                    )

                with b_right:
                    st.markdown(f"**Previous Baseline Bucket: {prev_bucket['date_str']} (Last Uploaded CE)**")
                    render_bucket_comparison_table(prev_bucket)

        out_col, mail_col = st.columns(2, gap="large")

        with out_col:
            with st.container(border=True):
                st.markdown('<div class="ce-card-heading">Reconciliation Output &amp; Download</div>', unsafe_allow_html=True)
                audit = run_result["audit"]
                kpi = run_result["kpi"]

                if audit["passed"]:
                    st.success("[PASS] EXACT MATCH (Input - Cleared = Generated Output)")
                else:
                    st.error(f"[FAIL] MISMATCH DETECTED (Variance: {audit['variance']:+d})")

                st.caption(f"Execution Mode: **{run_result['mode_text']}**")

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Input Accounts", f"{audit['input_total']:,}")
                m2.metric("Cleared Today", f"{audit['cleared_today']:,}")
                m3.metric("Output Active", f"{audit['verified_output']:,}")
                m4.metric("Unmatched Receipts", f"{kpi['unmatched_count']:,}")

                m5, m6, m7 = st.columns(3)
                m5.metric("Standard (<=90 DPD)", f"{audit['std_cases']:,}")
                m6.metric("NPA (>90 DPD)", f"{kpi['npa_cases']:,}")
                m7.metric("Overall Eff. (D/A)", f"{kpi['efficiency_pct']:.2f}%")

                st.markdown(
                    f"- **Today's Overdue Collected:** Rs. {format_inr(kpi['total_overdue_coll'])} "
                    f"(Std: Rs. {format_inr(kpi['overdue_coll_std'])} | NPA: Rs. {format_inr(kpi['overdue_coll_npa'])})\n"
                    f"- **4th Sheet (`Cleared Clients`):** {'Included' if kpi['cleared_sheet_created'] else 'Not Needed (0 Cleared)'}"
                )
                if run_result.get("archived_path"):
                    st.caption(f"Archived to: `{run_result['archived_path']}`")
                if run_result.get("unmatched_csv_path"):
                    st.caption(f"Unmatched Log: `{run_result['unmatched_csv_path']}`")

                st.download_button(
                    label=f"Download {run_result['output_filename']}",
                    data=run_result["output_bytes"],
                    file_name=run_result["output_filename"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )

        with mail_col:
            with st.container(border=True):
                st.markdown('<div class="ce-card-heading">Send Mail &mdash; Zoho OAuth2</div>', unsafe_allow_html=True)
                st.caption(
                    "Enter 1 or more recipients in To, CC, or BCC (separate multiple emails with commas, "
                    "semicolons, or new lines — supports 10–12+ recipients per field)."
                )
                att_size = format_file_size(len(run_result["output_bytes"]))
                st.markdown(
                    f'<div class="ce-attachment-pill">'
                    f'Auto-Attached: {run_result["output_filename"]} ({att_size})'
                    f'</div>',
                    unsafe_allow_html=True,
                )

                to_raw = st.text_area(
                    "To",
                    key="mail_to",
                    height=80,
                    placeholder="operations@ahamhfc.com, leadership@ahamhfc.com",
                )
                cc_col, bcc_col = st.columns(2, gap="small")
                with cc_col:
                    cc_raw = st.text_area("CC", key="mail_cc", height=80)
                with bcc_col:
                    bcc_raw = st.text_area("BCC", key="mail_bcc", height=80)

                to_valid, to_invalid = parse_recipients(to_raw)
                cc_valid, cc_invalid = parse_recipients(cc_raw)
                bcc_valid, bcc_invalid = parse_recipients(bcc_raw)

                st.caption(
                    f"Valid Recipients — To: {len(to_valid)} | CC: {len(cc_valid)} | BCC: {len(bcc_valid)}"
                )

                all_invalid = to_invalid + cc_invalid + bcc_invalid
                if all_invalid:
                    st.warning(f"Malformed email address(es): {', '.join(all_invalid)}")

                subject_val = st.text_input("Subject", key="mail_subject")
                body_val = st.text_area("Email Content", key="mail_body", height=235)

                total_valid_recipients = len(to_valid) + len(cc_valid) + len(bcc_valid)
                send_disabled = (total_valid_recipients < 1) or (len(all_invalid) > 0) or (not subject_val.strip())
                if st.button(
                    "Send Mail with Attachment",
                    type="primary",
                    disabled=send_disabled,
                    use_container_width=True,
                ):
                    with st.spinner("Authenticating with Zoho OAuth2 & sending email..."):
                        try:
                            client = ZohoMailClient()
                            send_res = client.send_mail(
                                to_recipients=to_valid,
                                cc_recipients=cc_valid,
                                bcc_recipients=bcc_valid,
                                subject=subject_val,
                                body_text=body_val,
                                attachment_bytes=run_result["output_bytes"],
                                attachment_filename=run_result["output_filename"],
                                is_html=False,
                            )
                            append_streamlit_log(
                                run_result["run_date_str"],
                                f"MAIL SENT via Zoho OAuth2 | From={send_res['from']} | "
                                f"To={','.join(to_valid)} | CC={','.join(cc_valid)} | "
                                f"BCC={','.join(bcc_valid)} | Attachment={run_result['output_filename']} | "
                                f"MessageID={send_res.get('message_id', '')}",
                            )
                            st.session_state["last_mail_receipt"] = {
                                "timestamp": datetime.datetime.now().strftime("%d-%m-%Y %H:%M:%S"),
                                "from_email": send_res["from"],
                                "attachment": run_result["output_filename"],
                                "to": list(to_valid),
                                "cc": list(cc_valid),
                                "bcc": list(bcc_valid),
                            }
                        except (ZohoMailError, ValueError) as exc:
                            append_streamlit_log(
                                run_result["run_date_str"],
                                f"MAIL FAILED | Error={exc}",
                            )
                            st.error(f"Zoho Mail Error: {exc}")
                        except Exception as exc:
                            append_streamlit_log(
                                run_result["run_date_str"],
                                f"MAIL FAILED | UnexpectedError={exc}",
                            )
                            st.error(f"Unexpected Mail Error: {exc}")

                receipt = st.session_state.get("last_mail_receipt")
                if receipt:
                    receipt_lines = [
                        f"Mail sent successfully from **{receipt['from_email']}** with attachment "
                        f"**{receipt['attachment']}** ({receipt['timestamp']})"
                    ]
                    if receipt.get("to"):
                        receipt_lines.append(
                            f"**To ({len(receipt['to'])}):** {', '.join(receipt['to'])}"
                        )
                    if receipt.get("cc"):
                        receipt_lines.append(
                            f"**CC ({len(receipt['cc'])}):** {', '.join(receipt['cc'])}"
                        )
                    if receipt.get("bcc"):
                        receipt_lines.append(
                            f"**BCC ({len(receipt['bcc'])}):** {', '.join(receipt['bcc'])}"
                        )
                    st.success("  \n".join(receipt_lines))


if __name__ == "__main__":
    main()

