"""
bucket_builder.py — Portfolio Bucket Comparison & Dynamic Month-End Bucket Builder
Non-destructive add-on module for Collection Efficiency Automation.
Extracts/computes DPD bucket summaries, builds Month-End snapshot blocks,
and injects side-by-side Previous Baseline + Historical Month-End tables into
the generated 'Bucket Movement' worksheet.
"""

import csv
import datetime
import io
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from loader import (
    normalize_loan_id,
    parse_date,
    parse_float,
    scan_bucket_movement,
    scan_pending_dues,
)

BUCKETS = ["0-30", "31-60", "61-90", "90+", "Total"]
METRIC_ROWS = [
    "Count",
    "POS (value)",
    "Total AUM",
    "Cust Count",
    "POS/AUM",
    "% in Cust Count",
]

# Match excel_writer.py styling palette
COLOR_NAVY = "1F4E78"
COLOR_HEADER_BLUE = "9BC2E6"
COLOR_WHITE = "FFFFFF"
COLOR_GRAY_BORDER = "D9D9D9"

FONT_DATE_HDR = Font(name="Calibri", size=11, bold=True, color=COLOR_WHITE)
FONT_COL_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_DATA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_DATA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")

FILL_NAVY = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_HEADER = PatternFill(start_color=COLOR_HEADER_BLUE, end_color=COLOR_HEADER_BLUE, fill_type="solid")

THIN_SIDE = Side(border_style="thin", color=COLOR_GRAY_BORDER)
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FORMAT_INTEGER = '#,##0;(#,##0);"-"'
FORMAT_DECIMAL_2 = '#,##,##0.00;(#,##,##0.00);"-"'
FORMAT_PERCENT = '0.00%;-0.00%;"-"'


def _empty_bucket_metrics(total_aum_cr: float = 0.0, cust_count: int = 0) -> Dict[str, Dict[str, float]]:
    """Return a zeroed bucket metrics dictionary."""
    return {
        "Count": {b: 0 for b in BUCKETS},
        "POS (value)": {b: 0.0 for b in BUCKETS},
        "Total AUM": {b: round(float(total_aum_cr), 2) for b in BUCKETS},
        "Cust Count": {b: int(cust_count) for b in BUCKETS},
        "POS/AUM": {b: 0.0 for b in BUCKETS},
        "% in Cust Count": {b: 0.0 for b in BUCKETS},
    }


def _finalize_bucket_ratios(metrics: Dict[str, Dict[str, float]]) -> Dict[str, Dict[str, float]]:
    """Ensure Totals, POS/AUM, and % in Cust Count are cleanly computed."""
    cnt = metrics["Count"]
    pos = metrics["POS (value)"]

    if cnt.get("Total", 0) == 0 and sum(cnt.get(b, 0) for b in BUCKETS[:-1]) > 0:
        cnt["Total"] = sum(int(cnt.get(b, 0)) for b in BUCKETS[:-1])
    if abs(pos.get("Total", 0.0)) < 1e-9 and sum(pos.get(b, 0.0) for b in BUCKETS[:-1]) > 0:
        pos["Total"] = round(sum(float(pos.get(b, 0.0)) for b in BUCKETS[:-1]), 4)

    aum_map = metrics.get("Total AUM", {})
    cust_map = metrics.get("Cust Count", {})
    aum_default = float(aum_map.get("Total") or aum_map.get("0-30") or 0.0)
    cust_default = float(cust_map.get("Total") or cust_map.get("0-30") or 0.0)

    for b in BUCKETS:
        b_aum = float(aum_map.get(b) or aum_default)
        b_cust = float(cust_map.get(b) or cust_default)
        aum_map[b] = round(b_aum, 2)
        cust_map[b] = int(round(b_cust))
        metrics["POS/AUM"][b] = round(float(pos.get(b, 0.0)) / b_aum, 6) if b_aum > 0 else 0.0
        metrics["% in Cust Count"][b] = round(float(cnt.get(b, 0)) / b_cust, 6) if b_cust > 0 else 0.0

    return metrics


def _compute_pending_dues_buckets(
    customers: List[Dict[str, Any]],
    as_of_date: datetime.date,
    total_aum_cr: float,
    cust_count: int,
) -> Dict[str, Dict[str, float]]:
    """
    Compute overdue bucket Count and POS (in Crores) from Pending Dues customer rows
    using the exact DPD bucket boundaries in excel_writer.py (<=30, 31-60, 61-90, >90).
    """
    metrics = _empty_bucket_metrics(total_aum_cr=total_aum_cr, cust_count=cust_count)
    b_pos_raw = {b: 0.0 for b in BUCKETS}

    for cust in customers:
        arr_dt = cust.get("last_arrear_date")
        dpd = max(0, (as_of_date - arr_dt).days) if isinstance(arr_dt, datetime.date) else 0
        pos_val = float(cust.get("total_outstanding", 0.0) or 0.0)

        if dpd <= 30:
            bucket = "0-30"
        elif dpd <= 60:
            bucket = "31-60"
        elif dpd <= 90:
            bucket = "61-90"
        else:
            bucket = "90+"

        metrics["Count"][bucket] += 1
        metrics["Count"]["Total"] += 1
        b_pos_raw[bucket] += pos_val
        b_pos_raw["Total"] += pos_val

    for b in BUCKETS:
        metrics["POS (value)"][b] = round(b_pos_raw[b] / 10_000_000.0, 4)

    return _finalize_bucket_ratios(metrics)


def _extract_aum_and_cust(block_metrics: Dict[str, Dict[str, float]], fallback_custs: int = 0) -> Tuple[float, int]:
    """Read Total AUM (Cr.) and Cust Count from a scanned BucketWise block."""
    aum_row = block_metrics.get("Total AUM", {})
    cust_row = block_metrics.get("Cust Count", {})

    aum_vals = [float(v) for v in aum_row.values() if float(v or 0.0) > 0]
    cust_vals = [int(round(float(v))) for v in cust_row.values() if float(v or 0.0) > 0]

    aum_cr = aum_vals[0] if aum_vals else 0.0
    cust_cnt = cust_vals[0] if cust_vals else fallback_custs
    return aum_cr, cust_cnt


def extract_bucket_summary_from_ce_workbook(
    xlsx_bytes: bytes,
    fallback_date: Optional[datetime.date] = None,
) -> Dict[str, Any]:
    """
    Read a Collection Efficiency .xlsx workbook in memory and return the top/current
    BucketWise summary dict:
      {
        "date_str": "DD-MM-YYYY",
        "snapshot_date": datetime.date,
        "metrics": {Count, POS (value), Total AUM, Cust Count, POS/AUM, % in Cust Count},
      }
    Handles both Excel-saved cached formula values and freshly generated OpenPyXL
    workbooks where formula results are uncached (recomputing Count & POS from Pending Dues).
    """
    ref_date = fallback_date or datetime.date.today()
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    try:
        sheets = wb.sheetnames
        is_multi = "Bucket Movement" in sheets and "Pending Dues" in sheets

        bm_ws = wb["Bucket Movement"] if "Bucket Movement" in sheets else wb.active
        pd_ws = wb["Pending Dues"] if "Pending Dues" in sheets else wb.active

        bm_blocks = scan_bucket_movement(bm_ws)
        customers: List[Dict[str, Any]] = []
        try:
            customers, _, _, _ = scan_pending_dues(pd_ws)
        except Exception:
            customers = []

        # Determine block date (prefer explicit fallback_date if block date missing)
        block_date = ref_date
        date_str = ref_date.strftime("%d-%m-%Y")
        top_block = bm_blocks[0] if bm_blocks else None

        if top_block and top_block.get("date") and top_block["date"] != "Unknown":
            parsed_blk_dt = parse_date(top_block["date"])
            if parsed_blk_dt:
                block_date = parsed_blk_dt
                date_str = parsed_blk_dt.strftime("%d-%m-%Y")

        # Also check sheet banner I2 date on Bucket Movement if fallback_date not given
        if fallback_date is None and is_multi:
            banner_dt = parse_date(bm_ws.cell(2, 9).value)
            if banner_dt:
                block_date = banner_dt
                date_str = banner_dt.strftime("%d-%m-%Y")
        elif fallback_date is not None:
            # Respect user's selected Baseline/Target calendar date if block has Unknown date
            if not top_block or top_block.get("date") in (None, "", "Unknown"):
                block_date = fallback_date
                date_str = fallback_date.strftime("%d-%m-%Y")

        if top_block:
            raw_metrics = top_block.get("metrics", {})
            aum_cr, cust_cnt = _extract_aum_and_cust(raw_metrics, fallback_custs=len(customers))

            cached_cnt_row = raw_metrics.get("Count", {})
            cached_pos_row = raw_metrics.get("POS (value)", {})
            cached_cnt_total = sum(int(round(float(cached_cnt_row.get(b, 0) or 0))) for b in BUCKETS[:-1])
            cached_pos_total = sum(float(cached_pos_row.get(b, 0.0) or 0.0) for b in BUCKETS[:-1])

            # If formula cells were uncached (0/None) and Pending Dues rows exist, compute fresh!
            if (cached_cnt_total == 0 and cached_pos_total == 0.0) and customers:
                metrics = _compute_pending_dues_buckets(
                    customers=customers,
                    as_of_date=block_date,
                    total_aum_cr=aum_cr,
                    cust_count=cust_cnt,
                )
            else:
                metrics = _empty_bucket_metrics(total_aum_cr=aum_cr, cust_count=cust_cnt)
                for b in BUCKETS:
                    metrics["Count"][b] = int(round(float(cached_cnt_row.get(b, 0) or 0)))
                    metrics["POS (value)"][b] = round(float(cached_pos_row.get(b, 0.0) or 0.0), 4)
                metrics = _finalize_bucket_ratios(metrics)
        else:
            metrics = _compute_pending_dues_buckets(
                customers=customers,
                as_of_date=block_date,
                total_aum_cr=0.0,
                cust_count=len(customers),
            )

        return {
            "date_str": date_str,
            "snapshot_date": block_date,
            "metrics": metrics,
        }
    finally:
        wb.close()


def _find_col_index(headers: List[str], exact_candidates: List[str], partial_candidates: List[str]) -> Optional[int]:
    """Find best-matching 0-based column index from normalized uppercase headers."""
    for cand in exact_candidates:
        for idx, h in enumerate(headers):
            if h == cand:
                return idx
    for cand in partial_candidates:
        for idx, h in enumerate(headers):
            if cand in h:
                return idx
    return None


def _read_tabular_rows(file_bytes: bytes, filename: str) -> List[List[Any]]:
    """Read rows from .csv or .xlsx/.xls-xml in memory."""
    ext = Path(filename).suffix.lower()
    if ext == ".csv":
        decoded = None
        for enc in ("utf-8-sig", "utf-8", "latin1"):
            try:
                decoded = file_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if decoded is None:
            raise ValueError(f"Unable to decode CSV file '{filename}'.")
        return [list(r) for r in csv.reader(io.StringIO(decoded))]

    if ext == ".xls" and file_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError(
            f"'{filename}' is a legacy binary .xls file. Please re-save it as .xlsx or .csv."
        )

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    try:
        # If this is actually a CE workbook with Bucket Movement sheet, flag via empty check
        ws = wb["Pending Dues"] if "Pending Dues" in wb.sheetnames else wb.active
        return [list(row) for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def compute_month_end_bucket_summary(
    file_bytes: bytes,
    filename: str,
    snapshot_date: datetime.date,
) -> Dict[str, Any]:
    """
    Read an .xlsx, .xls, or .csv portfolio snapshot in memory and compute:
      - Total AUM (in Crores matching excel_writer.py: sum(POS) / 10^7)
      - Cust Count (total active portfolio accounts)
      - Overdue buckets:
          0-30: DPD 1-30
          31-60: DPD 31-60
          61-90: DPD 61-90
          90+: DPD > 90
          Total: DPD >= 1
      - Metrics: Count, POS (value), Total AUM, Cust Count, POS/AUM, % in Cust Count
    """
    date_str = snapshot_date.strftime("%d-%m-%Y")

    # If user uploaded a full CE workbook as a month-end snapshot, check if it has Bucket Movement
    ext = Path(filename).suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        wb_check = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
        try:
            has_bm_sheet = "Bucket Movement" in wb_check.sheetnames
        finally:
            wb_check.close()
        if has_bm_sheet:
            ce_summary = extract_bucket_summary_from_ce_workbook(file_bytes, fallback_date=snapshot_date)
            ce_summary["date_str"] = date_str
            ce_summary["snapshot_date"] = snapshot_date
            return ce_summary

    rows = _read_tabular_rows(file_bytes, filename)
    if not rows:
        raise ValueError(f"Month-End file '{filename}' contains no rows.")

    # Scan top 25 rows for header row containing POS/Outstanding or DPD/Arrear Date
    hdr_idx = None
    norm_headers: List[str] = []
    for r_i, row in enumerate(rows[:25]):
        uppers = [" ".join(str(c or "").replace("\xa0", " ").split()).upper() for c in row]
        has_pos = any(
            k in h
            for h in uppers
            for k in ("TOTAL OUTSTANDING", "PRINCIPAL OUTSTANDING", "POS", "LOAN OUTSTANDING", "OUTSTANDING", "CURRENT POS")
        )
        has_dpd_or_arr = any(
            h == "DPD" or "DPD" in h or "ARREAR" in h or "DAYS PAST DUE" in h or "OVERDUE DAYS" in h
            for h in uppers
        )
        if has_pos and has_dpd_or_arr:
            hdr_idx = r_i
            norm_headers = uppers
            break

    if hdr_idx is None:
        # Fallback: locate first row with >= 2 non-empty headers including any POS/DPD keyword
        for r_i, row in enumerate(rows[:25]):
            uppers = [" ".join(str(c or "").replace("\xa0", " ").split()).upper() for c in row]
            if sum(1 for h in uppers if h) >= 3 and any(
                k in h for h in uppers for k in ("OUTSTANDING", "POS", "DPD", "LOAN", "TCS LAN", "ACCOUNT")
            ):
                hdr_idx = r_i
                norm_headers = uppers
                break

    if hdr_idx is None:
        raise ValueError(
            f"Could not detect portfolio headers (e.g., POS / Total Outstanding and DPD / Last Arrear Date) in '{filename}'."
        )

    pos_idx = _find_col_index(
        norm_headers,
        ["TOTAL OUTSTANDING", "PRINCIPAL OUTSTANDING", "POS", "CURRENT POS", "LOAN OUTSTANDING"],
        ["OUTSTANDING", "POS", "PRINCIPAL"],
    )
    dpd_idx = _find_col_index(
        norm_headers,
        ["DPD", "DAYS PAST DUE", "OVERDUE DAYS"],
        ["DPD", "PAST DUE", "OVERDUE DAYS"],
    )
    arr_idx = _find_col_index(
        norm_headers,
        ["LAST ARREAR DATE", "ARREAR DATE", "OVERDUE DATE"],
        ["ARREAR"],
    )
    loan_idx = _find_col_index(
        norm_headers,
        ["TCS LAN", "LOAN ID", "LOAN_ID", "LAN", "ACCOUNT NO", "ACCOUNT", "LOAN NO"],
        ["LAN", "LOAN", "ACCOUNT"],
    )
    cust_idx = _find_col_index(
        norm_headers,
        ["CUSTOMER NAME", "CUST NAME", "BORROWER NAME"],
        ["CUSTOMER", "NAME"],
    )

    if pos_idx is None:
        raise ValueError(f"Could not find a Principal Outstanding (POS / Total Outstanding) column in '{filename}'.")
    if dpd_idx is None and arr_idx is None:
        raise ValueError(f"Could not find a DPD or Last Arrear Date column in '{filename}'.")

    total_pos_raw = 0.0
    cust_count = 0
    seen_lids = set()

    bucket_counts = {b: 0 for b in BUCKETS}
    bucket_pos_raw = {b: 0.0 for b in BUCKETS}

    for row in rows[hdr_idx + 1:]:
        if not row or not any(v is not None and str(v).strip() != "" for v in row):
            continue

        # Stop on summary/total row
        first_cells_u = [str(row[i] or "").strip().upper() for i in range(min(5, len(row)))]
        if any(
            v in ("TOTAL", "GRAND TOTAL", "SUBTOTAL", "SUMMARY")
            or v.startswith(("TOTAL ", "GRAND TOTAL ", "SUBTOTAL "))
            for v in first_cells_u
        ):
            break

        raw_lid = normalize_loan_id(row[loan_idx]) if (loan_idx is not None and loan_idx < len(row)) else ""
        raw_cust = str(row[cust_idx] or "").strip() if (cust_idx is not None and cust_idx < len(row)) else ""
        pos_val = parse_float(row[pos_idx]) if pos_idx < len(row) else 0.0

        # Skip empty trailing rows
        if not raw_lid and not raw_cust and pos_val == 0.0:
            continue

        # Count unique accounts if Loan ID exists, else count active rows
        if raw_lid:
            if raw_lid in seen_lids:
                # Accumulate POS if split rows exist, without double counting customer
                pass
            else:
                seen_lids.add(raw_lid)
                cust_count += 1
        else:
            cust_count += 1

        total_pos_raw += pos_val

        # Determine DPD (numeric DPD column first, fallback to arrear date difference)
        dpd_val: Optional[int] = None
        if dpd_idx is not None and dpd_idx < len(row):
            raw_dpd = row[dpd_idx]
            if raw_dpd is not None and str(raw_dpd).strip() != "" and not str(raw_dpd).strip().startswith("="):
                dpd_val = max(0, int(round(parse_float(raw_dpd))))

        if dpd_val is None and arr_idx is not None and arr_idx < len(row):
            arr_dt = parse_date(row[arr_idx])
            if arr_dt is not None:
                dpd_val = max(0, (snapshot_date - arr_dt).days)

        if dpd_val is None:
            dpd_val = 0

        if dpd_val >= 1:
            if dpd_val <= 30:
                b = "0-30"
            elif dpd_val <= 60:
                b = "31-60"
            elif dpd_val <= 90:
                b = "61-90"
            else:
                b = "90+"

            bucket_counts[b] += 1
            bucket_counts["Total"] += 1
            bucket_pos_raw[b] += pos_val
            bucket_pos_raw["Total"] += pos_val

    total_aum_cr = round(total_pos_raw / 10_000_000.0, 2)
    metrics = _empty_bucket_metrics(total_aum_cr=total_aum_cr, cust_count=cust_count)
    for b in BUCKETS:
        metrics["Count"][b] = bucket_counts[b]
        metrics["POS (value)"][b] = round(bucket_pos_raw[b] / 10_000_000.0, 4)

    metrics = _finalize_bucket_ratios(metrics)
    return {
        "date_str": date_str,
        "snapshot_date": snapshot_date,
        "metrics": metrics,
    }


def _write_static_bucket_block(
    ws,
    start_row: int,
    start_col: int,
    banner_title: str,
    metrics: Dict[str, Dict[str, float]],
) -> int:
    """
    Write a formatted 8-row BucketWise table starting at (start_row, start_col)
    matching excel_writer.py's exact styling, borders, fonts, and number formats.
    Returns the row index immediately after the block (spacer row).
    """
    end_col = start_col + 5

    # Row 0: Merged Navy Date Banner
    ws.row_dimensions[start_row].height = 24
    for c in range(start_col, end_col + 1):
        cell = ws.cell(start_row, c)
        cell.fill = FILL_NAVY
        cell.border = THIN_BORDER
    dt_cell = ws.cell(start_row, start_col, banner_title)
    dt_cell.font = FONT_DATE_HDR
    dt_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row, end_column=end_col)

    # Row 1: Light-blue Column Headers
    hdr_row = start_row + 1
    ws.row_dimensions[hdr_row].height = 24
    hdr_labels = ["BucketWise"] + BUCKETS
    for offset, label in enumerate(hdr_labels):
        cell = ws.cell(hdr_row, start_col + offset, label)
        cell.font = FONT_COL_HDR
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    row_count = start_row + 2
    row_pos = start_row + 3
    row_aum = start_row + 4
    row_cust = start_row + 5
    row_pos_aum = start_row + 6
    row_pct_cust = start_row + 7

    # Row: Count
    ws.row_dimensions[row_count].height = 20
    lbl_cnt = ws.cell(row_count, start_col, "Count")
    lbl_cnt.font = FONT_DATA
    lbl_cnt.border = THIN_BORDER
    m_cnt = metrics.get("Count", {})
    for offset, b in enumerate(BUCKETS, start=1):
        cl = ws.cell(row_count, start_col + offset)
        if b == "Total":
            c1 = get_column_letter(start_col + 1)
            c2 = get_column_letter(start_col + 4)
            cl.value = f"=SUM({c1}{row_count}:{c2}{row_count})"
            cl.font = FONT_DATA_BOLD
        else:
            cl.value = int(round(float(m_cnt.get(b, 0) or 0)))
            cl.font = FONT_DATA
        cl.number_format = FORMAT_INTEGER
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: POS (value) in Crores
    ws.row_dimensions[row_pos].height = 20
    lbl_pos = ws.cell(row_pos, start_col, "POS (value)")
    lbl_pos.font = FONT_DATA
    lbl_pos.border = THIN_BORDER
    m_pos = metrics.get("POS (value)", {})
    for offset, b in enumerate(BUCKETS, start=1):
        cl = ws.cell(row_pos, start_col + offset)
        if b == "Total":
            c1 = get_column_letter(start_col + 1)
            c2 = get_column_letter(start_col + 4)
            cl.value = f"=SUM({c1}{row_pos}:{c2}{row_pos})"
            cl.font = FONT_DATA_BOLD
        else:
            cl.value = round(float(m_pos.get(b, 0.0) or 0.0), 4)
            cl.font = FONT_DATA
        cl.number_format = FORMAT_DECIMAL_2
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: Total AUM
    ws.row_dimensions[row_aum].height = 20
    lbl_aum = ws.cell(row_aum, start_col, "Total AUM")
    lbl_aum.font = FONT_DATA
    lbl_aum.border = THIN_BORDER
    m_aum = metrics.get("Total AUM", {})
    aum_val = round(float(m_aum.get("Total") or m_aum.get("0-30") or 0.0), 2)
    for offset in range(1, 6):
        cl = ws.cell(row_aum, start_col + offset, aum_val)
        cl.number_format = FORMAT_DECIMAL_2
        cl.font = FONT_DATA
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: Cust Count
    ws.row_dimensions[row_cust].height = 20
    lbl_cust = ws.cell(row_cust, start_col, "Cust Count")
    lbl_cust.font = FONT_DATA
    lbl_cust.border = THIN_BORDER
    m_cust = metrics.get("Cust Count", {})
    cust_val = int(round(float(m_cust.get("Total") or m_cust.get("0-30") or 0)))
    for offset in range(1, 6):
        cl = ws.cell(row_cust, start_col + offset, cust_val)
        cl.number_format = FORMAT_INTEGER
        cl.font = FONT_DATA
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: POS/AUM (live Excel formula)
    ws.row_dimensions[row_pos_aum].height = 20
    lbl_pa = ws.cell(row_pos_aum, start_col, "POS/AUM")
    lbl_pa.font = FONT_DATA_BOLD
    lbl_pa.border = THIN_BORDER
    for offset in range(1, 6):
        col_let = get_column_letter(start_col + offset)
        cl = ws.cell(row_pos_aum, start_col + offset, f"=IFERROR({col_let}{row_pos}/{col_let}{row_aum}, 0)")
        cl.number_format = FORMAT_PERCENT
        cl.font = FONT_DATA_BOLD
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: % in Cust Count (live Excel formula)
    ws.row_dimensions[row_pct_cust].height = 20
    lbl_pc = ws.cell(row_pct_cust, start_col, "% in Cust Count")
    lbl_pc.font = FONT_DATA_BOLD
    lbl_pc.border = THIN_BORDER
    for offset in range(1, 6):
        col_let = get_column_letter(start_col + offset)
        cl = ws.cell(row_pct_cust, start_col + offset, f"=IFERROR({col_let}{row_count}/{col_let}{row_cust}, 0)")
        cl.number_format = FORMAT_PERCENT
        cl.font = FONT_DATA_BOLD
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    return row_pct_cust + 1


def enhance_workbook_buckets(
    xlsx_bytes: bytes,
    previous_baseline_summary: Dict[str, Any],
    month_end_summaries: Optional[List[Dict[str, Any]]] = None,
) -> bytes:
    """
    Post-process the generated Excel workbook in memory:
      1. Render Previous Baseline Bucket side-by-side at H5:M12 (1 spacer col G)
         immediately to the right of Today's BucketWise block (A5:F12).
      2. If month_end_summaries is non-empty, sort newest-first and write each
         month-end block into the historical BucketWise section (Rows 14+) using
         the exact same styling. If empty, preserve existing historical blocks.
    """
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    try:
        if "Bucket Movement" not in wb.sheetnames:
            out_buf = io.BytesIO()
            wb.save(out_buf)
            return out_buf.getvalue()

        ws = wb["Bucket Movement"]

        # Locate today's top BucketWise header row (normally Row 6 -> date banner at Row 5)
        top_bucket_row = 6
        for r in range(1, min(20, ws.max_row + 1)):
            val = str(ws.cell(r, 1).value or "").strip().replace(" ", "").lower()
            if val == "bucketwise":
                top_bucket_row = r
                break

        top_banner_row = max(5, top_bucket_row - 1)

        # 1. Write Previous Baseline Bucket side-by-side in Columns H..M (Cols 8..13)
        prev_date_str = previous_baseline_summary.get("date_str") or "Unknown"
        prev_metrics = previous_baseline_summary.get("metrics") or _empty_bucket_metrics()

        # Clear any stray merged ranges overlapping H5:M12 before writing
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row >= top_banner_row and rng.max_row <= top_banner_row + 7 and rng.max_col >= 8:
                ws.unmerge_cells(str(rng))

        _write_static_bucket_block(
            ws=ws,
            start_row=top_banner_row,
            start_col=8,  # Col H (leaving Col G as 1 blank spacer column)
            banner_title=f"Previous Baseline: {prev_date_str}",
            metrics=prev_metrics,
        )

        # Clean column widths for spacer G and side-by-side block H..M
        ws.column_dimensions["G"].width = 4
        ws.column_dimensions["H"].width = 18
        for col_let in ("I", "J", "K", "L", "M"):
            ws.column_dimensions[col_let].width = 13

        # 2. Dynamic Historical Month-End Blocks (when provided)
        if month_end_summaries:
            hist_start_row = top_banner_row + 9  # Row 14 when top_banner_row == 5

            # Unmerge and clear existing historical rows (>= hist_start_row) in cols A..F
            for rng in list(ws.merged_cells.ranges):
                if rng.min_row >= hist_start_row:
                    ws.unmerge_cells(str(rng))

            for r in range(hist_start_row, ws.max_row + 1):
                for c in range(1, 7):
                    cell = ws.cell(r, c)
                    cell.value = None
                    cell.fill = PatternFill(fill_type=None)
                    cell.border = Border()

            sorted_me = sorted(
                month_end_summaries,
                key=lambda x: x.get("snapshot_date") or datetime.date(1900, 1, 1),
                reverse=True,
            )

            curr_r = hist_start_row
            for me in sorted_me:
                spacer_r = _write_static_bucket_block(
                    ws=ws,
                    start_row=curr_r,
                    start_col=1,
                    banner_title=me["date_str"],
                    metrics=me["metrics"],
                )
                ws.row_dimensions[spacer_r].height = 16
                curr_r = spacer_r + 1

        out_buf = io.BytesIO()
        wb.save(out_buf)
        return out_buf.getvalue()
    finally:
        wb.close()

