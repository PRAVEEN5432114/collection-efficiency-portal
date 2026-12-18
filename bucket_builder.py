"""
bucket_builder.py — Portfolio Bucket Comparison & Dynamic Month-End Bucket Builder
Non-destructive add-on module for Collection Efficiency Automation.
Extracts DPD bucket summaries directly from existing 'BucketWise' summary tables,
builds Month-End snapshot blocks verbatim, and injects side-by-side Previous
Baseline + Historical Month-End tables into the generated 'Bucket Movement' sheet.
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
    parse_date,
    parse_float,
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


def _norm_text(val: Any) -> str:
    """Normalize cell text to lowercase single-spaced string."""
    if val is None:
        return ""
    s = str(val).replace("\xa0", " ").replace("–", "-").replace("—", "-")
    return " ".join(s.split()).lower()


def _is_empty_cell(val: Any) -> bool:
    return val is None or (isinstance(val, str) and val.strip() == "")


def _is_formula(ws_formula, r: int, c: int) -> bool:
    if ws_formula is None:
        return False
    val = ws_formula.cell(r, c).value
    return isinstance(val, str) and val.strip().startswith("=")


def _parse_bucket_number(val: Any) -> Optional[float]:
    """Parse integer/float/comma-formatted string or dash; return None if blank."""
    if _is_empty_cell(val):
        return None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    s = str(val).strip()
    if s in ("-", "--", "—", "–"):
        return 0.0
    return parse_float(s)


def _parse_bucket_percent(val: Any) -> Optional[float]:
    """Parse stored decimal fraction (0.0415) or percentage string ('4.15%'); return None if blank."""
    if _is_empty_cell(val):
        return None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    s = str(val).strip()
    if s in ("-", "--", "—", "–"):
        return 0.0
    if s.endswith("%"):
        return round(parse_float(s[:-1].strip()) / 100.0, 8)
    return parse_float(s)


def _read_merged_or_cell_value(ws, r: int, c: int) -> Any:
    """Return cell value directly, or from top-left cell if (r, c) is inside a merged range."""
    val = ws.cell(r, c).value
    if not _is_empty_cell(val):
        return val
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
            return ws.cell(rng.min_row, rng.min_col).value
    return val


def _extract_date_candidate(raw_val: Any) -> Optional[datetime.date]:
    """Parse a date directly or extract an embedded date token from header text."""
    if _is_empty_cell(raw_val):
        return None
    dt = parse_date(raw_val)
    if dt is not None:
        return dt
    if isinstance(raw_val, str):
        m = re.search(
            r"(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{2,4})",
            raw_val,
        )
        if m:
            return parse_date(m.group(1))
    return None


def _empty_bucket_metrics(total_aum_cr: float = 0.0, cust_count: int = 0) -> Dict[str, Dict[str, float]]:
    """Return a zeroed bucket metrics dictionary."""
    return {
        "Count": {b: 0 for b in BUCKETS},
        "POS (value)": {b: 0.0 for b in BUCKETS},
        "Total AUM": {b: float(total_aum_cr) for b in BUCKETS},
        "Cust Count": {b: int(cust_count) for b in BUCKETS},
        "POS/AUM": {b: 0.0 for b in BUCKETS},
        "% in Cust Count": {b: 0.0 for b in BUCKETS},
    }


def _finalize_bucket_ratios(metrics: Dict[str, Dict[str, float]]) -> Dict[str, Dict[str, float]]:
    """Compute missing Total / POS/AUM / % in Cust Count only when needed (e.g., uncached CE output)."""
    cnt = metrics["Count"]
    pos = metrics["POS (value)"]

    if cnt.get("Total", 0) == 0 and sum(cnt.get(b, 0) for b in BUCKETS[:-1]) > 0:
        cnt["Total"] = sum(int(cnt.get(b, 0)) for b in BUCKETS[:-1])
    if abs(pos.get("Total", 0.0)) < 1e-9 and sum(pos.get(b, 0.0) for b in BUCKETS[:-1]) > 0:
        pos["Total"] = round(sum(float(pos.get(b, 0.0)) for b in BUCKETS[:-1]), 4)

    aum_map = metrics.get("Total AUM", {})
    cust_map = metrics.get("Cust Count", {})
    aum_default = float(aum_map.get("0-30") or aum_map.get("Total") or 0.0)
    cust_default = float(cust_map.get("0-30") or cust_map.get("Total") or 0.0)

    for b in BUCKETS:
        b_aum = float(aum_map.get(b) or aum_default)
        b_cust = float(cust_map.get(b) or cust_default)
        aum_map[b] = b_aum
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
    """Read Total AUM (Cr.) and Cust Count from a BucketWise metrics dict."""
    aum_row = block_metrics.get("Total AUM", {})
    cust_row = block_metrics.get("Cust Count", {})

    aum_vals = [float(aum_row[b]) for b in BUCKETS if b in aum_row and float(aum_row.get(b) or 0.0) > 0]
    cust_vals = [int(round(float(cust_row[b]))) for b in BUCKETS if b in cust_row and float(cust_row.get(b) or 0.0) > 0]

    aum_cr = aum_vals[0] if aum_vals else 0.0
    cust_cnt = cust_vals[0] if cust_vals else fallback_custs
    return aum_cr, cust_cnt


def _match_bucket_col_label(raw_val: Any) -> Optional[str]:
    """Normalize a column header cell on the BucketWise row to one of the 5 standard buckets."""
    h = _norm_text(raw_val)
    if not h:
        return None
    compact = h.replace(" ", "")
    if compact in ("0-30", "0to30"):
        return "0-30"
    if compact in ("31-60", "31to60"):
        return "31-60"
    if compact in ("61-90", "61to90"):
        return "61-90"
    if compact in ("90+", ">90", "above90"):
        return "90+"
    if compact in ("total", "grandtotal"):
        return "Total"
    return None


def _find_first_bucketwise_anchor(
    wb_val,
    prefer_sheet: Optional[str] = "Bucket Movement",
) -> Optional[Tuple[Any, int, int, Dict[str, int]]]:
    """
    Scan every worksheet in wb_val for an anchor cell whose stripped, lowercased value
    equals 'bucketwise', and dynamically read column indices for 0-30..Total.
    Returns (ws_val, anchor_row, anchor_col, col_map) or None if not found.
    """
    sheet_order = list(wb_val.sheetnames)
    if prefer_sheet and prefer_sheet in sheet_order:
        sheet_order = [prefer_sheet] + [s for s in sheet_order if s != prefer_sheet]

    for s_name in sheet_order:
        ws = wb_val[s_name]
        for r_idx, row_vals in enumerate(ws.iter_rows(values_only=True), start=1):
            if not row_vals:
                continue
            for c_idx, cell_val in enumerate(row_vals, start=1):
                if _norm_text(cell_val) == "bucketwise":
                    col_map: Dict[str, int] = {}
                    max_scan_c = min(len(row_vals), c_idx + 15)
                    for hc in range(c_idx + 1, max_scan_c + 1):
                        b_name = _match_bucket_col_label(row_vals[hc - 1])
                        if b_name and b_name not in col_map:
                            col_map[b_name] = hc
                    if len(col_map) >= 4:
                        return ws, r_idx, c_idx, col_map
    return None


def _read_bucketwise_block(
    ws_val,
    ws_formula,
    r_anchor: int,
    c_anchor: int,
    col_map: Dict[str, int],
    filename: str,
    fallback_date: datetime.date,
    strict_uncached: bool = True,
) -> Tuple[datetime.date, str, Dict[str, Dict[str, float]], Dict[str, bool]]:
    """
    Read a single BucketWise summary table directly from ws_val / ws_formula.
    Returns (snapshot_date, date_str, metrics, flags).
    """
    # 1. Extract date from row directly above 'BucketWise' (checking merged cells too)
    extracted_dt: Optional[datetime.date] = None
    if r_anchor > 1:
        check_cols = [c_anchor] + [col_map[b] for b in BUCKETS if b in col_map]
        for cc in check_cols:
            raw_hdr = _read_merged_or_cell_value(ws_val, r_anchor - 1, cc)
            extracted_dt = _extract_date_candidate(raw_hdr)
            if extracted_dt is not None:
                break

    snap_dt = extracted_dt or fallback_date
    date_str = snap_dt.strftime("%d-%m-%Y")

    metrics = _empty_bucket_metrics()
    flags = {
        "has_count": False,
        "has_pos": False,
        "has_aum": False,
        "has_cust": False,
        "has_pos_aum": False,
        "has_pct_cust": False,
        "uncached_core": False,
        "uncached_ratios": False,
    }

    max_scan_r = min(ws_val.max_row, r_anchor + 12)
    for r in range(r_anchor + 1, max_scan_r + 1):
        lbl_raw = ws_val.cell(r, c_anchor).value
        lbl = _norm_text(lbl_raw)

        # Skip blank spacer rows cleanly
        if not lbl:
            continue
        if lbl == "bucketwise":
            break

        # Match normalized row label
        if lbl == "count":
            flags["has_count"] = True
            for b in BUCKETS[:-1]:
                c_idx = col_map.get(b)
                if not c_idx:
                    continue
                raw_v = ws_val.cell(r, c_idx).value
                if raw_v is None and _is_formula(ws_formula, r, c_idx):
                    flags["uncached_core"] = True
                    if strict_uncached:
                        raise ValueError(
                            f"Uncached formula in '{filename}' ('Count' -> '{b}'). "
                            f"Please open and save '{filename}' in Excel first."
                        )
                    continue
                parsed = _parse_bucket_number(raw_v)
                metrics["Count"][b] = int(round(parsed)) if parsed is not None else 0

            c_tot = col_map.get("Total")
            raw_tot = ws_val.cell(r, c_tot).value if c_tot else None
            if raw_tot is None:
                metrics["Count"]["Total"] = sum(metrics["Count"][b] for b in BUCKETS[:-1])
            else:
                parsed_tot = _parse_bucket_number(raw_tot)
                metrics["Count"]["Total"] = int(round(parsed_tot)) if parsed_tot is not None else sum(
                    metrics["Count"][b] for b in BUCKETS[:-1]
                )

        elif lbl in ("pos (value)", "pos(value)", "pos"):
            flags["has_pos"] = True
            for b in BUCKETS[:-1]:
                c_idx = col_map.get(b)
                if not c_idx:
                    continue
                raw_v = ws_val.cell(r, c_idx).value
                if raw_v is None and _is_formula(ws_formula, r, c_idx):
                    flags["uncached_core"] = True
                    if strict_uncached:
                        raise ValueError(
                            f"Uncached formula in '{filename}' ('POS (value)' -> '{b}'). "
                            f"Please open and save '{filename}' in Excel first."
                        )
                    continue
                parsed = _parse_bucket_number(raw_v)
                metrics["POS (value)"][b] = float(parsed) if parsed is not None else 0.0

            c_tot = col_map.get("Total")
            raw_tot = ws_val.cell(r, c_tot).value if c_tot else None
            if raw_tot is None:
                metrics["POS (value)"]["Total"] = round(sum(metrics["POS (value)"][b] for b in BUCKETS[:-1]), 6)
            else:
                parsed_tot = _parse_bucket_number(raw_tot)
                metrics["POS (value)"]["Total"] = (
                    float(parsed_tot)
                    if parsed_tot is not None
                    else round(sum(metrics["POS (value)"][b] for b in BUCKETS[:-1]), 6)
                )

        elif lbl == "total aum":
            flags["has_aum"] = True
            found_aum: Optional[float] = None
            saw_uncached_aum = False
            for b in BUCKETS:
                c_idx = col_map.get(b)
                if not c_idx:
                    continue
                raw_v = _read_merged_or_cell_value(ws_val, r, c_idx)
                if raw_v is None and _is_formula(ws_formula, r, c_idx):
                    saw_uncached_aum = True
                    continue
                parsed = _parse_bucket_number(raw_v)
                if parsed is not None:
                    found_aum = float(parsed)
                    break
            if found_aum is None:
                if saw_uncached_aum and strict_uncached:
                    raise ValueError(
                        f"Uncached formula in '{filename}' ('Total AUM'). "
                        f"Please open and save '{filename}' in Excel first."
                    )
                found_aum = 0.0
            for b in BUCKETS:
                metrics["Total AUM"][b] = found_aum

        elif lbl == "cust count":
            flags["has_cust"] = True
            found_cust: Optional[int] = None
            saw_uncached_cust = False
            for b in BUCKETS:
                c_idx = col_map.get(b)
                if not c_idx:
                    continue
                raw_v = _read_merged_or_cell_value(ws_val, r, c_idx)
                if raw_v is None and _is_formula(ws_formula, r, c_idx):
                    saw_uncached_cust = True
                    continue
                parsed = _parse_bucket_number(raw_v)
                if parsed is not None:
                    found_cust = int(round(parsed))
                    break
            if found_cust is None:
                if saw_uncached_cust and strict_uncached:
                    raise ValueError(
                        f"Uncached formula in '{filename}' ('Cust Count'). "
                        f"Please open and save '{filename}' in Excel first."
                    )
                found_cust = 0
            for b in BUCKETS:
                metrics["Cust Count"][b] = found_cust

        elif lbl in ("pos/aum", "pos / aum"):
            flags["has_pos_aum"] = True
            for b in BUCKETS:
                c_idx = col_map.get(b)
                if not c_idx:
                    continue
                raw_v = ws_val.cell(r, c_idx).value
                if raw_v is None and _is_formula(ws_formula, r, c_idx):
                    flags["uncached_ratios"] = True
                    if strict_uncached:
                        raise ValueError(
                            f"Uncached formula in '{filename}' ('POS/AUM' -> '{b}'). "
                            f"Please open and save '{filename}' in Excel first."
                        )
                    continue
                parsed = _parse_bucket_percent(raw_v)
                metrics["POS/AUM"][b] = float(parsed) if parsed is not None else 0.0

        elif lbl in ("% in cust count", "%in cust count"):
            flags["has_pct_cust"] = True
            for b in BUCKETS:
                c_idx = col_map.get(b)
                if not c_idx:
                    continue
                raw_v = ws_val.cell(r, c_idx).value
                if raw_v is None and _is_formula(ws_formula, r, c_idx):
                    flags["uncached_ratios"] = True
                    if strict_uncached:
                        raise ValueError(
                            f"Uncached formula in '{filename}' ('% in Cust Count' -> '{b}'). "
                            f"Please open and save '{filename}' in Excel first."
                        )
                    continue
                parsed = _parse_bucket_percent(raw_v)
                metrics["% in Cust Count"][b] = float(parsed) if parsed is not None else 0.0

    return snap_dt, date_str, metrics, flags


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
    Reads Total AUM, Cust Count, and any cached values directly from the BucketWise
    summary table; falls back to computing Count & POS from Pending Dues ONLY when
    formula results in a newly generated OpenPyXL workbook are uncached.
    """
    ref_date = fallback_date or datetime.date.today()
    wb_val = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    wb_formula = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    try:
        sheets = wb_val.sheetnames
        is_multi = "Bucket Movement" in sheets and "Pending Dues" in sheets

        pd_ws = wb_val["Pending Dues"] if "Pending Dues" in sheets else wb_val.active
        customers: List[Dict[str, Any]] = []
        try:
            customers, _, _, _ = scan_pending_dues(pd_ws)
        except Exception:
            customers = []

        anchor = _find_first_bucketwise_anchor(wb_val, prefer_sheet="Bucket Movement")
        if anchor is None:
            metrics = _compute_pending_dues_buckets(
                customers=customers,
                as_of_date=ref_date,
                total_aum_cr=0.0,
                cust_count=len(customers),
            )
            return {
                "date_str": ref_date.strftime("%d-%m-%Y"),
                "snapshot_date": ref_date,
                "metrics": metrics,
            }

        ws_val, r_anchor, c_anchor, col_map = anchor
        ws_f = wb_formula[ws_val.title]
        block_date, date_str, metrics, flags = _read_bucketwise_block(
            ws_val=ws_val,
            ws_formula=ws_f,
            r_anchor=r_anchor,
            c_anchor=c_anchor,
            col_map=col_map,
            filename="Baseline CE Workbook",
            fallback_date=ref_date,
            strict_uncached=False,
        )

        # Prefer I2 As-Of-Date banner on freshly generated multi-sheet CE workbooks if no fallback date passed
        if fallback_date is None and is_multi:
            banner_dt = parse_date(wb_val["Bucket Movement"].cell(2, 9).value)
            if banner_dt:
                block_date = banner_dt
                date_str = banner_dt.strftime("%d-%m-%Y")

        aum_cr, cust_cnt = _extract_aum_and_cust(metrics, fallback_custs=len(customers))

        cnt_sum = sum(metrics["Count"][b] for b in BUCKETS[:-1])
        pos_sum = sum(metrics["POS (value)"][b] for b in BUCKETS[:-1])

        if (flags["uncached_core"] or (cnt_sum == 0 and pos_sum == 0.0)) and customers:
            metrics = _compute_pending_dues_buckets(
                customers=customers,
                as_of_date=block_date,
                total_aum_cr=aum_cr,
                cust_count=cust_cnt,
            )
        elif flags["uncached_ratios"] or not flags["has_pos_aum"] or not flags["has_pct_cust"]:
            metrics = _finalize_bucket_ratios(metrics)

        return {
            "date_str": date_str,
            "snapshot_date": block_date,
            "metrics": metrics,
        }
    finally:
        wb_val.close()
        wb_formula.close()


def _extract_bucketwise_from_csv(
    file_bytes: bytes,
    filename: str,
    snapshot_date: datetime.date,
) -> Dict[str, Any]:
    """Scan CSV rows for a 'BucketWise' table; raise if absent."""
    decoded = None
    for enc in ("utf-8-sig", "utf-8", "latin1"):
        try:
            decoded = file_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        raise ValueError(f"No 'BucketWise' summary table found in {filename}")

    rows = [list(r) for r in csv.reader(io.StringIO(decoded))]
    r_anchor: Optional[int] = None
    c_anchor: Optional[int] = None
    col_map: Dict[str, int] = {}

    for r_i, row in enumerate(rows):
        for c_i, cell_val in enumerate(row):
            if _norm_text(cell_val) == "bucketwise":
                tmp_map: Dict[str, int] = {}
                for hc in range(c_i + 1, min(len(row), c_i + 15)):
                    b_name = _match_bucket_col_label(row[hc])
                    if b_name and b_name not in tmp_map:
                        tmp_map[b_name] = hc
                if len(tmp_map) >= 4:
                    r_anchor = r_i
                    c_anchor = c_i
                    col_map = tmp_map
                    break
        if r_anchor is not None:
            break

    if r_anchor is None or c_anchor is None:
        raise ValueError(f"No 'BucketWise' summary table found in {filename}")

    extracted_dt: Optional[datetime.date] = None
    if r_anchor > 0:
        prev_row = rows[r_anchor - 1]
        for cc in [c_anchor] + [col_map[b] for b in BUCKETS if b in col_map]:
            if cc < len(prev_row):
                extracted_dt = _extract_date_candidate(prev_row[cc])
                if extracted_dt is not None:
                    break

    snap_dt = extracted_dt or snapshot_date
    metrics = _empty_bucket_metrics()
    has_ratios = {"pos_aum": False, "pct_cust": False}

    for r in range(r_anchor + 1, min(len(rows), r_anchor + 13)):
        row = rows[r]
        lbl = _norm_text(row[c_anchor]) if c_anchor < len(row) else ""
        if not lbl:
            continue
        if lbl == "bucketwise":
            break

        if lbl == "count":
            for b in BUCKETS[:-1]:
                ci = col_map.get(b)
                v = _parse_bucket_number(row[ci]) if (ci is not None and ci < len(row)) else None
                metrics["Count"][b] = int(round(v)) if v is not None else 0
            ci_tot = col_map.get("Total")
            v_tot = _parse_bucket_number(row[ci_tot]) if (ci_tot is not None and ci_tot < len(row)) else None
            metrics["Count"]["Total"] = int(round(v_tot)) if v_tot is not None else sum(
                metrics["Count"][b] for b in BUCKETS[:-1]
            )
        elif lbl in ("pos (value)", "pos(value)", "pos"):
            for b in BUCKETS[:-1]:
                ci = col_map.get(b)
                v = _parse_bucket_number(row[ci]) if (ci is not None and ci < len(row)) else None
                metrics["POS (value)"][b] = float(v) if v is not None else 0.0
            ci_tot = col_map.get("Total")
            v_tot = _parse_bucket_number(row[ci_tot]) if (ci_tot is not None and ci_tot < len(row)) else None
            metrics["POS (value)"]["Total"] = float(v_tot) if v_tot is not None else round(
                sum(metrics["POS (value)"][b] for b in BUCKETS[:-1]), 6
            )
        elif lbl == "total aum":
            found = None
            for b in BUCKETS:
                ci = col_map.get(b)
                v = _parse_bucket_number(row[ci]) if (ci is not None and ci < len(row)) else None
                if v is not None:
                    found = float(v)
                    break
            for b in BUCKETS:
                metrics["Total AUM"][b] = found if found is not None else 0.0
        elif lbl == "cust count":
            found_c = None
            for b in BUCKETS:
                ci = col_map.get(b)
                v = _parse_bucket_number(row[ci]) if (ci is not None and ci < len(row)) else None
                if v is not None:
                    found_c = int(round(v))
                    break
            for b in BUCKETS:
                metrics["Cust Count"][b] = found_c if found_c is not None else 0
        elif lbl in ("pos/aum", "pos / aum"):
            has_ratios["pos_aum"] = True
            for b in BUCKETS:
                ci = col_map.get(b)
                v = _parse_bucket_percent(row[ci]) if (ci is not None and ci < len(row)) else None
                metrics["POS/AUM"][b] = float(v) if v is not None else 0.0
        elif lbl in ("% in cust count", "%in cust count"):
            has_ratios["pct_cust"] = True
            for b in BUCKETS:
                ci = col_map.get(b)
                v = _parse_bucket_percent(row[ci]) if (ci is not None and ci < len(row)) else None
                metrics["% in Cust Count"][b] = float(v) if v is not None else 0.0

    if not has_ratios["pos_aum"] or not has_ratios["pct_cust"]:
        metrics = _finalize_bucket_ratios(metrics)

    return {
        "date_str": snap_dt.strftime("%d-%m-%Y"),
        "snapshot_date": snap_dt,
        "metrics": metrics,
    }


def compute_month_end_bucket_summary(
    file_bytes: bytes,
    filename: str,
    snapshot_date: datetime.date,
) -> Dict[str, Any]:
    """
    Directly extract the existing 'BucketWise' summary table from an uploaded Excel
    workbook using openpyxl.load_workbook(..., data_only=True), preserving exact
    Count, POS (value) in Crores, Total AUM, Cust Count, POS/AUM, and % in Cust Count.
    Never silently recalculates from raw Pending Dues rows.
    """
    ext = Path(filename).suffix.lower()

    if ext == ".csv":
        return _extract_bucketwise_from_csv(file_bytes, filename, snapshot_date)

    if ext == ".xls" and file_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError(
            f"No 'BucketWise' summary table found in {filename} "
            "(legacy binary .xls format cannot be read directly — please save as .xlsx)."
        )

    try:
        wb_val = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        wb_formula = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)
    except Exception as exc:
        raise ValueError(f"No 'BucketWise' summary table found in {filename} ({exc}).") from exc

    try:
        anchor = _find_first_bucketwise_anchor(wb_val, prefer_sheet="Bucket Movement")
        if anchor is None:
            raise ValueError(f"No 'BucketWise' summary table found in {filename}")

        ws_val, r_anchor, c_anchor, col_map = anchor
        ws_f = wb_formula[ws_val.title]
        snap_dt, date_str, metrics, flags = _read_bucketwise_block(
            ws_val=ws_val,
            ws_formula=ws_f,
            r_anchor=r_anchor,
            c_anchor=c_anchor,
            col_map=col_map,
            filename=filename,
            fallback_date=snapshot_date,
            strict_uncached=True,
        )

        # Only compute ratios if the source BucketWise block omitted those two ratio rows altogether
        if not flags["has_pos_aum"] or not flags["has_pct_cust"]:
            aum_default = float(metrics["Total AUM"].get("0-30") or metrics["Total AUM"].get("Total") or 0.0)
            cust_default = float(metrics["Cust Count"].get("0-30") or metrics["Cust Count"].get("Total") or 0.0)
            for b in BUCKETS:
                if not flags["has_pos_aum"]:
                    metrics["POS/AUM"][b] = (
                        round(float(metrics["POS (value)"].get(b, 0.0)) / aum_default, 6)
                        if aum_default > 0
                        else 0.0
                    )
                if not flags["has_pct_cust"]:
                    metrics["% in Cust Count"][b] = (
                        round(float(metrics["Count"].get(b, 0)) / cust_default, 6)
                        if cust_default > 0
                        else 0.0
                    )

        return {
            "date_str": date_str,
            "snapshot_date": snap_dt,
            "metrics": metrics,
        }
    finally:
        wb_val.close()
        wb_formula.close()


def _write_static_bucket_block(
    ws,
    start_row: int,
    start_col: int,
    banner_title: str,
    metrics: Dict[str, Dict[str, float]],
) -> int:
    """
    Write a formatted 8-row BucketWise table starting at (start_row, start_col)
    matching excel_writer.py's exact styling, borders, fonts, and zero-as-dash formats,
    writing the exact extracted values verbatim across all 6 metric rows.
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

    # Row: Count (verbatim values)
    ws.row_dimensions[row_count].height = 20
    lbl_cnt = ws.cell(row_count, start_col, "Count")
    lbl_cnt.font = FONT_DATA
    lbl_cnt.border = THIN_BORDER
    m_cnt = metrics.get("Count", {})
    for offset, b in enumerate(BUCKETS, start=1):
        cl = ws.cell(row_count, start_col + offset, int(round(float(m_cnt.get(b, 0) or 0))))
        cl.font = FONT_DATA_BOLD if b == "Total" else FONT_DATA
        cl.number_format = FORMAT_INTEGER
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: POS (value) in Crores (verbatim values)
    ws.row_dimensions[row_pos].height = 20
    lbl_pos = ws.cell(row_pos, start_col, "POS (value)")
    lbl_pos.font = FONT_DATA
    lbl_pos.border = THIN_BORDER
    m_pos = metrics.get("POS (value)", {})
    for offset, b in enumerate(BUCKETS, start=1):
        cl = ws.cell(row_pos, start_col + offset, float(m_pos.get(b, 0.0) or 0.0))
        cl.font = FONT_DATA_BOLD if b == "Total" else FONT_DATA
        cl.number_format = FORMAT_DECIMAL_2
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: Total AUM (verbatim value across all 5 bucket columns)
    ws.row_dimensions[row_aum].height = 20
    lbl_aum = ws.cell(row_aum, start_col, "Total AUM")
    lbl_aum.font = FONT_DATA
    lbl_aum.border = THIN_BORDER
    m_aum = metrics.get("Total AUM", {})
    aum_val = float(next((m_aum[b] for b in BUCKETS if float(m_aum.get(b) or 0.0) > 0), 0.0))
    for offset in range(1, 6):
        cl = ws.cell(row_aum, start_col + offset, aum_val)
        cl.number_format = FORMAT_DECIMAL_2
        cl.font = FONT_DATA
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: Cust Count (verbatim value across all 5 bucket columns)
    ws.row_dimensions[row_cust].height = 20
    lbl_cust = ws.cell(row_cust, start_col, "Cust Count")
    lbl_cust.font = FONT_DATA
    lbl_cust.border = THIN_BORDER
    m_cust = metrics.get("Cust Count", {})
    cust_val = int(round(float(next((m_cust[b] for b in BUCKETS if float(m_cust.get(b) or 0.0) > 0), 0))))
    for offset in range(1, 6):
        cl = ws.cell(row_cust, start_col + offset, cust_val)
        cl.number_format = FORMAT_INTEGER
        cl.font = FONT_DATA
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: POS/AUM (verbatim extracted values)
    ws.row_dimensions[row_pos_aum].height = 20
    lbl_pa = ws.cell(row_pos_aum, start_col, "POS/AUM")
    lbl_pa.font = FONT_DATA_BOLD
    lbl_pa.border = THIN_BORDER
    m_pa = metrics.get("POS/AUM", {})
    for offset, b in enumerate(BUCKETS, start=1):
        cl = ws.cell(row_pos_aum, start_col + offset, float(m_pa.get(b, 0.0) or 0.0))
        cl.number_format = FORMAT_PERCENT
        cl.font = FONT_DATA_BOLD
        cl.alignment = Alignment(horizontal="right", vertical="center")
        cl.border = THIN_BORDER

    # Row: % in Cust Count (verbatim extracted values)
    ws.row_dimensions[row_pct_cust].height = 20
    lbl_pc = ws.cell(row_pct_cust, start_col, "% in Cust Count")
    lbl_pc.font = FONT_DATA_BOLD
    lbl_pc.border = THIN_BORDER
    m_pc = metrics.get("% in Cust Count", {})
    for offset, b in enumerate(BUCKETS, start=1):
        cl = ws.cell(row_pct_cust, start_col + offset, float(m_pc.get(b, 0.0) or 0.0))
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
      1. Overwrite the top BucketWise block's Total AUM & Cust Count rows (A..F) with
         exact values copied from an uploaded file matching the top block date, or
         from the Baseline CE workbook's own BucketWise summary.
      2. Render Previous Baseline Bucket side-by-side at H5:M12 (1 spacer col G)
         immediately to the right of Today's BucketWise block (A5:F12).
      3. If month_end_summaries has historical blocks, sort newest-first and write each
         block verbatim into the historical BucketWise section (Rows 14+) preserving
         styling and zero-as-dash number formats.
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
            if _norm_text(ws.cell(r, 1).value) == "bucketwise":
                top_bucket_row = r
                break

        top_banner_row = max(5, top_bucket_row - 1)
        top_block_dt = _extract_date_candidate(ws.cell(top_banner_row, 1).value)
        if top_block_dt is None:
            top_block_dt = _extract_date_candidate(ws.cell(2, 9).value)

        # Resolve authoritative Total AUM & Cust Count for the top block
        top_aum, top_cust = _extract_aum_and_cust(
            previous_baseline_summary.get("metrics") or {}, fallback_custs=0
        )
        remaining_me: List[Dict[str, Any]] = []
        if month_end_summaries:
            matched_top_me = None
            for me in month_end_summaries:
                me_dt = me.get("snapshot_date") or _extract_date_candidate(me.get("date_str"))
                if top_block_dt is not None and me_dt == top_block_dt:
                    matched_top_me = me
                else:
                    remaining_me.append(me)
            if matched_top_me is not None:
                me_aum, me_cust = _extract_aum_and_cust(matched_top_me.get("metrics") or {}, fallback_custs=0)
                if me_aum > 0:
                    top_aum = me_aum
                if me_cust > 0:
                    top_cust = me_cust

        # Overwrite Total AUM and Cust Count on the top live block (cols B..F)
        row_aum_top = None
        row_cust_top = None
        for r in range(top_bucket_row + 1, min(ws.max_row + 1, top_bucket_row + 12)):
            lbl = _norm_text(ws.cell(r, 1).value)
            if not lbl:
                continue
            if lbl == "bucketwise":
                break
            if lbl == "total aum":
                row_aum_top = r
            elif lbl == "cust count":
                row_cust_top = r

        if row_aum_top is not None and top_aum > 0:
            for c_idx in range(2, 7):
                cl = ws.cell(row_aum_top, c_idx, top_aum)
                cl.number_format = FORMAT_DECIMAL_2
                cl.font = FONT_DATA
                cl.alignment = Alignment(horizontal="right", vertical="center")
                cl.border = THIN_BORDER

        if row_cust_top is not None and top_cust > 0:
            for c_idx in range(2, 7):
                cl = ws.cell(row_cust_top, c_idx, top_cust)
                cl.number_format = FORMAT_INTEGER
                cl.font = FONT_DATA
                cl.alignment = Alignment(horizontal="right", vertical="center")
                cl.border = THIN_BORDER

        # 1. Write Previous Baseline Bucket side-by-side in Columns H..M (Cols 8..13)
        prev_date_str = previous_baseline_summary.get("date_str") or "Unknown"
        prev_metrics = previous_baseline_summary.get("metrics") or _empty_bucket_metrics()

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

        ws.column_dimensions["G"].width = 4
        ws.column_dimensions["H"].width = 18
        for col_let in ("I", "J", "K", "L", "M"):
            ws.column_dimensions[col_let].width = 13

        # 2. Dynamic Historical Month-End Blocks (when historical month-end blocks exist)
        if remaining_me:
            hist_start_row = top_banner_row + 9  # Row 14 when top_banner_row == 5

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
                remaining_me,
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
