"""
loader.py — Auto-File Detector & Dual-Mode Parser
Production-grade, pure Python (no pandas/numpy) module for NBFC Collection Efficiency.
Supports Day 1 Single-Sheet Legacy Master & Day 2+ Branded Multi-Sheet Workbooks.
"""

import os
import re
import csv
import datetime
import calendar
from pathlib import Path
from typing import Dict, List, Tuple, Any, Optional
import openpyxl

MONTH_REGEX = re.compile(r"^[A-Z][a-z]{2}-\d{2}$")
FY_REGEX = re.compile(r"^FY\s*\d{4}-\d{2}$", re.IGNORECASE)


def ensure_directories(config: Dict[str, Any], base_dir: Path) -> Dict[str, Path]:
    """Auto-creates missing project directories on startup."""
    dirs = {
        "assets": base_dir / config.get("assets_dir", "assets"),
        "backups": base_dir / "00_Backups",
        "receipts": base_dir / config.get("receipts_dir", "01_Daily_Receipts"),
        "outputs": base_dir / config.get("outputs_dir", "02_Daily_Outputs"),
        "logs": base_dir / config.get("logs_dir", "03_Logs"),
    }
    for d in dirs.values():
        d.mkdir(parents=True, exist_ok=True)
    return dirs


def normalize_loan_id(raw_id: Any) -> str:
    """Normalize Loan ID to uppercase stripped string without trailing .0."""
    if raw_id is None:
        return ""
    val_str = str(raw_id).strip()
    if val_str.endswith(".0"):
        # E.g. 1001.0 -> 1001
        val_str = val_str[:-2]
    return val_str.upper()


def parse_float(val: Any) -> float:
    """Safely convert cell value to float, handling None, strings with commas, etc."""
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "").replace("₹", "").replace("$", "")
    if not s or s == "-" or s.lower() == "nan" or s.lower() == "null":
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_date(val: Any) -> Optional[datetime.date]:
    """Safely convert Excel cell value (date, datetime, serial number, or string) to datetime.date."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, (int, float)):
        serial = int(val)
        if 20000 <= serial <= 80000:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=serial)
        return None

    s = " ".join(str(val).replace("\xa0", " ").split()).strip()
    if not s or s.upper() in ("NONE", "NULL", "NA", "N/A", "-"):
        return None

    if re.fullmatch(r"\d{5}(?:\.0+)?", s):
        serial = int(float(s))
        if 20000 <= serial <= 80000:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=serial)

    formats = (
        "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d.%m.%Y",
        "%d-%b-%Y", "%d-%b-%y", "%d %b %Y", "%d %b %y",
        "%d-%m-%y", "%d/%m/%y", "%d.%m.%y",
        "%Y-%m-%d %H:%M:%S", "%d-%m-%Y %H:%M:%S", "%d/%m/%Y %H:%M:%S",
    )
    for fmt in formats:
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    if " " in s:
        date_part = s.split(" ")[0]
        for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%d-%b-%Y", "%d-%b-%y"):
            try:
                return datetime.datetime.strptime(date_part, fmt).date()
            except ValueError:
                pass
    return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = str(val).strip()
    if not s:
        return None
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%b-%Y", "%d-%b-%y"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def format_month_year(dt: datetime.date) -> str:
    """Format date to 'MMM-YY' (e.g. Nov-26)."""
    return dt.strftime("%b-%y")


def parse_month_col_header(header_val: Any) -> Optional[str]:
    """
    Check if a column header represents a monthly due column (e.g. 'Nov-26').
    Handles string 'Nov-26' and openpyxl datetime objects formatted as month-year.
    Strictly excludes FY subtotal columns.
    """
    if header_val is None:
        return None
    if isinstance(header_val, (datetime.datetime, datetime.date)):
        return header_val.strftime("%b-%y")
    s = str(header_val).strip()
    if FY_REGEX.match(s):
        return None
    if MONTH_REGEX.match(s):
        return s
    # Check if string date like '01-11-2026' or '2026-11-01'
    dt = parse_date(s)
    if dt:
        return dt.strftime("%b-%y")
    return None


def find_baseline_file(outputs_dir: Path, run_date: datetime.date) -> Tuple[Optional[Path], bool]:
    """
    Auto-detect baseline Excel file from outputs_dir with Double-Run Protection:
    - Ignores lock files (~$*)
    - Ignores files dated >= run_date
    - Returns (path, is_legacy_day1)
    """
    pattern = re.compile(r"^Collection_Efficiency_(\d{2}-\d{2}-\d{4})\.xlsx$", re.IGNORECASE)
    dated_files: List[Tuple[datetime.date, Path]] = []
    other_xlsx: List[Path] = []

    if not outputs_dir.exists():
        return None, True

    for p in outputs_dir.glob("*.xlsx"):
        if p.name.startswith("~$"):
            continue
        m = pattern.match(p.name)
        if m:
            try:
                f_date = datetime.datetime.strptime(m.group(1), "%d-%m-%Y").date()
                if f_date < run_date:  # strictly earlier than run_date
                    dated_files.append((f_date, p))
            except ValueError:
                pass
        else:
            other_xlsx.append(p)

    if dated_files:
        # Pick the most recent dated file strictly before run_date
        dated_files.sort(key=lambda x: x[0], reverse=True)
        return dated_files[0][1], False

    # Fallback to latest modified non-dated .xlsx file (Day 1 legacy baseline)
    if other_xlsx:
        other_xlsx.sort(key=lambda p: p.stat().st_mtime, reverse=True)
        return other_xlsx[0], True

    return None, True


def find_receipt_file(receipts_dir: Path) -> Optional[Path]:
    """
    Auto-detect most recently modified .xlsx, .xls, or .csv receipt file.
    Ignores ~$ lock files.
    """
    if not receipts_dir.exists():
        return None
    candidates = []
    for ext in ("*.xlsx", "*.xls", "*.csv"):
        for p in receipts_dir.glob(ext):
            if not p.name.startswith("~$"):
                candidates.append(p)
    if not candidates:
        return None
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0]


def load_receipts(receipt_path: Path, col_mapping: Dict[str, str]) -> List[Dict[str, Any]]:
    """
    Load receipts from .csv or .xlsx into a normalized list of dicts:
    [{'loan_id': '...', 'paid_amount': float, 'receipt_date': datetime.date}, ...]
    """
    receipts: List[Dict[str, Any]] = []
    loan_col_name = col_mapping.get("loan_id", "Loan ID").strip().lower()
    amount_col_name = col_mapping.get("paid_amount", "Paid Amount").strip().lower()
    date_col_name = col_mapping.get("receipt_date", "Receipt Date").strip().lower()

    if receipt_path.suffix.lower() == ".csv":
        encodings = ["utf-8-sig", "utf-8", "latin1"]
        lines = []
        for enc in encodings:
            try:
                with open(receipt_path, "r", encoding=enc) as f:
                    reader = csv.reader(f)
                    lines = [r for r in reader]
                break
            except UnicodeDecodeError:
                continue

        if not lines:
            return receipts

        # Scan for header row
        hdr_idx = 0
        header_map: Dict[str, int] = {}
        for idx, row in enumerate(lines[:10]):
            row_lower = [str(c).strip().lower() for c in row]
            if any(loan_col_name in c for c in row_lower) and any(amount_col_name in c for c in row_lower):
                hdr_idx = idx
                for c_idx, c in enumerate(row_lower):
                    if loan_col_name in c:
                        header_map["loan_id"] = c_idx
                    elif amount_col_name in c:
                        header_map["paid_amount"] = c_idx
                    elif date_col_name in c:
                        header_map["receipt_date"] = c_idx
                break

        for row in lines[hdr_idx + 1:]:
            if not row or not any(row):
                continue
            lid_idx = header_map.get("loan_id", 0)
            amt_idx = header_map.get("paid_amount", 1)
            dt_idx = header_map.get("receipt_date", 2)

            raw_lid = row[lid_idx] if lid_idx < len(row) else ""
            raw_amt = row[amt_idx] if amt_idx < len(row) else 0.0
            raw_dt = row[dt_idx] if dt_idx < len(row) else None

            lid = normalize_loan_id(raw_lid)
            if not lid:
                continue
            amt = parse_float(raw_amt)
            dt = parse_date(raw_dt) or datetime.date.today()
            receipts.append({"loan_id": lid, "paid_amount": amt, "receipt_date": dt})

    else:
        # Excel .xlsx / .xls
        wb = openpyxl.load_workbook(receipt_path, data_only=True)
        ws = wb.active
        hdr_row = 1
        header_map = {}

        for r in range(1, min(15, ws.max_row + 1)):
            row_vals = [str(ws.cell(r, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
            if any(loan_col_name in c for c in row_vals) and any(amount_col_name in c for c in row_vals):
                hdr_row = r
                for c_idx, c in enumerate(row_vals, start=1):
                    if loan_col_name in c:
                        header_map["loan_id"] = c_idx
                    elif amount_col_name in c:
                        header_map["paid_amount"] = c_idx
                    elif date_col_name in c:
                        header_map["receipt_date"] = c_idx
                break

        for r in range(hdr_row + 1, ws.max_row + 1):
            lid_c = header_map.get("loan_id", 1)
            amt_c = header_map.get("paid_amount", 2)
            dt_c = header_map.get("receipt_date", 3)

            raw_lid = ws.cell(r, lid_c).value
            raw_amt = ws.cell(r, amt_c).value
            raw_dt = ws.cell(r, dt_c).value

            lid = normalize_loan_id(raw_lid)
            if not lid:
                continue
            amt = parse_float(raw_amt)
            dt = parse_date(raw_dt) or datetime.date.today()
            receipts.append({"loan_id": lid, "paid_amount": amt, "receipt_date": dt})

    return receipts


# ---------------------------------------------------------------------------
# ANCHOR SCANNERS FOR PENDING DUES, COLLECTION EFFICIENCY, BUCKET MOVEMENT
# ---------------------------------------------------------------------------

def scan_pending_dues(ws) -> Tuple[List[Dict[str, Any]], List[str], List[str], Dict[str, Any]]:
    """
    Locates and extracts the Pending Dues table using anchor scanning:
    - Finds row with 'CUSTOMER NAME', 'Last Arrear Date', and 'DPD'.
    - Column left of 'CUSTOMER NAME' is 'Loan ID'.
    - Dynamic reverse-chronological monthly columns + FY subtotal columns.
    - Recomputes Total Overdues, DPD, and NPA Status fresh in pure Python.
    Returns: (customers_list, ordered_columns, monthly_columns, metadata)
    """
    anchor_row = None
    cust_col = None
    max_r = ws.max_row
    max_c = ws.max_column

    # Search for header row
    for r in range(1, min(30, max_r + 1)):
        row_vals = [str(ws.cell(r, c).value or "").strip().upper() for c in range(1, max_c + 1)]
        has_cust = any("CUSTOMER NAME" in v or "CUST NAME" in v for v in row_vals)
        has_arrear = any("LAST ARREAR" in " ".join(v.split()) or "ARREAR DATE" in " ".join(v.split()) for v in row_vals)
        has_dpd = any(v == "DPD" or " DPD" in v or "DPD " in v for v in row_vals)
        if has_cust and has_arrear and has_dpd:
            anchor_row = r
            for c_idx, v in enumerate(row_vals, start=1):
                if "CUSTOMER NAME" in v or "CUST NAME" in v:
                    cust_col = c_idx
            break

    if not anchor_row:
        raise ValueError("Anchor error: Could not find Pending Dues header row (CUSTOMER NAME, Last Arrear Date, DPD).")

    anchor_vals = [str(ws.cell(anchor_row, c).value or "").strip().upper() for c in range(1, max_c + 1)]
    loan_id_col = None
    for c_idx, v in enumerate(anchor_vals, start=1):
        if "TCS LAN" in v:
            loan_id_col = c_idx
            break
    if not loan_id_col:
        for c_idx, v in enumerate(anchor_vals, start=1):
            if v in ("LOAN ID", "LOAN_ID", "LAN"):
                loan_id_col = c_idx
                break
    if not loan_id_col:
        loan_id_col = max(1, cust_col - 1)
    loan_id_hdr = str(ws.cell(anchor_row, loan_id_col).value or "TCS LAN").strip()
    if not loan_id_hdr:
        loan_id_hdr = "TCS LAN"

    # Map all header columns
    col_names = []
    monthly_cols = []
    fy_cols = []
    header_indices: Dict[str, int] = {}

    for c in range(1, max_c + 1):
        raw_val = ws.cell(anchor_row, c).value
        if c != loan_id_col and c != cust_col and (raw_val is None or not str(raw_val).strip()):
            continue
        if c == loan_id_col:
            name = loan_id_hdr
        elif c == cust_col:
            name = "CUSTOMER NAME"
        else:
            m_header = parse_month_col_header(raw_val)
            if m_header:
                name = m_header
                monthly_cols.append(name)
            elif raw_val and FY_REGEX.match(str(raw_val).strip()):
                name = str(raw_val).strip()
                fy_cols.append(name)
            else:
                s = " ".join(str(raw_val or "").replace("\xa0", " ").split())
                s_upper = s.upper()
                if "PRODUCT TYPE" in s_upper:
                    name = "PRODUCT TYPE"
                elif "EMI DATE" in s_upper:
                    name = "EMI date"
                elif "LAST ARREAR" in s_upper or "ARREAR DATE" in s_upper:
                    name = "Last Arrear Date"
                elif "NPA STATUS" in s_upper:
                    name = "NPA Status"
                elif s_upper == "DPD":
                    name = "DPD"
                elif "TOTAL EMI" in s_upper:
                    name = "Total EMI"
                elif "TOTAL OVERDUE" in s_upper:
                    name = "Total Overdues"
                elif "TOTAL OUTSTANDING" in s_upper or "POS" in s_upper:
                    name = "Total Outstanding"
                elif s_upper == "AFC":
                    name = "AFC"
                elif s_upper == "CBC":
                    name = "CBC"
                else:
                    name = s if s else f"Col_{c}"

        col_names.append(name)
        header_indices[name] = c

    # Read customer rows downward until blank or summary row
    customers: List[Dict[str, Any]] = []
    for r in range(anchor_row + 1, max_r + 1):
        first_10_upper = [
            str(ws.cell(r, c).value or "").strip().upper()
            for c in range(1, min(11, max_c + 1))
        ]
        if any(
            v in ("TOTAL", "GRAND TOTAL", "SUBTOTAL", "SUMMARY")
            or v.startswith(("TOTAL ", "GRAND TOTAL ", "SUBTOTAL "))
            for v in first_10_upper
        ):
            break

        raw_lid = ws.cell(r, loan_id_col).value
        raw_cust = ws.cell(r, cust_col).value
        if raw_lid is None and raw_cust is None:
            # Stop immediately if this row is an unlabeled Total/SUM row
            unlabeled_sum = sum(
                parse_float(ws.cell(r, header_indices[m]).value) for m in monthly_cols
            )
            if unlabeled_sum > 0.01:
                break
            # Check next row before breaking to avoid single blank row gap
            if r + 1 <= max_r and ws.cell(r + 1, loan_id_col).value is None:
                break
            continue

        lid_str = normalize_loan_id(raw_lid)
        cust_str = str(raw_cust or "").strip()
        if not lid_str and not cust_str:
            continue
        if cust_str.upper() in ("TOTAL", "GRAND TOTAL", "SUBTOTAL", "SUMMARY") or lid_str.upper() in ("TOTAL", "GRAND TOTAL", "SUBTOTAL"):
            break

        # Extract fields
        prod = str(ws.cell(r, header_indices.get("PRODUCT TYPE", cust_col + 1)).value or "Home Loan").strip()
        emi_dt_raw = ws.cell(r, header_indices.get("EMI date", cust_col + 2)).value
        arrear_dt_raw = ws.cell(r, header_indices.get("Last Arrear Date", cust_col + 3)).value

        # Monthly dues
        monthly_dues: Dict[str, float] = {}
        for m_col in monthly_cols:
            c_idx = header_indices[m_col]
            monthly_dues[m_col] = parse_float(ws.cell(r, c_idx).value)

        # FY subtotals
        fy_subtotals: Dict[str, float] = {}
        for f_col in fy_cols:
            c_idx = header_indices[f_col]
            fy_subtotals[f_col] = parse_float(ws.cell(r, c_idx).value)

        total_emi = parse_float(ws.cell(r, header_indices.get("Total EMI", max_c)).value)
        total_outstanding = parse_float(ws.cell(r, header_indices.get("Total Outstanding", max_c)).value)
        afc = parse_float(ws.cell(r, header_indices.get("AFC", max_c)).value)
        cbc = parse_float(ws.cell(r, header_indices.get("CBC", max_c)).value)

        # CRITICAL RECOMPUTATION RULE: Recompute opening Total Overdues fresh from monthly columns!
        opening_overdues = round(sum(monthly_dues.values()), 2)
        parsed_arrear_dt = parse_date(arrear_dt_raw)
        parsed_emi_dt = parse_date(emi_dt_raw)

        extra_fields: Dict[str, Any] = {}
        std_names = {
            loan_id_hdr, "CUSTOMER NAME", "PRODUCT TYPE", "EMI date",
            "Last Arrear Date", "NPA Status", "DPD", "Total EMI",
            "Total Overdues", "Total Outstanding", "AFC", "CBC"
        }
        for cname in col_names:
            if cname not in std_names and cname not in monthly_dues and cname not in fy_subtotals:
                extra_fields[cname] = ws.cell(r, header_indices[cname]).value

        customers.append({
            "loan_id": lid_str,
            "extra_fields": extra_fields,
            "customer_name": cust_str,
            "product_type": prod,
            "emi_date": parsed_emi_dt or emi_dt_raw,
            "last_arrear_date": parsed_arrear_dt,
            "monthly_dues": monthly_dues,
            "fy_subtotals": fy_subtotals,
            "total_emi": total_emi,
            "total_overdues": opening_overdues,
            "total_outstanding": total_outstanding,
            "afc": afc,
            "cbc": cbc,
            "opening_overdue_raw": opening_overdues,
        })

    metadata = {
        "anchor_row": anchor_row,
        "loan_id_col": loan_id_col,
        "cust_col": cust_col,
        "loan_id_hdr": loan_id_hdr,
        "header_indices": header_indices,
        "fy_cols": fy_cols,
    }
    return customers, col_names, monthly_cols, metadata


def scan_collection_efficiency(ws) -> Dict[str, Any]:
    """
    Locates and extracts the Collection Efficiency table anywhere on the sheet:
    - Scans all rows (not capped at row 40) and ignores title banners by verifying
      that 'Opening Overdue' appears within the next 4 rows below the anchor.
    - Stops scanning date columns before any adjacent 'BucketWise' block.
    - Reads particulars down through 'No.of.Pending Cases', tolerating single blank rows.
    """
    anchor_r = None
    anchor_c = None
    max_r = ws.max_row
    max_c = ws.max_column

    def _has_opening_below(row_i: int, col_i: int) -> bool:
        for rr in range(row_i + 1, min(row_i + 5, max_r + 1)):
            nv = str(ws.cell(rr, col_i).value or "").strip().upper()
            if "OPENING OVERDUE" in nv:
                return True
        return False

    # Pass 1: Look for 'Collection Efficiency' or 'Particulars' with 'Opening Overdue' below
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            val = str(ws.cell(r, c).value or "").strip().upper()
            if ("COLLECTION EFFICIENCY" in val and "RECOVERY" not in val) or ("PARTICULARS" in val):
                if _has_opening_below(r, c):
                    anchor_r = r
                    anchor_c = c
                    break
        if anchor_r:
            break

    # Pass 2: Fallback directly to 'Opening Overdue NPA' row (anchor 1 row above)
    if not anchor_r:
        for r in range(2, max_r + 1):
            for c in range(1, max_c + 1):
                val = str(ws.cell(r, c).value or "").strip().upper()
                if "OPENING OVERDUE NPA" in val:
                    anchor_r = r - 1
                    anchor_c = c
                    break
            if anchor_r:
                break

    if not anchor_r:
        raise ValueError("Anchor error: Could not find Collection Efficiency table anchor.")

    def _extract_dates_on_row(row_i: int) -> List[Tuple[str, int]]:
        found: List[Tuple[str, int]] = []
        for c in range(anchor_c + 1, max_c + 1):
            # Stop before adjacent side-by-side BucketWise table
            if row_i + 1 <= max_r:
                below_v = str(ws.cell(row_i + 1, c).value or "").strip().replace(" ", "").lower()
                if below_v == "bucketwise":
                    break
            cell_val = ws.cell(row_i, c).value
            dt = parse_date(cell_val)
            if dt:
                found.append((dt.strftime("%d-%m-%Y"), c))
            elif cell_val is not None and str(cell_val).strip():
                s = str(cell_val).strip()
                if re.match(r"^\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}$", s):
                    found.append((s.replace("/", "-").replace(".", "-"), c))
                elif found:
                    break
            elif found:
                break
        return found

    date_cols = _extract_dates_on_row(anchor_r)
    date_row_used = anchor_r
    if not date_cols and anchor_r + 1 <= max_r:
        date_cols = _extract_dates_on_row(anchor_r + 1)
        date_row_used = anchor_r + 1

    # Read particulars rows downward
    particulars_data: Dict[str, Dict[str, float]] = {}
    row_labels_ordered: List[str] = []
    start_r = date_row_used + 1
    blank_streak = 0

    for r in range(start_r, min(start_r + 35, max_r + 1)):
        lbl = str(ws.cell(r, anchor_c).value or "").strip()
        if not lbl:
            blank_streak += 1
            if blank_streak >= 2:
                break
            continue
        blank_streak = 0

        row_labels_ordered.append(lbl)
        particulars_data[lbl] = {}
        for d_str, c_idx in date_cols:
            particulars_data[lbl][d_str] = parse_float(ws.cell(r, c_idx).value)

        lbl_clean = lbl.replace(" ", "").replace(".", "").upper()
        if "NOOFPENDINGCASES" in lbl_clean:
            break

    return {
        "anchor_r": anchor_r,
        "anchor_c": anchor_c,
        "date_cols": date_cols,
        "row_labels": row_labels_ordered,
        "data": particulars_data,
    }


def scan_bucket_movement(ws) -> List[Dict[str, Any]]:
    """
    Locates ALL occurrences of 'BucketWise' blocks in the worksheet.
    Handles blank spacer rows, any metric row ordering (including Cust Count below
    % in Cust Count), merged Total AUM / Cust Count cells, and bucket header variants.
    """
    blocks: List[Dict[str, Any]] = []
    max_r = ws.max_row
    max_c = ws.max_column

    def _norm_bucket(raw: str) -> str:
        s = raw.strip().lower().replace(" ", "").replace("to", "-")
        if "total" in s:
            return "Total"
        if "90+" in s or ">90" in s or "above90" in s or "91+" in s:
            return "90+"
        if "61" in s and "90" in s:
            return "61-90"
        if "31" in s and "60" in s:
            return "31-60"
        if "0" in s and "30" in s:
            return "0-30"
        return raw.strip()

    def _norm_metric(raw: str) -> str:
        u = raw.strip().upper()
        if "POS" in u and "AUM" in u:
            return "POS/AUM"
        if "POS" in u:
            return "POS (value)"
        if "TOTAL AUM" in u or u == "AUM":
            return "Total AUM"
        if "%" in u and "CUST" in u:
            return "% in Cust Count"
        if "CUST" in u and "COUNT" in u:
            return "Cust Count"
        if "COUNT" in u or "CASE" in u or u.startswith("NO.") or u.startswith("NO "):
            return "Count"
        return raw.strip()

    bucket_cells = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            v = str(ws.cell(r, c).value or "").strip()
            if v.replace(" ", "").lower() == "bucketwise":
                bucket_cells.append((r, c))

    for r, c in bucket_cells:
        # Date header is 1 row above (search across block width for merged/centered dates)
        date_hdr = None
        if r > 1:
            for oc in range(max(1, c - 1), min(max_c + 1, c + 7)):
                raw_dt = ws.cell(r - 1, oc).value
                dt = parse_date(raw_dt)
                if dt:
                    date_hdr = dt.strftime("%d-%m-%Y")
                    break
                elif raw_dt is not None and str(raw_dt).strip():
                    s_dt = str(raw_dt).strip()
                    if re.match(r"^\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}$", s_dt):
                        date_hdr = s_dt.replace("/", "-").replace(".", "-")
                        break

        # Read bucket headers to the right (supports merged BucketWise label cells)
        bucket_cols = []
        for bc in range(c + 1, min(max_c + 1, c + 12)):
            b_val = str(ws.cell(r, bc).value or "").strip()
            if b_val:
                bucket_cols.append((_norm_bucket(b_val), bc))
                if len(bucket_cols) >= 5:
                    break
            elif bucket_cols:
                break

        # Read metric rows downward (tolerate single blank rows; do not stop early on % row)
        metrics: Dict[str, Dict[str, float]] = {}
        row_order = []
        blank_streak = 0
        for mr in range(r + 1, min(max_r + 1, r + 11)):
            raw_lbl = ws.cell(mr, c).value
            m_lbl = str(raw_lbl or "").strip()
            if not m_lbl:
                blank_streak += 1
                if blank_streak >= 2:
                    break
                continue
            if m_lbl.replace(" ", "").lower() == "bucketwise":
                break
            if parse_date(raw_lbl) is not None:
                break
            blank_streak = 0

            norm_lbl = _norm_metric(m_lbl)
            row_order.append(norm_lbl)
            row_vals: Dict[str, float] = {}
            for b_name, bc_idx in bucket_cols:
                row_vals[b_name] = parse_float(ws.cell(mr, bc_idx).value)

            # Propagate single merged value for Total AUM / Cust Count across all columns
            if norm_lbl in ("Total AUM", "Cust Count"):
                non_zero = [v for v in row_vals.values() if abs(v) > 0]
                if non_zero:
                    fill_v = non_zero[0]
                    for b_name in row_vals:
                        if row_vals[b_name] == 0:
                            row_vals[b_name] = fill_v

            metrics[norm_lbl] = row_vals

        blocks.append({
            "anchor_r": r,
            "anchor_c": c,
            "date": date_hdr or "Unknown",
            "bucket_cols": bucket_cols,
            "row_order": row_order,
            "metrics": metrics,
        })

    return blocks


def scan_cleared_clients(ws) -> List[Dict[str, Any]]:
    """Reads existing Cleared Clients sheet if present."""
    cleared: List[Dict[str, Any]] = []
    if not ws:
        return cleared
    max_r = ws.max_row
    max_c = ws.max_column
    hdr_row = None
    headers = {}

    for r in range(1, min(15, max_r + 1)):
        row_vals = [str(ws.cell(r, c).value or "").strip().upper() for c in range(1, max_c + 1)]
        if any(("LOAN ID" in v or "TCS LAN" in v) for v in row_vals) and any("CUSTOMER NAME" in v for v in row_vals):
            hdr_row = r
            for c_idx, v in enumerate(row_vals, start=1):
                headers[v] = c_idx
            break

    if not hdr_row:
        return cleared

    for r in range(hdr_row + 1, max_r + 1):
        lid = normalize_loan_id(ws.cell(r, headers.get("TCS LAN", headers.get("LOAN ID", 1))).value)
        cust = str(ws.cell(r, headers.get("CUSTOMER NAME", 2)).value or "").strip()
        if not lid or cust.upper() in ("TOTAL", "GRAND TOTAL"):
            continue

        cleared.append({
            "loan_id": lid,
            "customer_name": cust,
            "product_type": str(ws.cell(r, headers.get("PRODUCT TYPE", 3)).value or "").strip(),
            "opening_overdue": parse_float(ws.cell(r, headers.get("OPENING OVERDUE", 4)).value),
            "last_paid_amount": parse_float(ws.cell(r, headers.get("LAST PAID AMOUNT", 5)).value),
            "last_paid_date": parse_date(ws.cell(r, headers.get("LAST PAID DATE", 6)).value),
            "previous_last_arrear_date": parse_date(ws.cell(r, headers.get("PREVIOUS LAST ARREAR DATE", 7)).value),
            "previous_npa_status": str(ws.cell(r, headers.get("PREVIOUS NPA STATUS", 8)).value or "").strip(),
            "cleared_as_of_date": parse_date(ws.cell(r, headers.get("CLEARED AS OF DATE", 9)).value),
            "excess_payment": parse_float(ws.cell(r, headers.get("EXCESS PAYMENT", 10)).value),
        })

    return cleared


# ---------------------------------------------------------------------------
# MAIN DUAL-MODE WORKBOOK LOADER
# ---------------------------------------------------------------------------

def load_baseline_workbook(baseline_path: Path) -> Dict[str, Any]:
    """
    Detects single-sheet vs multi-sheet layout and parses all 3 tables cleanly.
    Returns: {
        'mode': 'SINGLE_SHEET' | 'MULTI_SHEET',
        'pending_dues': (customers, col_names, monthly_cols, metadata),
        'collection_efficiency': parsed_ce_dict,
        'bucket_movement': parsed_bm_blocks,
        'cleared_clients': parsed_cleared_list
    }
    """
    wb = openpyxl.load_workbook(baseline_path, data_only=True)
    sheet_names = wb.sheetnames

    # Check for Day 2+ Multi-Sheet Mode
    has_pending = "Pending Dues" in sheet_names
    has_ce = "Collection Efficiency" in sheet_names
    has_bm = "Bucket Movement" in sheet_names

    if has_pending and has_ce and has_bm:
        mode = "MULTI_SHEET"
        pending_dues = scan_pending_dues(wb["Pending Dues"])
        collection_efficiency = scan_collection_efficiency(wb["Collection Efficiency"])
        bucket_movement = scan_bucket_movement(wb["Bucket Movement"])
        cleared_clients = scan_cleared_clients(wb["Cleared Clients"]) if "Cleared Clients" in sheet_names else []
    else:
        mode = "SINGLE_SHEET"
        # Everything on the active / first sheet
        ws = wb.active
        pending_dues = scan_pending_dues(ws)
        collection_efficiency = scan_collection_efficiency(ws)
        bucket_movement = scan_bucket_movement(ws)
        cleared_clients = []

    return {
        "mode": mode,
        "pending_dues": pending_dues,
        "collection_efficiency": collection_efficiency,
        "bucket_movement": bucket_movement,
        "cleared_clients": cleared_clients,
        "sheet_names": sheet_names,
    }

