"""
excel_writer.py — Branded OpenPyXL Report Generator
Generates executive-branded Excel workbooks with embedded logo,
live clickable formulas, Indian currency formatting (#,##,##0.00),
light-red NPA highlights (>90 DPD), and universal classic Excel functions.
"""

import os
import re
import datetime
from reconciler import parse_month_col_to_date, get_fy_for_month, FY_REGEX, MONTH_REGEX
from pathlib import Path
from typing import Dict, List, Tuple, Any, Optional
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from PIL import Image as PILImage


# ---------------------------------------------------------------------------
# COLOR PALETTE & STYLES (CALIBRI EXECUTIVE MIS PALETTE)
# ---------------------------------------------------------------------------

COLOR_NAVY = "1F4E78"        # Dark Navy for Title Banner
COLOR_SLATE = "E9EDF4"       # Soft Slate tint for Summary & As Of Date
COLOR_HEADER_BLUE = "9BC2E6" # Light blue for Table Headers & Key Ratios
COLOR_NPA_RED = "F4CCCC"     # Soft light red for NPA (>90 DPD)
COLOR_ORANGE = "F4B084"      # Orange highlight for Total Demand / Total Collections
COLOR_WHITE = "FFFFFF"
COLOR_ZEBRA = "F9FBFD"       # Subtle zebra row
COLOR_DARK_TEXT = "1F4E78"
COLOR_GRAY_BORDER = "D9D9D9"

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color=COLOR_WHITE)
FONT_SUMMARY = Font(name="Calibri", size=9.5, italic=False, color=COLOR_DARK_TEXT)
FONT_DATE_LBL = Font(name="Calibri", size=10, bold=True, color=COLOR_WHITE)
FONT_DATE_VAL = Font(name="Calibri", size=11, bold=True, color=COLOR_NAVY)
FONT_HEADER = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_DATA = Font(name="Calibri", size=10, color="000000")
FONT_TOTAL = Font(name="Calibri", size=10, bold=True, color="000000")

FILL_NAVY = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_SLATE = PatternFill(start_color=COLOR_SLATE, end_color=COLOR_SLATE, fill_type="solid")
FILL_WHITE = PatternFill(start_color=COLOR_WHITE, end_color=COLOR_WHITE, fill_type="solid")
FILL_HEADER = PatternFill(start_color=COLOR_HEADER_BLUE, end_color=COLOR_HEADER_BLUE, fill_type="solid")
FILL_NPA = PatternFill(start_color=COLOR_NPA_RED, end_color=COLOR_NPA_RED, fill_type="solid")
FILL_ORANGE = PatternFill(start_color=COLOR_ORANGE, end_color=COLOR_ORANGE, fill_type="solid")
FILL_ZEBRA = PatternFill(start_color=COLOR_ZEBRA, end_color=COLOR_ZEBRA, fill_type="solid")

THIN_BORDER_SIDE = Side(border_style="thin", color=COLOR_GRAY_BORDER)
THIN_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=THIN_BORDER_SIDE
)
TOTAL_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=Side(border_style="thin", color="000000"),
    bottom=Side(border_style="double", color="000000")
)

FORMAT_CURRENCY = "#,##,##0"
FORMAT_CURRENCY_2DEC = '#,##,##0.00'
FORMAT_INTEGER = "#,##0"
FORMAT_PERCENT = "0.00%"
FORMAT_DATE = "DD-MM-YYYY"


def find_logo_path(assets_dir: Path) -> Optional[Path]:
    """Auto-detects any .png, .jpg, .jpeg logo inside assets_dir."""
    if not assets_dir.exists():
        return None
    for ext in ("*.png", "*.jpg", "*.jpeg"):
        for p in assets_dir.glob(ext):
            return p
    return None


def add_sheet_banner(
    ws,
    sheet_title: str,
    sheet_summary: str,
    run_date: datetime.date,
    logo_path: Optional[Path],
    total_cols: int = 12
):
    """
    Writes the standardized Rows 1–4 Executive Banner & Logo on EVERY sheet:
    - A1:B3: Logo zone (clean white background, max height ~52px, anchored at A1).
    - C1:H1: Dark Navy Title Banner.
    - C2:H3: Soft Slate Summary Banner.
    - I1:J1: Dark Navy 'As Of Date' header.
    - I2:J3: Soft Slate Excel Date value (DD-MM-YYYY) in cell I2.
    - Row 4: Blank spacer row (height 10).
    """
    # Set row heights
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 10

    # 1. Logo Zone: A1:B3
    for r in range(1, 4):
        for c in range(1, 3):
            cell = ws.cell(r, c)
            cell.fill = FILL_WHITE
            cell.border = THIN_BORDER

    ws.merge_cells("A1:B3")

    logo_loaded = False
    if logo_path and logo_path.exists():
        try:
            xl_img = openpyxl.drawing.image.Image(str(logo_path))
            xl_img.anchor = TwoCellAnchor(
                editAs="twoCell",
                _from=AnchorMarker(col=0, colOff=0, row=0, rowOff=0),  # Top-left of A1
                to=AnchorMarker(col=2, colOff=0, row=3, rowOff=0),     # Bottom-right of B3
            )
            ws.add_image(xl_img)
            logo_loaded = True
        except Exception as e:
            print(f"[WARNING] Failed to load logo: {e}")
            logo_loaded = False

    if not logo_loaded:
        cell_a1 = ws.cell(1, 1)
        cell_a1.value = "COMPANY LOGO"
        cell_a1.font = Font(name="Calibri", size=10, bold=True, color=COLOR_DARK_TEXT)
        cell_a1.alignment = Alignment(horizontal="center", vertical="center")

    # Determine banner column bounds
    summary_end_col = max(8, total_cols - 2)
    date_col_start = summary_end_col + 1
    date_col_end = date_col_start + 1

    # 2. Sheet Title Banner: C1:H1
    for c in range(3, summary_end_col + 1):
        cell = ws.cell(1, c)
        cell.fill = FILL_NAVY
        cell.border = THIN_BORDER
    ws.merge_cells(start_row=1, start_column=3, end_row=1, end_column=summary_end_col)
    cell_c1 = ws.cell(1, 3)
    cell_c1.value = sheet_title
    cell_c1.font = FONT_TITLE
    cell_c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # 3. Sheet Summary Banner: C2:H3
    for r in range(2, 4):
        for c in range(3, summary_end_col + 1):
            cell = ws.cell(r, c)
            cell.fill = FILL_SLATE
            cell.border = THIN_BORDER
    ws.merge_cells(start_row=2, start_column=3, end_row=3, end_column=summary_end_col)
    cell_c2 = ws.cell(2, 3)
    cell_c2.value = sheet_summary
    cell_c2.font = FONT_SUMMARY
    cell_c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

    # 4. Report Date Badge: I1:J3
    # Row 1: Header 'As Of Date'
    for c in range(date_col_start, date_col_end + 1):
        cell = ws.cell(1, c)
        cell.fill = FILL_NAVY
        cell.border = THIN_BORDER
    ws.merge_cells(start_row=1, start_column=date_col_start, end_row=1, end_column=date_col_end)
    cell_date_lbl = ws.cell(1, date_col_start)
    cell_date_lbl.value = "As Of Date"
    cell_date_lbl.font = FONT_DATE_LBL
    cell_date_lbl.alignment = Alignment(horizontal="center", vertical="center")

    # Rows 2–3: Date Value
    for r in range(2, 4):
        for c in range(date_col_start, date_col_end + 1):
            cell = ws.cell(r, c)
            cell.fill = FILL_SLATE
            cell.border = THIN_BORDER
    ws.merge_cells(start_row=2, start_column=date_col_start, end_row=3, end_column=date_col_end)
    cell_date_val = ws.cell(2, date_col_start)
    # Store as native datetime so Excel formula arithmetic works cleanly!
    cell_date_val.value = datetime.datetime.combine(run_date, datetime.time.min)
    cell_date_val.number_format = FORMAT_DATE
    cell_date_val.font = FONT_DATE_VAL
    cell_date_val.alignment = Alignment(horizontal="center", vertical="center")

    return logo_loaded


def auto_fit_columns(ws, min_col=1, max_col=None, start_row=5, max_row=None):
    """Auto-adjusts column widths based on content length with safety padding."""
    if max_col is None:
        max_col = ws.max_column
    if max_row is None:
        max_row = ws.max_row

    for col in range(min_col, max_col + 1):
        col_letter = get_column_letter(col)
        max_len = 0
        for row in range(start_row, max_row + 1):
            val = ws.cell(row, col).value
            if val is not None:
                val_str = str(val)
                # Ignore formulas starting with =
                if val_str.startswith("="):
                    val_str = "123,456.78"
                max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)


# ---------------------------------------------------------------------------
# SHEET 1: PENDING DUES WRITER
# ---------------------------------------------------------------------------

def write_pending_dues_sheet(ws, reconciliation_result: Dict[str, Any], run_date: datetime.date, logo_path: Optional[Path]):
    """
    Writes the Pending Dues sheet with:
    - Standard banner (Rows 1–4)
    - Headers on Row 5 (height 28, light blue #9BC2E6, AutoFilter)
    - Freeze Panes at C6 (locks Banner, Headers, Loan ID, Customer Name)
    - Live formulas: DPD, NPA Status, FY subtotals, Total Overdues
    - Light-red row highlight for NPA accounts (>90 DPD)
    - Indian currency format #,##,##0.00
    """
    active_customers = reconciliation_result["active_customers"]
    monthly_cols = reconciliation_result["monthly_cols"]
    metadata = reconciliation_result["metadata"]
    fy_cols = reconciliation_result["fy_cols"]
    col_names = reconciliation_result.get("col_names") or []
    loan_id_hdr = metadata.get("loan_id_hdr", "TCS LAN")

    trailing_headers = ["Total EMI", "Total Overdues", "Total Outstanding", "AFC", "CBC"]
    sn_aliases = {"S.N", "S.NO", "S.NO.", "SN", "SL NO", "SL.NO", "SL. NO.", "SR NO", "SR.NO"}

    # Preserve exact Master file column order (including S.N, LOAN ACCOUNT NUMBER, BRANCH NAME, and FY positions)
    if col_names:
        headers = list(col_names)
        # If a new month was added during month rollover, insert it right before the first existing monthly column
        missing_months = [m for m in monthly_cols if m not in headers]
        if missing_months:
            insert_pos = next((i for i, h in enumerate(headers) if h in monthly_cols), None)
            if insert_pos is None:
                insert_pos = (headers.index("DPD") + 1) if "DPD" in headers else len(headers)
            for offset, m in enumerate(missing_months):
                headers.insert(insert_pos + offset, m)
    else:
        headers = [loan_id_hdr, "CUSTOMER NAME", "PRODUCT TYPE", "EMI date", "Last Arrear Date", "NPA Status", "DPD"]
        headers.extend(monthly_cols)
        headers.extend(fy_cols)
        headers.extend(trailing_headers)

    total_cols = len(headers)
    add_sheet_banner(
        ws,
        sheet_title="PENDING DUES \u2014 OVERDUE & NPA TRACKER",
        sheet_summary="Active overdue accounts updated post daily receipt reconciliation, sorted by Last Arrear Date (descending). Light-red rows indicate NPA (>90 DPD).",
        run_date=run_date,
        logo_path=logo_path,
        total_cols=total_cols
    )

    # Row 5: Table Headers
    ws.row_dimensions[5].height = 28
    col_letter_map = {}
    for idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(5, idx)
        cell.value = h_text
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
        col_letter_map[h_text] = get_column_letter(idx)

    # Save exact output column map for Sheet 2 & Sheet 3 cross-sheet formulas
    reconciliation_result["written_col_letters"] = col_letter_map

    arrear_dt_col = col_letter_map["Last Arrear Date"]
    dpd_col = col_letter_map["DPD"]
    date_badge_col = get_column_letter(max(8, total_cols - 2) + 1)

    arrear_indices = [
        idx for idx, h in enumerate(headers, start=1)
        if h in monthly_cols or FY_REGEX.match(h)
    ]
    first_arrear_col = get_column_letter(min(arrear_indices))
    last_arrear_col = get_column_letter(max(arrear_indices))

    # Row 6+: Data Rows
    start_row = 6
    for i, c in enumerate(active_customers):
        r = start_row + i
        ws.row_dimensions[r].height = 20
        is_npa = (c["dpd"] > 90)
        row_fill = FILL_NPA if is_npa else (FILL_ZEBRA if i % 2 == 1 else FILL_WHITE)
        extra_fields = c.get("extra_fields", {})

        for col_idx, h_name in enumerate(headers, start=1):
            cell = ws.cell(r, col_idx)
            h_upper = h_name.strip().upper()

            if h_upper in sn_aliases:
                cell.value = i + 1
                cell.number_format = FORMAT_INTEGER
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif h_name == loan_id_hdr:
                cell.value = c["loan_id"]
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif h_name == "CUSTOMER NAME":
                cell.value = c["customer_name"]
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif h_name == "PRODUCT TYPE":
                cell.value = c["product_type"]
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif h_name == "EMI date":
                emi_d = c["emi_date"]
                if isinstance(emi_d, (datetime.datetime, datetime.date)):
                    cell.value = datetime.datetime.combine(emi_d, datetime.time.min) if isinstance(emi_d, datetime.date) and not isinstance(emi_d, datetime.datetime) else emi_d
                    cell.number_format = FORMAT_DATE
                else:
                    cell.value = emi_d
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif h_name == "Last Arrear Date":
                arr_d = c["last_arrear_date"]
                if arr_d:
                    cell.value = datetime.datetime.combine(arr_d, datetime.time.min)
                    cell.number_format = FORMAT_DATE
                else:
                    cell.value = ""
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif h_name == "NPA Status":
                cell.value = f'=IF({dpd_col}{r}>90, "NPA", "Not NPA")'
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(name="Calibri", size=10, bold=is_npa, color="9C0006" if is_npa else "000000")
            elif h_name == "DPD":
                cell.value = f'=MAX(0, ${date_badge_col}$2 - {arrear_dt_col}{r})'
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = FORMAT_INTEGER
                cell.font = Font(name="Calibri", size=10, bold=is_npa, color="9C0006" if is_npa else "000000")
            elif FY_REGEX.match(h_name):
                m_match = re.match(r"^FY\s*(\d{4})-(\d{2})$", h_name, re.IGNORECASE)
                if m_match:
                    s_yr = int(m_match.group(1))
                    e_yr = s_yr + 1
                    fy_col_indices = []
                    for m_name in monthly_cols:
                        parsed = parse_month_col_to_date(m_name)
                        if parsed:
                            my, mm = parsed
                            if (my == s_yr and mm >= 4) or (my == e_yr and mm <= 3):
                                if m_name in headers:
                                    fy_col_indices.append(headers.index(m_name) + 1)
                    if fy_col_indices:
                        fy_col_indices.sort()
                        if fy_col_indices[-1] - fy_col_indices[0] + 1 == len(fy_col_indices):
                            c1 = get_column_letter(fy_col_indices[0])
                            c2 = get_column_letter(fy_col_indices[-1])
                            cell.value = f"=SUM({c1}{r}:{c2}{r})"
                        else:
                            refs = ",".join(f"{get_column_letter(ci)}{r}" for ci in fy_col_indices)
                            cell.value = f"=SUM({refs})"
                    else:
                        cell.value = c["fy_subtotals"].get(h_name, 0.0)
                else:
                    cell.value = c["fy_subtotals"].get(h_name, 0.0)
                cell.font = Font(name="Calibri", size=10, bold=True)
                cell.number_format = FORMAT_CURRENCY
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif h_name in monthly_cols:
                cell.value = c["monthly_dues"].get(h_name, 0.0)
                cell.number_format = FORMAT_CURRENCY
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif h_name == "Total EMI":
                cell.value = c.get("total_emi", 0.0)
                cell.number_format = FORMAT_CURRENCY
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif h_name == "Total Overdues":
                cell.value = f'=SUMIFS({first_arrear_col}{r}:{last_arrear_col}{r}, ${first_arrear_col}$5:${last_arrear_col}$5, "<>FY*")'
                cell.number_format = FORMAT_CURRENCY
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.font = Font(name="Calibri", size=10, bold=True)
            elif h_name == "Total Outstanding":
                cell.value = c.get("total_outstanding", 0.0)
                cell.number_format = FORMAT_CURRENCY
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif h_name == "AFC":
                cell.value = c.get("afc", 0.0)
                cell.number_format = FORMAT_CURRENCY
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif h_name == "CBC":
                cell.value = c.get("cbc", 0.0)
                cell.number_format = FORMAT_CURRENCY
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.value = extra_fields.get(h_name, "")
                if any(k in h_upper for k in ("ACCOUNT", "LAN", "ID", "NO")):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

            cell.fill = row_fill
            cell.border = THIN_BORDER

    last_data_row = max(start_row, start_row + len(active_customers) - 1)
    total_row = (start_row + len(active_customers)) if active_customers else (start_row + 1)

    # Add Summary / Total Row at bottom
    ws.row_dimensions[total_row].height = 24
    cust_col_idx = (headers.index("CUSTOMER NAME") + 1) if "CUSTOMER NAME" in headers else 2
    cell_tot_lbl = ws.cell(total_row, cust_col_idx, "Total")
    cell_tot_lbl.font = FONT_TOTAL
    cell_tot_lbl.alignment = Alignment(horizontal="left", vertical="center")

    for col_idx in range(1, total_cols + 1):
        cell = ws.cell(total_row, col_idx)
        cell.border = TOTAL_BORDER
        h_name = headers[col_idx - 1]
        col_let = get_column_letter(col_idx)

        if FY_REGEX.match(h_name) or h_name in monthly_cols or h_name in trailing_headers:
            cell.value = f"=SUM({col_let}{start_row}:{col_let}{last_data_row})"
            cell.font = FONT_TOTAL
            cell.number_format = FORMAT_CURRENCY
            cell.alignment = Alignment(horizontal="right", vertical="center")

    # AutoFilter on Row 5
    last_col_letter = get_column_letter(total_cols)
    ws.auto_filter.ref = f"A5:{last_col_letter}{last_data_row}"

    # Freeze Panes immediately after CUSTOMER NAME
    freeze_col = get_column_letter(cust_col_idx + 1)
    ws.freeze_panes = f"{freeze_col}6"

    # Excel Conditional Formatting: applies soft red fill for DPD > 90
    cf_rule = FormulaRule(
        formula=[f"=${dpd_col}6>90"],
        fill=PatternFill(start_color=COLOR_NPA_RED, end_color=COLOR_NPA_RED, fill_type="solid"),
        font=Font(name="Calibri", size=10, bold=True, color="9C0006")
    )
    ws.conditional_formatting.add(f"A6:{last_col_letter}{last_data_row}", cf_rule)

    auto_fit_columns(ws, min_col=1, max_col=total_cols, start_row=5, max_row=total_row)


# ---------------------------------------------------------------------------
# SHEET 2: COLLECTION EFFICIENCY WRITER
# ---------------------------------------------------------------------------

def write_collection_efficiency_sheet(ws, reconciliation_result: Dict[str, Any], run_date: datetime.date, logo_path: Optional[Path]):
    """
    Writes the Collection Efficiency sheet with:
    - Standard banner (Rows 1–4)
    - Row 5: Light-red legend box 'Non - Performing Asset'
    - Row 7: Header row (Particulars, historical date columns)
    - Base numeric inputs written as raw numbers
    - Live formulas for subtotals, totals, closing balances, efficiency ratios, and pending cases
    - Indian currency format #,##,##0.00 and percentage format 0.00%
    """
    ce_data = reconciliation_result["collection_efficiency_updated"]
    date_cols = ce_data["date_cols"]
    total_cols = max(8, len(date_cols) + 1)

    add_sheet_banner(
        ws,
        sheet_title="COLLECTION EFFICIENCY & RECOVERY SUMMARY",
        sheet_summary="Month-to-date and historical comparison of Opening Overdues, Current Demand, Overdue/Current Collections, Closing Overdues, and Efficiency Ratios.",
        run_date=run_date,
        logo_path=logo_path,
        total_cols=total_cols
    )

    # Row 5: NPA Legend Box
    ws.row_dimensions[5].height = 20
    legend_cell = ws.cell(5, 1, "Non - Performing Asset")
    legend_cell.font = Font(name="Calibri", size=9.5, bold=True, color="9C0006")
    legend_cell.fill = FILL_NPA
    legend_cell.alignment = Alignment(horizontal="center", vertical="center")
    legend_cell.border = THIN_BORDER

    # Row 6: Blank Spacer (height 10)
    ws.row_dimensions[6].height = 10

    # Row 7: Table Header Row
    ws.row_dimensions[7].height = 26
    c_part = ws.cell(7, 1, "Particulars")
    c_part.font = FONT_HEADER
    c_part.fill = FILL_HEADER
    c_part.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c_part.border = THIN_BORDER

    for idx, (d_str, c_num) in enumerate(date_cols, start=2):
        cell = ws.cell(7, idx, d_str)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    # Standard Rows Definition
    # Rows structure matching NBFC MIS:
    # 8:  Opening Overdue NPA
    # 9:  Opening Overdue Standard
    # 10: Total Opening Overdue              =SUM(B8:B9)
    # 11: Add: Current Month Demand due NPA
    # 12: Add: Current Month Demand due Standard
    # 13: Total Demand for the Current Month (B) =SUM(B11:B12)
    # 14: Total Demand incl Opening Overdue (A)  =B10+B13
    # 15: Overdue Collections NPA
    # 16: Overdue Collections Standard
    # 17: Current month collections ( C )
    # 18: Total Collection Including Overdues (D) =B15+B16+B17
    # 19: Closing Overdue NPA                =B8+B11-B15
    # 20: Closing Overdue Standard           =B9+B12-B16
    # 21: Total Closing Overdue              =SUM(B19:B20)
    # 22: (D)/(B)                            =IFERROR(B18/B13, 0)
    # 23: (D)/(A)                            =IFERROR(B18/B14, 0)
    # 24: (C)/(B)                            =IFERROR(B17/B13, 0)
    # 25: No.of.Pending Cases                =COUNTA('Pending Dues'!A6:A{last_row})

    table_rows = [
        {"row": 8,  "label": "Opening Overdue NPA", "type": "npa_input", "key": "OPENING OVERDUE NPA"},
        {"row": 9,  "label": "Opening Overdue Standard", "type": "input", "key": "OPENING OVERDUE STANDARD"},
        {"row": 10, "label": "Total Opening Overdue", "type": "formula", "formula": lambda c: f"=SUM({c}8:{c}9)", "highlight": "soft_blue"},
        {"row": 11, "label": "Add: Current Month Demand due NPA", "type": "npa_input", "key": "DEMAND DUE NPA"},
        {"row": 12, "label": "Add: Current Month Demand due Standard", "type": "input", "key": "DEMAND DUE STANDARD"},
        {"row": 13, "label": "Total Demand for the Current Month (B)", "type": "formula", "formula": lambda c: f"=SUM({c}11:{c}12)", "highlight": "orange"},
        {"row": 14, "label": "Total Demand incl Opening Overdue (A)", "type": "formula", "formula": lambda c: f"={c}10+{c}13", "highlight": "orange"},
        {"row": 15, "label": "Overdue Collections NPA", "type": "npa_input", "key": "OVERDUE COLLECTIONS NPA"},
        {"row": 16, "label": "Overdue Collections Standard", "type": "input", "key": "OVERDUE COLLECTIONS STANDARD"},
        {"row": 17, "label": "Current month collections ( C )", "type": "input", "key": "CURRENT MONTH COLLECTIONS"},
        {"row": 18, "label": "Total Collection Including Overdues (D)", "type": "formula", "formula": lambda c: f"={c}15+{c}16+{c}17", "highlight": "none"},
        {"row": 19, "label": "Closing Overdue NPA", "type": "formula", "formula": lambda c: f"={c}8+{c}11-{c}15", "npa": True},
        {"row": 20, "label": "Closing Overdue Standard", "type": "formula", "formula": lambda c: f"={c}9+{c}12-{c}16-{c}17"},
        {"row": 21, "label": "Total Closing Overdue", "type": "formula", "formula": lambda c: f"=SUM({c}19:{c}20)", "highlight": "soft_blue"},
        {"row": 22, "label": "Total Collection / Current Month Demand (D)/(B)", "type": "ratio", "formula": lambda c: f"=IFERROR({c}18/{c}13, 0)", "highlight": "header_blue"},
        {"row": 23, "label": "Overall Collection Efficiency (D)/(A)", "type": "ratio", "formula": lambda c: f"=IFERROR({c}18/{c}14, 0)", "highlight": "orange"},
        {"row": 24, "label": "Collection efficiency for the month ( C )/(B)", "type": "ratio", "formula": lambda c: f"=IFERROR({c}17/{c}13, 0)", "highlight": "orange"},
        {"row": 25, "label": "No.of.Pending Cases", "type": "cases", "highlight": "soft_slate"},
    ]

    # Pre-extract lookup values from ce_data['data']
    data_lookup = ce_data.get("data", {})
    last_pending_row = max(6, 5 + len(reconciliation_result["active_customers"]))

    for tr in table_rows:
        r = tr["row"]
        ws.row_dimensions[r].height = 20
        lbl_cell = ws.cell(r, 1, tr["label"])
        lbl_cell.font = Font(name="Calibri", size=10, bold=("highlight" in tr or tr.get("npa")), color="9C0006" if tr.get("npa") else "000000")
        lbl_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        lbl_cell.border = THIN_BORDER

        # Row styling
        fill_to_apply = FILL_WHITE
        if tr.get("highlight") == "orange":
            fill_to_apply = FILL_ORANGE
        elif tr.get("highlight") == "header_blue":
            fill_to_apply = FILL_HEADER
        elif tr.get("highlight") == "soft_blue":
            fill_to_apply = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        elif tr.get("npa") or tr.get("type") == "npa_input":
            fill_to_apply = FILL_NPA
        lbl_cell.fill = fill_to_apply

        for idx, (d_str, _) in enumerate(date_cols, start=2):
            col_letter = get_column_letter(idx)
            val_cell = ws.cell(r, idx)
            val_cell.border = THIN_BORDER
            val_cell.fill = fill_to_apply

            t = tr["type"]
            if t in ("input", "npa_input"):
                # Lookup raw numeric value from ce_data['data']
                k = tr["key"]
                raw_v = 0.0
                for d_lbl, d_vals in data_lookup.items():
                    if k in d_lbl.upper():
                        raw_v = d_vals.get(d_str, 0.0)
                        break
                val_cell.value = raw_v
                val_cell.number_format = FORMAT_CURRENCY
                val_cell.font = FONT_DATA
                val_cell.alignment = Alignment(horizontal="right", vertical="center")

            elif t == "formula":
                val_cell.value = tr["formula"](col_letter)
                val_cell.number_format = FORMAT_CURRENCY
                val_cell.font = Font(name="Calibri", size=10, bold=True)
                val_cell.alignment = Alignment(horizontal="right", vertical="center")

            elif t == "ratio":
                val_cell.value = tr["formula"](col_letter)
                val_cell.number_format = FORMAT_PERCENT
                val_cell.font = Font(name="Calibri", size=10, bold=True)
                val_cell.alignment = Alignment(horizontal="right", vertical="center")

            elif t == "cases":
                if idx == 2:
                    # Live COUNTA from Pending Dues for Column B
                    _wcols = reconciliation_result.get("written_col_letters", {})
                    _lhdr = reconciliation_result.get("metadata", {}).get("loan_id_hdr", "TCS LAN")
                    _lcol = _wcols.get(_lhdr, "A")
                    val_cell.value = f"=COUNTA('Pending Dues'!{_lcol}6:{_lcol}{last_pending_row})"
                else:
                    # Historical count from lookup
                    hist_cnt = len(reconciliation_result["active_customers"])
                    for d_lbl, d_vals in data_lookup.items():
                        if "NOOFPENDINGCASES" in d_lbl.replace(" ", "").replace(".", "").upper():
                            hist_cnt = int(d_vals.get(d_str, hist_cnt))
                            break
                    val_cell.value = hist_cnt
                val_cell.number_format = FORMAT_INTEGER
                val_cell.font = Font(name="Calibri", size=10, bold=True)
                val_cell.alignment = Alignment(horizontal="right", vertical="center")

    auto_fit_columns(ws, min_col=1, max_col=len(date_cols) + 1, start_row=7, max_row=25)


# ---------------------------------------------------------------------------
# SHEET 3: BUCKET MOVEMENT WRITER
# ---------------------------------------------------------------------------

def write_bucket_movement_sheet(ws, reconciliation_result: Dict[str, Any], run_date: datetime.date, logo_path: Optional[Path]):
    """
    Writes the Bucket Movement sheet with:
    - Standard banner (Rows 1–4)
    - Latest Run_Date block starting on Row 5
    - Columns: BucketWise, 0-30, 31-60, 61-90, 90+, Total
    - Live formulas for Count (COUNTIFS), POS in Cr (SUMIFS / 10^7), Total (SUM), POS/AUM, % in Cust Count
    - Historical blocks preserved cleanly below with spacer rows
    """
    bm_blocks = reconciliation_result["bucket_movement_updated"]
    add_sheet_banner(
        ws,
        sheet_title="DPD BUCKET MOVEMENT & PORTFOLIO AT RISK",
        sheet_summary="Distribution of pending cases and POS (in Crores) across 0–30, 31–60, 61–90, and 90+ DPD risk buckets against Total AUM and Active Customer Count.",
        run_date=run_date,
        logo_path=logo_path,
        total_cols=7
    )

    last_pending_row = max(6, 5 + len(reconciliation_result["active_customers"]))
    current_row = 5

    for block_idx, block in enumerate(bm_blocks):
        b_date = block["date"]
        is_latest_block = (block_idx == 0)

        # 1. Date Header Row
        ws.row_dimensions[current_row].height = 24
        dt_cell = ws.cell(current_row, 1, b_date)
        dt_cell.font = Font(name="Calibri", size=11, bold=True, color=COLOR_WHITE)
        dt_cell.fill = FILL_NAVY
        dt_cell.alignment = Alignment(horizontal="center", vertical="center")
        dt_cell.border = THIN_BORDER

        for c in range(2, 7):
            empty_c = ws.cell(current_row, c)
            empty_c.fill = FILL_NAVY
            empty_c.border = THIN_BORDER
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=6)
        current_row += 1

        # 2. Bucket Columns Header Row
        ws.row_dimensions[current_row].height = 24
        b_hdr_cols = ["BucketWise", "0-30", "31-60", "61-90", "90+", "Total"]
        for c_idx, b_name in enumerate(b_hdr_cols, start=1):
            cell = ws.cell(current_row, c_idx, b_name)
            cell.font = FONT_HEADER
            cell.fill = FILL_HEADER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = THIN_BORDER
        current_row += 1

        # Track rows for live formula referencing
        row_count = current_row
        row_pos = current_row + 1
        row_aum = current_row + 2
        row_cust_count = current_row + 3
        row_pos_aum = current_row + 4
        row_pct_cust = current_row + 5

        # 3. Data Rows
        # Row: Count
        ws.row_dimensions[row_count].height = 20
        c_lbl = ws.cell(row_count, 1, "Count")
        c_lbl.font = FONT_DATA
        c_lbl.border = THIN_BORDER

        _wcols = reconciliation_result.get("written_col_letters", {})
        dpd_col_let = _wcols.get("DPD", "G")

        if is_latest_block:
            # LIVE COUNTIFS formulas referencing 'Pending Dues' dynamic DPD column
            ws.cell(row_count, 2, f"=COUNTIFS('Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \"<=30\")")
            ws.cell(row_count, 3, f"=COUNTIFS('Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \">=31\", 'Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \"<=60\")")
            ws.cell(row_count, 4, f"=COUNTIFS('Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \">=61\", 'Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \"<=90\")")
            ws.cell(row_count, 5, f"=COUNTIFS('Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \">90\")")
            ws.cell(row_count, 6, f"=SUM(B{row_count}:E{row_count})")
        else:
            m_cnt = block["metrics"].get("Count", {})
            for c_idx, b_name in enumerate(["0-30", "31-60", "61-90", "90+", "Total"], start=2):
                ws.cell(row_count, c_idx, m_cnt.get(b_name, 0))

        for c_idx in range(2, 7):
            cl = ws.cell(row_count, c_idx)
            cl.number_format = FORMAT_INTEGER
            cl.font = Font(name="Calibri", size=10, bold=(c_idx == 6))
            cl.alignment = Alignment(horizontal="right", vertical="center")
            cl.border = THIN_BORDER

        # Row: POS (value) in Crores
        ws.row_dimensions[row_pos].height = 20
        p_lbl = ws.cell(row_pos, 1, "POS (value)")
        p_lbl.font = FONT_DATA
        p_lbl.border = THIN_BORDER

        pos_col_let = _wcols.get("Total Outstanding", "U")
        if pos_col_let == "U" and "metadata" in reconciliation_result:
            h_indices = reconciliation_result["metadata"].get("header_indices", {})
            if "Total Outstanding" in h_indices:
                pos_col_let = get_column_letter(h_indices["Total Outstanding"])

        if is_latest_block:
            # LIVE SUMIFS formulas: sum POS and divide by 10,000,000 (Crores)
            ws.cell(row_pos, 2, f"=SUMIFS('Pending Dues'!${pos_col_let}$6:${pos_col_let}${last_pending_row}, 'Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \"<=30\")/10000000")
            ws.cell(row_pos, 3, f"=SUMIFS('Pending Dues'!${pos_col_let}$6:${pos_col_let}${last_pending_row}, 'Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \">=31\", 'Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \"<=60\")/10000000")
            ws.cell(row_pos, 4, f"=SUMIFS('Pending Dues'!${pos_col_let}$6:${pos_col_let}${last_pending_row}, 'Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \">=61\", 'Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \"<=90\")/10000000")
            ws.cell(row_pos, 5, f"=SUMIFS('Pending Dues'!${pos_col_let}$6:${pos_col_let}${last_pending_row}, 'Pending Dues'!${dpd_col_let}$6:${dpd_col_let}${last_pending_row}, \">90\")/10000000")
            ws.cell(row_pos, 6, f"=SUM(B{row_pos}:E{row_pos})")
        else:
            m_pos = block["metrics"].get("POS (value)", {})
            for c_idx, b_name in enumerate(["0-30", "31-60", "61-90", "90+", "Total"], start=2):
                ws.cell(row_pos, c_idx, m_pos.get(b_name, 0.0))

        for c_idx in range(2, 7):
            cl = ws.cell(row_pos, c_idx)
            cl.number_format = FORMAT_CURRENCY_2DEC
            cl.font = Font(name="Calibri", size=10, bold=(c_idx == 6))
            cl.alignment = Alignment(horizontal="right", vertical="center")
            cl.border = THIN_BORDER

        # Row: Total AUM
        ws.row_dimensions[row_aum].height = 20
        aum_lbl = ws.cell(row_aum, 1, "Total AUM")
        aum_lbl.font = FONT_DATA
        aum_lbl.border = THIN_BORDER
        m_aum = block["metrics"].get("Total AUM", {})
        aum_val = m_aum.get("Total", m_aum.get("0-30", 100.0))
        for c_idx in range(2, 7):
            cl = ws.cell(row_aum, c_idx, aum_val)
            cl.number_format = FORMAT_CURRENCY_2DEC
            cl.font = FONT_DATA
            cl.alignment = Alignment(horizontal="right", vertical="center")
            cl.border = THIN_BORDER

        # Row: Cust Count
        ws.row_dimensions[row_cust_count].height = 20
        cust_lbl = ws.cell(row_cust_count, 1, "Cust Count")
        cust_lbl.font = FONT_DATA
        cust_lbl.border = THIN_BORDER
        m_cust = block["metrics"].get("Cust Count", {})
        cust_val = m_cust.get("Total", m_cust.get("0-30", 1000))
        for c_idx in range(2, 7):
            cl = ws.cell(row_cust_count, c_idx, cust_val)
            cl.number_format = FORMAT_INTEGER
            cl.font = FONT_DATA
            cl.alignment = Alignment(horizontal="right", vertical="center")
            cl.border = THIN_BORDER

        # Row: POS/AUM (LIVE FORMULAS)
        ws.row_dimensions[row_pos_aum].height = 20
        pos_aum_lbl = ws.cell(row_pos_aum, 1, "POS/AUM")
        pos_aum_lbl.font = Font(name="Calibri", size=10, bold=True)
        pos_aum_lbl.border = THIN_BORDER
        for c_idx in range(2, 7):
            col_let = get_column_letter(c_idx)
            cl = ws.cell(row_pos_aum, c_idx, f"=IFERROR({col_let}{row_pos}/{col_let}{row_aum}, 0)")
            cl.number_format = FORMAT_PERCENT
            cl.font = Font(name="Calibri", size=10, bold=True)
            cl.alignment = Alignment(horizontal="right", vertical="center")
            cl.border = THIN_BORDER

        # Row: % in Cust Count (LIVE FORMULAS)
        ws.row_dimensions[row_pct_cust].height = 20
        pct_cust_lbl = ws.cell(row_pct_cust, 1, "% in Cust Count")
        pct_cust_lbl.font = Font(name="Calibri", size=10, bold=True)
        pct_cust_lbl.border = THIN_BORDER
        for c_idx in range(2, 7):
            col_let = get_column_letter(c_idx)
            cl = ws.cell(row_pct_cust, c_idx, f"=IFERROR({col_let}{row_count}/{col_let}{row_cust_count}, 0)")
            cl.number_format = FORMAT_PERCENT
            cl.font = Font(name="Calibri", size=10, bold=True)
            cl.alignment = Alignment(horizontal="right", vertical="center")
            cl.border = THIN_BORDER

        # Spacer row between blocks
        current_row = row_pct_cust + 1
        ws.row_dimensions[current_row].height = 16
        current_row += 1

    auto_fit_columns(ws, min_col=1, max_col=6, start_row=5, max_row=current_row)


# ---------------------------------------------------------------------------
# SHEET 4: CLEARED CLIENTS WRITER
# ---------------------------------------------------------------------------

def write_cleared_clients_sheet(ws, cleared_clients: List[Dict[str, Any]], run_date: datetime.date, logo_path: Optional[Path]):
    """
    Writes the Cleared Clients sheet (4th sheet) with:
    - Standard banner (Rows 1–4)
    - Row 5: Table Headers
    - Row 6+: Cleared client details
    - Bottom Total Row with live =SUM(...) formulas
    - Indian currency format #,##,##0.00
    """
    headers = [
        "TCS LAN", "CUSTOMER NAME", "PRODUCT TYPE", "Opening Overdue",
        "Last Paid Amount", "Last Paid Date", "Previous Last Arrear Date",
        "Previous NPA Status", "Cleared As Of Date", "Excess Payment"
    ]
    total_cols = len(headers)

    add_sheet_banner(
        ws,
        sheet_title="ARREAR-CLEARED CLIENTS LOG",
        sheet_summary="Clients who completed 100% of their pending arrears as of the Report Date and were removed from Pending Dues.",
        run_date=run_date,
        logo_path=logo_path,
        total_cols=total_cols
    )

    # Row 5: Headers
    ws.row_dimensions[5].height = 26
    for idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(5, idx, h_text)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    start_row = 6
    for idx, cl in enumerate(cleared_clients):
        r = start_row + idx
        ws.row_dimensions[r].height = 20
        row_fill = FILL_ZEBRA if idx % 2 == 1 else FILL_WHITE

        # 1. Loan ID
        c1 = ws.cell(r, 1, cl["loan_id"])
        c1.alignment = Alignment(horizontal="center", vertical="center")

        # 2. Customer Name
        c2 = ws.cell(r, 2, cl["customer_name"])
        c2.alignment = Alignment(horizontal="left", vertical="center")

        # 3. Product Type
        c3 = ws.cell(r, 3, cl["product_type"])
        c3.alignment = Alignment(horizontal="center", vertical="center")

        # 4. Opening Overdue
        c4 = ws.cell(r, 4, cl["opening_overdue"])
        c4.number_format = FORMAT_CURRENCY
        c4.alignment = Alignment(horizontal="right", vertical="center")

        # 5. Last Paid Amount
        c5 = ws.cell(r, 5, cl["last_paid_amount"])
        c5.number_format = FORMAT_CURRENCY
        c5.alignment = Alignment(horizontal="right", vertical="center")

        # 6. Last Paid Date
        lpd = cl["last_paid_date"]
        if isinstance(lpd, (datetime.datetime, datetime.date)):
            c6 = ws.cell(r, 6, datetime.datetime.combine(lpd, datetime.time.min) if isinstance(lpd, datetime.date) else lpd)
            c6.number_format = FORMAT_DATE
        else:
            c6 = ws.cell(r, 6, lpd)
        c6.alignment = Alignment(horizontal="center", vertical="center")

        # 7. Previous Last Arrear Date
        pad = cl["previous_last_arrear_date"]
        if isinstance(pad, (datetime.datetime, datetime.date)):
            c7 = ws.cell(r, 7, datetime.datetime.combine(pad, datetime.time.min) if isinstance(pad, datetime.date) else pad)
            c7.number_format = FORMAT_DATE
        else:
            c7 = ws.cell(r, 7, pad)
        c7.alignment = Alignment(horizontal="center", vertical="center")

        # 8. Previous NPA Status
        c8 = ws.cell(r, 8, cl["previous_npa_status"])
        c8.alignment = Alignment(horizontal="center", vertical="center")

        # 9. Cleared As Of Date
        cad = cl["cleared_as_of_date"] or run_date
        c9 = ws.cell(r, 9, datetime.datetime.combine(cad, datetime.time.min) if isinstance(cad, datetime.date) else cad)
        c9.number_format = FORMAT_DATE
        c9.alignment = Alignment(horizontal="center", vertical="center")

        # 10. Excess Payment
        c10 = ws.cell(r, 10, cl.get("excess_payment", 0.0))
        c10.number_format = FORMAT_CURRENCY
        c10.alignment = Alignment(horizontal="right", vertical="center")

        for c_idx in range(1, total_cols + 1):
            cl_cell = ws.cell(r, c_idx)
            cl_cell.fill = row_fill
            cl_cell.border = THIN_BORDER
            cl_cell.font = FONT_DATA

    last_data_row = start_row + len(cleared_clients) - 1
    total_row = last_data_row + 1
    ws.row_dimensions[total_row].height = 24

    ws.cell(total_row, 2, "Total").font = FONT_TOTAL
    ws.cell(total_row, 2).alignment = Alignment(horizontal="left", vertical="center")

    for c_idx in range(1, total_cols + 1):
        cell = ws.cell(total_row, c_idx)
        cell.border = TOTAL_BORDER
        col_let = get_column_letter(c_idx)
        if c_idx in (4, 5, 10):  # Opening Overdue, Last Paid Amount, Excess Payment
            cell.value = f"=SUM({col_let}{start_row}:{col_let}{last_data_row})"
            cell.number_format = FORMAT_CURRENCY
            cell.font = FONT_TOTAL
            cell.alignment = Alignment(horizontal="right", vertical="center")

    auto_fit_columns(ws, min_col=1, max_col=total_cols, start_row=5, max_row=total_row)


# ---------------------------------------------------------------------------
# MAIN WORKBOOK WRITER
# ---------------------------------------------------------------------------

def write_collection_workbook(
    output_path: Path,
    reconciliation_result: Dict[str, Any],
    run_date: datetime.date,
    assets_dir: Path
) -> Path:
    """
    Creates and saves the branded 3- or 4-sheet Excel workbook.
    Enables automatic calculation and full calculation on load.
    """
    wb = openpyxl.Workbook()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    logo_path = find_logo_path(assets_dir)

    # 1. Pending Dues
    ws_pending = wb.active
    ws_pending.title = "Pending Dues"
    write_pending_dues_sheet(ws_pending, reconciliation_result, run_date, logo_path)

    # 2. Collection Efficiency
    ws_ce = wb.create_sheet(title="Collection Efficiency")
    write_collection_efficiency_sheet(ws_ce, reconciliation_result, run_date, logo_path)

    # 3. Bucket Movement
    ws_bm = wb.create_sheet(title="Bucket Movement")
    write_bucket_movement_sheet(ws_bm, reconciliation_result, run_date, logo_path)

    # 4. Cleared Clients (Conditional 4th sheet)
    cleared_clients = reconciliation_result.get("cleared_clients", [])
    if len(cleared_clients) > 0:
        ws_cleared = wb.create_sheet(title="Cleared Clients")
        write_cleared_clients_sheet(ws_cleared, cleared_clients, run_date, logo_path)

    # Enforce white background fill on Row 18 (Total Collection Including Overdues (D))
    # across Columns A through E (and all active date columns) after sheet creation
    row18_white_fill = PatternFill(fill_type="solid", start_color="FFFFFF", end_color="FFFFFF")
    max_ce_col = max(5, ws_ce.max_column)
    for col_idx in range(1, max_ce_col + 1):
        ws_ce.cell(18, col_idx).fill = row18_white_fill

    # Save workbook
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path

