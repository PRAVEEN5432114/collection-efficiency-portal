"""
reconciler.py — Pure Python Reconciliation & Rollover Engine
Handles FIFO arrear knock-off, DPD/NPA recalculation, cleared client extraction,
and same-month MTD vs new-month rollover logic without pandas/numpy.
"""

import datetime
import calendar
import re
from typing import Dict, List, Tuple, Any, Optional

MONTH_REGEX = re.compile(r"^[A-Z][a-z]{2}-\d{2}$")
FY_REGEX = re.compile(r"^FY\s*\d{4}-\d{2}$", re.IGNORECASE)


def parse_month_col_to_date(col_name: str) -> Optional[Tuple[int, int]]:
    """
    Parses 'Nov-26' into (year, month), e.g. (2026, 11).
    """
    try:
        dt = datetime.datetime.strptime(col_name, "%b-%y").date()
        return dt.year, dt.month
    except ValueError:
        return None


def get_fy_for_month(year: int, month: int) -> str:
    """Returns 'FY YYYY-YY' for given year and month (Indian financial year April to March)."""
    if month >= 4:
        start_y = year
        end_y = (year + 1) % 100
    else:
        start_y = year - 1
        end_y = year % 100
    return f"FY {start_y}-{end_y:02d}"


def reconcile_daily(
    baseline_data: Dict[str, Any],
    receipts: List[Dict[str, Any]],
    run_date: datetime.date,
    config: Dict[str, Any]
) -> Dict[str, Any]:
    """
    Executes full daily reconciliation and rollover logic.
    Returns: {
        'active_customers': List[Dict],
        'cleared_clients': List[Dict],
        'today_cleared': List[Dict],
        'col_names': List[str],
        'monthly_cols': List[str],
        'fy_cols': List[str],
        'unmatched_receipts': List[Dict],
        'today_overdue_coll_npa': float,
        'today_overdue_coll_std': float,
        'today_total_paid_matched': float,
        'collection_efficiency_updated': Dict,
        'bucket_movement_updated': List[Dict],
        'is_new_month': bool,
        'kpi_summary': Dict
    }
    """
    customers, col_names, monthly_cols, metadata = baseline_data["pending_dues"]
    ce_data = baseline_data["collection_efficiency"]
    bm_blocks = baseline_data["bucket_movement"]
    prev_cleared = baseline_data.get("cleared_clients", [])

    # 1. Normalize and aggregate receipts by Loan ID
    aggregated_receipts: Dict[str, Dict[str, Any]] = {}
    for r in receipts:
        lid = r["loan_id"]
        if lid not in aggregated_receipts:
            aggregated_receipts[lid] = {
                "total_paid": 0.0,
                "last_receipt_date": r["receipt_date"],
                "records": []
            }
        aggregated_receipts[lid]["total_paid"] = round(aggregated_receipts[lid]["total_paid"] + r["paid_amount"], 2)
        if r["receipt_date"] > aggregated_receipts[lid]["last_receipt_date"]:
            aggregated_receipts[lid]["last_receipt_date"] = r["receipt_date"]
        aggregated_receipts[lid]["records"].append(r)

    # 2. Audit Split (Left Join & Inner Join)
    pending_loan_ids = {c["loan_id"]: c for c in customers}
    unmatched_receipts: List[Dict[str, Any]] = []

    for lid, agg in aggregated_receipts.items():
        if lid not in pending_loan_ids:
            for rec in agg["records"]:
                unmatched_receipts.append(rec)

    # Compute opening status for all customers before payment
    today_overdue_coll_npa = 0.0
    today_overdue_coll_std = 0.0
    today_total_paid_matched = 0.0

    def _extract_emi_day(emi_val) -> int:
        if isinstance(emi_val, (datetime.datetime, datetime.date)):
            return emi_val.day
        if isinstance(emi_val, (int, float)) and not isinstance(emi_val, bool):
            d_int = int(emi_val)
            if 1 <= d_int <= 31:
                return d_int
        if isinstance(emi_val, str):
            m_day = re.search(r"(\d{1,2})", emi_val.strip())
            if m_day:
                d_int = int(m_day.group(1))
                if 1 <= d_int <= 31:
                    return d_int
        return 10

    _rev_months_init = list(reversed(monthly_cols))
    lid_counts: Dict[str, int] = {}
    for c in customers:
        lid_counts[c["loan_id"]] = lid_counts.get(c["loan_id"], 0) + 1
    lid_seen: Dict[str, int] = {}
    receipt_pool: Dict[str, float] = {
        lid: agg["total_paid"] for lid, agg in aggregated_receipts.items()
    }

    for c in customers:
        # Record opening oldest unpaid month before any knock-off
        opening_oldest_month = None
        for m_col in _rev_months_init:
            if c["monthly_dues"].get(m_col, 0.0) > 0.01:
                opening_oldest_month = m_col
                break
        c["opening_oldest_month"] = opening_oldest_month

        # Opening DPD & NPA status (keep exact Last Arrear Date from previous Excel; derive only if blank)
        arr_dt = c["last_arrear_date"]
        if not arr_dt and opening_oldest_month:
            parsed_ym = parse_month_col_to_date(opening_oldest_month)
            if parsed_ym:
                yr, mo = parsed_ym
                emi_day = _extract_emi_day(c.get("emi_date"))
                arr_dt = datetime.date(yr, mo, min(emi_day, calendar.monthrange(yr, mo)[1]))
                c["last_arrear_date"] = arr_dt
        if arr_dt:
            dpd = max(0, (run_date - arr_dt).days)
        else:
            dpd = 0
        npa_status = "NPA" if dpd > 90 else "Not NPA"
        c["opening_dpd"] = dpd
        c["opening_npa_status"] = npa_status
        c["opening_overdue_raw"] = c["total_overdues"]

        # Check matched receipts (single pool per Loan ID prevents double-deduction on duplicate IDs)
        lid = c["loan_id"]
        lid_seen[lid] = lid_seen.get(lid, 0) + 1
        if lid in receipt_pool and receipt_pool[lid] > 0.001:
            is_last_dup = (lid_seen[lid] >= lid_counts[lid])
            avail = receipt_pool[lid]
            paid = avail if is_last_dup else round(min(avail, c["opening_overdue_raw"]), 2)
            receipt_pool[lid] = round(avail - paid, 2)
            last_rcpt_dt = aggregated_receipts[lid]["last_receipt_date"]
            today_total_paid_matched += paid
            # Track collections by opening NPA status
            knockable = min(paid, c["opening_overdue_raw"])
            if npa_status == "NPA":
                today_overdue_coll_npa += knockable
            else:
                today_overdue_coll_std += knockable

            c["paid_today"] = paid
            c["last_receipt_date"] = last_rcpt_dt
        else:
            c["paid_today"] = 0.0
            c["last_receipt_date"] = None

    # 3. FIFO Arrear Knock-off: Oldest month first (Right-to-Left)
    # monthly_cols are reverse-chronological (e.g. Nov-26 down to Jan-23)
    # Oldest month is at the far right of monthly_cols
    reversed_monthly_cols = list(reversed(monthly_cols))

    active_customers: List[Dict[str, Any]] = []
    today_cleared: List[Dict[str, Any]] = []

    for c in customers:
        paid = c["paid_today"]
        rem_pay = paid
        excess_payment = 0.0

        if paid > 0:
            for m_col in reversed_monthly_cols:
                if rem_pay <= 0.001:
                    break
                due = c["monthly_dues"].get(m_col, 0.0)
                if due > 0:
                    knock = min(due, rem_pay)
                    c["monthly_dues"][m_col] = round(due - knock, 2)
                    rem_pay = round(rem_pay - knock, 2)
            if rem_pay > 0.001:
                excess_payment = round(rem_pay, 2)

        c["excess_payment"] = excess_payment

        # Recompute total overdues fresh from monthly columns
        new_total_overdue = round(sum(c["monthly_dues"].values()), 2)
        c["total_overdues"] = new_total_overdue

        # 4. Cleared Client Check (Total Overdues <= 0.01)
        if new_total_overdue <= 0.01:
            today_cleared.append({
                "loan_id": c["loan_id"],
                "customer_name": c["customer_name"],
                "product_type": c["product_type"],
                "opening_overdue": c["opening_overdue_raw"],
                "last_paid_amount": c["paid_today"],
                "last_paid_date": c["last_receipt_date"] or run_date,
                "previous_last_arrear_date": c["last_arrear_date"],
                "previous_npa_status": c["opening_npa_status"],
                "cleared_as_of_date": run_date,
                "excess_payment": c["excess_payment"],
            })
        else:
            # Active Case: Keep exact Last Arrear Date from previous Excel unless payment cleared oldest month
            oldest_unpaid_month = None
            for m_col in reversed_monthly_cols:
                if c["monthly_dues"].get(m_col, 0.0) > 0.01:
                    oldest_unpaid_month = m_col
                    break

            prev_arr_dt = c["last_arrear_date"]
            month_advanced = (
                paid > 0.001
                and oldest_unpaid_month is not None
                and oldest_unpaid_month != c.get("opening_oldest_month")
            )
            if (not prev_arr_dt or month_advanced) and oldest_unpaid_month:
                parsed_ym = parse_month_col_to_date(oldest_unpaid_month)
                if parsed_ym:
                    yr, mo = parsed_ym
                    base_day = prev_arr_dt.day if prev_arr_dt else _extract_emi_day(c.get("emi_date"))
                    max_days = calendar.monthrange(yr, mo)[1]
                    clamped_day = min(base_day, max_days)
                    c["last_arrear_date"] = datetime.date(yr, mo, clamped_day)

            # Recalculate DPD & NPA status
            if c["last_arrear_date"]:
                new_dpd = max(0, (run_date - c["last_arrear_date"]).days)
            else:
                new_dpd = 0
            c["dpd"] = new_dpd
            c["npa_status"] = "NPA" if new_dpd > 90 else "Not NPA"

            # Recompute FY subtotals
            fy_cols_present = metadata.get("fy_cols", [])
            for f_col in fy_cols_present:
                m_match = re.match(r"^FY\s*(\d{4})-(\d{2})$", f_col, re.IGNORECASE)
                if m_match:
                    start_yr = int(m_match.group(1))
                    end_yr = start_yr + 1
                    fy_sum = 0.0
                    for m_col in monthly_cols:
                        parsed = parse_month_col_to_date(m_col)
                        if parsed:
                            my, mm = parsed
                            if (my == start_yr and mm >= 4) or (my == end_yr and mm <= 3):
                                fy_sum += c["monthly_dues"].get(m_col, 0.0)
                    c["fy_subtotals"][f_col] = round(fy_sum, 2)

            active_customers.append(c)

    # Sort active customers by Last Arrear Date descending
    active_customers.sort(
        key=lambda x: (x["last_arrear_date"] or datetime.date(1900, 1, 1)),
        reverse=False
    )

    # 5. Cleared Clients Sheet Mode ('daily' vs 'mtd')
    cleared_mode = config.get("cleared_sheet_mode", "daily")
    if cleared_mode == "mtd":
        # Keep previous cleared clients from same month and append today's cleared
        all_cleared = []
        for pc in prev_cleared:
            pc_date = pc.get("cleared_as_of_date")
            if isinstance(pc_date, (datetime.datetime, datetime.date)):
                if pc_date.year == run_date.year and pc_date.month == run_date.month:
                    all_cleared.append(pc)
        all_cleared.extend(today_cleared)
        cleared_clients = all_cleared
    else:
        cleared_clients = today_cleared

    # 6. Same-Month vs New-Month Rollover for Sheet 2 & Sheet 3
    date_cols_ce = ce_data.get("date_cols", [])
    latest_ce_date_str = date_cols_ce[0][0] if date_cols_ce else run_date.strftime("%d-%m-%Y")
    latest_ce_date = None
    for fmt in ("%d-%m-%Y", "%Y-%m-%d"):
        try:
            latest_ce_date = datetime.datetime.strptime(latest_ce_date_str, fmt).date()
            break
        except ValueError:
            pass

    if not latest_ce_date:
        latest_ce_date = run_date

    is_new_month = (run_date.year != latest_ce_date.year or run_date.month != latest_ce_date.month)

    # Monthly overrides from config
    overrides = config.get("monthly_overrides", {})
    add_unmatched = overrides.get("add_unmatched_to_current_month_coll", False)
    unmatched_amt = sum(u["paid_amount"] for u in unmatched_receipts)

    # Update Collection Efficiency table
    updated_ce_data = dict(ce_data)
    run_date_str = run_date.strftime("%d-%m-%Y")

    # Compute opening overdue breakdown from Master customers (used to auto-seed Day 1 single-sheet runs)
    curr_month_hdr = run_date.strftime("%b-%y")
    seed_open_npa = 0.0
    seed_open_std = 0.0
    seed_curr_dem_npa = 0.0
    seed_curr_dem_std = 0.0
    for c in customers:
        curr_m_due = c["monthly_dues"].get(curr_month_hdr, 0.0)
        prior_due = round(c["opening_overdue_raw"] - curr_m_due, 2)
        if c["opening_npa_status"] == "NPA":
            seed_open_npa += prior_due
            seed_curr_dem_npa += curr_m_due
        else:
            seed_open_std += prior_due
            seed_curr_dem_std += curr_m_due
    seed_open_npa = round(seed_open_npa, 2)
    seed_open_std = round(seed_open_std, 2)
    seed_curr_dem_npa = round(seed_curr_dem_npa, 2)
    seed_curr_dem_std = round(seed_curr_dem_std, 2)

    if not is_new_month:
        # Same Month: Update Column B in place
        if date_cols_ce:
            new_date_cols = [(run_date_str, date_cols_ce[0][1])] + date_cols_ce[1:]
        else:
            new_date_cols = [(run_date_str, 2)]
        updated_ce_data["date_cols"] = new_date_cols

        prev_data = ce_data.get("data", {})
        has_existing_ce = any(
            ("OPENING OVERDUE" in lbl.upper() or "DEMAND DUE" in lbl.upper())
            and abs(vals.get(latest_ce_date_str, 0.0)) > 0.01
            for lbl, vals in prev_data.items()
        )

        if not has_existing_ce:
            # Day 1 single-sheet run: seed Opening Overdues & Current Month Demand from Master file
            dem_npa = float(overrides["current_month_demand_npa"]) if overrides.get("current_month_demand_npa") is not None else seed_curr_dem_npa
            dem_std = float(overrides["current_month_demand_std"]) if overrides.get("current_month_demand_std") is not None else seed_curr_dem_std
            curr_coll = round(unmatched_amt if add_unmatched else 0.0, 2)
            updated_ce_data["data"] = {
                "Opening Overdue NPA": {run_date_str: seed_open_npa},
                "Opening Overdue Standard": {run_date_str: seed_open_std},
                "Add: Current Month Demand due NPA": {run_date_str: dem_npa},
                "Add: Current Month Demand due Standard": {run_date_str: dem_std},
                "Overdue Collections NPA": {run_date_str: round(today_overdue_coll_npa, 2)},
                "Overdue Collections Standard": {run_date_str: round(today_overdue_coll_std, 2)},
                "Current month collections ( C )": {run_date_str: curr_coll},
            }
        else:
            # Day 2+ MTD collections accumulation
            p_npa_coll = 0.0
            p_std_coll = 0.0
            p_curr_coll = 0.0
            for lbl, vals in prev_data.items():
                lbl_u = lbl.upper()
                if "OVERDUE COLLECTIONS NPA" in lbl_u:
                    p_npa_coll = vals.get(latest_ce_date_str, 0.0)
                elif "OVERDUE COLLECTIONS STANDARD" in lbl_u:
                    p_std_coll = vals.get(latest_ce_date_str, 0.0)
                elif "CURRENT MONTH COLLECTIONS" in lbl_u:
                    p_curr_coll = vals.get(latest_ce_date_str, 0.0)

            new_npa_coll = round(p_npa_coll + today_overdue_coll_npa, 2)
            new_std_coll = round(p_std_coll + today_overdue_coll_std, 2)
            new_curr_coll = round(p_curr_coll + (unmatched_amt if add_unmatched else 0.0), 2)

            for lbl, vals in updated_ce_data["data"].items():
                lbl_u = lbl.upper()
                old_val = vals.get(latest_ce_date_str, 0.0)
                if "OVERDUE COLLECTIONS NPA" in lbl_u:
                    vals[run_date_str] = new_npa_coll
                elif "OVERDUE COLLECTIONS STANDARD" in lbl_u:
                    vals[run_date_str] = new_std_coll
                elif "CURRENT MONTH COLLECTIONS" in lbl_u:
                    vals[run_date_str] = new_curr_coll
                elif "DEMAND DUE NPA" in lbl_u and overrides.get("current_month_demand_npa") is not None:
                    vals[run_date_str] = float(overrides["current_month_demand_npa"])
                elif "DEMAND DUE STANDARD" in lbl_u and overrides.get("current_month_demand_std") is not None:
                    vals[run_date_str] = float(overrides["current_month_demand_std"])
                else:
                    vals[run_date_str] = old_val

    else:
        # New Month: Prepend fresh Column B
        # Shift date columns right
        new_date_cols = [(run_date_str, 2)] + [(d[0], d[1] + 1) for d in date_cols_ce]
        updated_ce_data["date_cols"] = new_date_cols

        # Opening overdues are previous month's closing overdues
        prev_data = ce_data.get("data", {})
        prev_close_npa = 0.0
        prev_close_std = 0.0
        for lbl, vals in prev_data.items():
            lbl_u = lbl.upper()
            if "CLOSING OVERDUE NPA" in lbl_u:
                prev_close_npa = vals.get(latest_ce_date_str, 0.0)
            elif "CLOSING OVERDUE STANDARD" in lbl_u:
                prev_close_std = vals.get(latest_ce_date_str, 0.0)

        for lbl, vals in updated_ce_data["data"].items():
            lbl_u = lbl.upper()
            if "OPENING OVERDUE NPA" in lbl_u:
                vals[run_date_str] = prev_close_npa
            elif "OPENING OVERDUE STANDARD" in lbl_u:
                vals[run_date_str] = prev_close_std
            elif "DEMAND DUE NPA" in lbl_u:
                vals[run_date_str] = float(overrides.get("current_month_demand_npa") or 0.0)
            elif "DEMAND DUE STANDARD" in lbl_u:
                vals[run_date_str] = float(overrides.get("current_month_demand_std") or 0.0)
            elif "OVERDUE COLLECTIONS NPA" in lbl_u:
                vals[run_date_str] = today_overdue_coll_npa
            elif "OVERDUE COLLECTIONS STANDARD" in lbl_u:
                vals[run_date_str] = today_overdue_coll_std
            elif "CURRENT MONTH COLLECTIONS" in lbl_u:
                vals[run_date_str] = (unmatched_amt if add_unmatched else 0.0)
            else:
                vals[run_date_str] = 0.0

        # Also insert new monthly due column in Pending Dues!
        new_month_header = run_date.strftime("%b-%y")
        if new_month_header not in monthly_cols:
            monthly_cols = [new_month_header] + monthly_cols
            col_names = col_names[:7] + [new_month_header] + col_names[7:]
            for c in active_customers:
                c["monthly_dues"][new_month_header] = 0.0

    # 7. Update Bucket Movement Table
    # Compute today's bucket counts and POS in Crores
    b_counts = {"0-30": 0, "31-60": 0, "61-90": 0, "90+": 0, "Total": 0}
    b_pos = {"0-30": 0.0, "31-60": 0.0, "61-90": 0.0, "90+": 0.0, "Total": 0.0}

    for c in active_customers:
        dpd = c["dpd"]
        pos = c.get("total_outstanding", 0.0)
        if dpd <= 30:
            b = "0-30"
        elif dpd <= 60:
            b = "31-60"
        elif dpd <= 90:
            b = "61-90"
        else:
            b = "90+"

        b_counts[b] += 1
        b_pos[b] += pos
        b_counts["Total"] += 1
        b_pos["Total"] += pos

    # POS in Crores (1 Crore = 10^7)
    b_pos_cr = {k: round(v / 10000000.0, 4) for k, v in b_pos.items()}

    # Total AUM & Cust Count overrides or inherit
    prev_aum = 100.0
    prev_cust_count = 1000
    if bm_blocks:
        first_metrics = bm_blocks[0].get("metrics", {})
        for lbl, vals in first_metrics.items():
            if "TOTAL AUM" in lbl.upper():
                prev_aum = vals.get("Total", vals.get("0-30", 100.0))
            elif "CUST COUNT" in lbl.upper() and "%" not in lbl:
                prev_cust_count = int(vals.get("Total", vals.get("0-30", 1000)))

    aum_cr = overrides.get("total_aum_cr") or prev_aum
    cust_count = overrides.get("total_cust_count") or prev_cust_count

    today_bm_block = {
        "date": run_date_str,
        "bucket_cols": [("0-30", 2), ("31-60", 3), ("61-90", 4), ("90+", 5), ("Total", 6)],
        "row_order": ["Count", "POS (value)", "Total AUM", "Cust Count", "POS/AUM", "% in Cust Count"],
        "metrics": {
            "Count": b_counts,
            "POS (value)": b_pos_cr,
            "Total AUM": {k: aum_cr for k in b_counts},
            "Cust Count": {k: cust_count for k in b_counts},
            "POS/AUM": {k: round((b_pos_cr[k] / aum_cr), 4) if aum_cr else 0.0 for k in b_counts},
            "% in Cust Count": {k: round((b_counts[k] / cust_count), 4) if cust_count else 0.0 for k in b_counts},
        }
    }

    if not is_new_month and bm_blocks:
        # Refresh top block in place
        updated_bm_blocks = [today_bm_block] + bm_blocks[1:]
    else:
        # Prepend new block
        updated_bm_blocks = [today_bm_block] + bm_blocks

    # KPI summary for terminal output
    active_cases = len(active_customers)
    npa_cases = sum(1 for c in active_customers if c["dpd"] > 90)
    cleared_today_count = len(today_cleared)

    # Compute exact Collection Efficiency metrics matching Excel formulas
    def _ce_val(key_substr: str) -> float:
        for lbl, vals in updated_ce_data.get("data", {}).items():
            if key_substr in lbl.upper():
                return float(vals.get(run_date_str, 0.0) or 0.0)
        return 0.0

    ce_open_npa = _ce_val("OPENING OVERDUE NPA")
    ce_open_std = _ce_val("OPENING OVERDUE STANDARD")
    ce_dem_npa = _ce_val("DEMAND DUE NPA")
    ce_dem_std = _ce_val("DEMAND DUE STANDARD")
    ce_coll_npa = _ce_val("OVERDUE COLLECTIONS NPA")
    ce_coll_std = _ce_val("OVERDUE COLLECTIONS STANDARD")
    ce_coll_curr = _ce_val("CURRENT MONTH COLLECTIONS")

    ce_total_open = round(ce_open_npa + ce_open_std, 2)
    ce_total_dem_b = round(ce_dem_npa + ce_dem_std, 2)
    ce_total_dem_a = round(ce_total_open + ce_total_dem_b, 2)
    ce_total_coll_d = round(ce_coll_npa + ce_coll_std + ce_coll_curr, 2)
    ce_close_npa = round(ce_open_npa + ce_dem_npa - ce_coll_npa, 2)
    ce_close_std = round(ce_open_std + ce_dem_std - ce_coll_std - ce_coll_curr, 2)
    ce_total_close = round(ce_close_npa + ce_close_std, 2)

    tot_coll = round(today_overdue_coll_npa + today_overdue_coll_std, 2)
    eff_pct = round((ce_total_coll_d / ce_total_dem_a) * 100, 2) if ce_total_dem_a else 0.0

    kpi_summary = {
        "active_cases": active_cases,
        "npa_cases": npa_cases,
        "cleared_today": cleared_today_count,
        "cleared_sheet_created": (len(cleared_clients) > 0),
        "overdue_coll_npa": today_overdue_coll_npa,
        "overdue_coll_std": today_overdue_coll_std,
        "total_overdue_coll": tot_coll,
        "unmatched_count": len(unmatched_receipts),
        "unmatched_amount": unmatched_amt,
        "efficiency_pct": eff_pct,
        "ce_metrics": {
            "open_npa": ce_open_npa,
            "open_std": ce_open_std,
            "total_open": ce_total_open,
            "dem_npa": ce_dem_npa,
            "dem_std": ce_dem_std,
            "total_dem_b": ce_total_dem_b,
            "total_dem_a": ce_total_dem_a,
            "coll_npa": ce_coll_npa,
            "coll_std": ce_coll_std,
            "coll_curr": ce_coll_curr,
            "total_coll_d": ce_total_coll_d,
            "close_npa": ce_close_npa,
            "close_std": ce_close_std,
            "total_close": ce_total_close,
            "ratio_d_b": round((ce_total_coll_d / ce_total_dem_b) * 100, 2) if ce_total_dem_b else 0.0,
            "ratio_d_a": eff_pct,
            "ratio_c_b": round((ce_coll_curr / ce_total_dem_b) * 100, 2) if ce_total_dem_b else 0.0,
        },
    }

    return {
        "active_customers": active_customers,
        "cleared_clients": cleared_clients,
        "today_cleared": today_cleared,
        "col_names": col_names,
        "monthly_cols": monthly_cols,
        "fy_cols": metadata.get("fy_cols", []),
        "unmatched_receipts": unmatched_receipts,
        "today_overdue_coll_npa": today_overdue_coll_npa,
        "today_overdue_coll_std": today_overdue_coll_std,
        "today_total_paid_matched": today_total_paid_matched,
        "collection_efficiency_updated": updated_ce_data,
        "bucket_movement_updated": updated_bm_blocks,
        "is_new_month": is_new_month,
        "kpi_summary": kpi_summary,
        "metadata": metadata,
    }

