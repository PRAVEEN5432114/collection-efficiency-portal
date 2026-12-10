"""
main.py -- Production CLI Entry Point
Daily Home Loan / NBFC Collection Efficiency & NPA Reconciliation Automation.
Pure local Windows automation without pandas, numpy, streamlit, or SMTP.
"""

import sys
import os
import json
import csv
import datetime
import argparse
from pathlib import Path

# Add current folder to path
BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR))

from loader import (
    ensure_directories,
    find_baseline_file,
    find_receipt_file,
    load_receipts,
    load_baseline_workbook,
)
from reconciler import reconcile_daily
from excel_writer import write_collection_workbook, find_logo_path
from email_drafter import build_email_draft, save_email_drafts, copy_draft_to_clipboard


def parse_args():
    parser = argparse.ArgumentParser(
        description="Daily Home Loan / NBFC Collection Efficiency & NPA Reconciliation"
    )
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        help="Run date in DD-MM-YYYY format (defaults to today's date)."
    )
    return parser.parse_args()


def log_message(log_file: Path, message: str):
    """Appends timestamped message to daily run log file and flushes."""
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(log_file, "a", encoding="utf-8") as f:
        f.write(f"[{timestamp}] {message}\n")


def write_unmatched_receipts_csv(unmatched_path: Path, unmatched_receipts: list):
    """Writes unmatched receipts to CSV for audit tracking."""
    unmatched_path.parent.mkdir(parents=True, exist_ok=True)
    with open(unmatched_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Loan ID", "Paid Amount", "Receipt Date", "Status"])
        for r in unmatched_receipts:
            dt_str = (
                r["receipt_date"].strftime("%d-%m-%Y")
                if isinstance(r["receipt_date"], (datetime.datetime, datetime.date))
                else str(r["receipt_date"])
            )
            writer.writerow([r["loan_id"], f"{r['paid_amount']:.2f}", dt_str, "Unmatched (Not in Pending Dues)"])


def print_terminal_summary(
    mode_text: str,
    logo_text: str,
    baseline_file: str,
    receipt_file: str,
    output_file: str,
    kpi: dict,
    audit: dict,
    unmatched_csv_path: str
):
    """Prints a structured, strict input-vs-output terminal KPI & audit summary."""
    box_width = 78
    line = "=" * box_width
    subline = "-" * box_width

    status_tag = (
        "[PASS] EXACT MATCH (Input - Cleared = Generated Output)"
        if audit["passed"]
        else f"[FAIL] MISMATCH DETECTED (Variance: {audit['variance']:+d})"
    )

    print()
    print(line)
    print("  NBFC COLLECTION EFFICIENCY & NPA RECONCILIATION -- DAILY RUN SUMMARY")
    print(line)
    print(f"  * Execution Mode      : {mode_text}")
    print(f"  * Company Logo        : {logo_text}")
    print(f"  * Input Baseline File : {baseline_file}")
    print(f"  * Receipt File Read   : {receipt_file}")
    print(f"  * Output Workbook     : {output_file}")
    print(subline)
    print("  STRICT ACCOUNT RECONCILIATION AUDIT (INPUT vs GENERATED FILE):")
    print(f"    - Total Accounts in Input File      : {audit['input_total']:,} (Unique LANs: {audit['input_unique']:,})")
    if audit["input_dups"] > 0:
        print(f"    - [WARNING] Duplicate LANs in Input : {audit['input_dups']:,}")
    print(f"    - Receipt Entries Loaded            : {audit['receipts_loaded']:,} (Matched Accounts: {audit['matched_accounts']:,})")
    print(f"    - Accounts Cleared Today            : {audit['cleared_today']:,}")
    print(f"    - Expected Output Accounts          : {audit['expected_output']:,}")
    print(f"    - Total Accounts in Generated File  : {audit['verified_output']:,} (Verified from saved Excel)")
    print(f"    - Audit Check Status                : {status_tag}")
    print(subline)
    print("  PORTFOLIO & NPA BREAKDOWN (GENERATED OUTPUT):")
    print(f"    - Standard Pending Cases (<=90 DPD) : {audit['std_cases']:,}")
    print(f"    - NPA Cases (>90 DPD)               : {kpi['npa_cases']:,}")
    print(f"    - Active Pending Cases (Total)      : {kpi['active_cases']:,}")
    print(f"    - 4th Sheet ('Cleared Clients')     : {'YES (Created)' if kpi['cleared_sheet_created'] else 'NO (0 Cleared)'}")
    print(subline)
    print("  COLLECTION & RECOVERY METRICS:")
    print(f"    - Overdue Collected (Standard)      : Rs. {kpi['overdue_coll_std']:>14,.2f}")
    print(f"    - Overdue Collected (NPA)           : Rs. {kpi['overdue_coll_npa']:>14,.2f}")
    print(f"    - Total Overdue Collected           : Rs. {kpi['total_overdue_coll']:>14,.2f}")
    print(f"    - Overall Efficiency (D/A)          : {kpi['efficiency_pct']:>17.2f} %")
    print(subline)
    print("  AUDIT & EXCEPTION TRACKING:")
    print(f"    - Unmatched Receipt Loans Count     : {kpi['unmatched_count']:,} (Amount: Rs. {kpi['unmatched_amount']:,.2f})")
    print(f"    - Unmatched Receipts Log Path       : {unmatched_csv_path}")
    print(line)
    print()


def main():
    args = parse_args()

    # Determine Run Date
    if args.date:
        try:
            run_date = datetime.datetime.strptime(args.date, "%d-%m-%Y").date()
        except ValueError:
            print(f"[ERROR] Invalid date format '{args.date}'. Expected DD-MM-YYYY.")
            sys.exit(1)
    else:
        run_date = datetime.date.today()

    run_date_str = run_date.strftime("%d-%m-%Y")

    # Load configuration
    config_path = BASE_DIR / "config.json"
    if not config_path.exists():
        print(f"[ERROR] Configuration file '{config_path}' not found.")
        sys.exit(1)

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    # Auto-create missing folders
    dirs = ensure_directories(config, BASE_DIR)
    outputs_dir = dirs["outputs"]
    receipts_dir = dirs["receipts"]
    logs_dir = dirs["logs"]
    assets_dir = dirs["assets"]

    run_log_file = logs_dir / f"run_{run_date_str}.log"
    log_message(run_log_file, f"Starting Collection Efficiency Run for date {run_date_str}...")

    # 1. Baseline Auto-Detection with Double-Run Protection
    baseline_path, is_legacy_day1 = find_baseline_file(outputs_dir, run_date)
    if not baseline_path or not baseline_path.exists():
        msg = f"[ERROR] No valid baseline file found in '{outputs_dir}' strictly earlier than {run_date_str}."
        print(msg)
        log_message(run_log_file, msg)
        sys.exit(1)

    log_message(run_log_file, f"Selected Baseline File: {baseline_path.name} (Legacy Day 1: {is_legacy_day1})")

    # 2. Receipt Auto-Detection
    receipt_path = find_receipt_file(receipts_dir)
    if not receipt_path or not receipt_path.exists():
        msg = f"[ERROR] No valid receipts file found in '{receipts_dir}' (.xlsx, .xls, .csv)."
        print(msg)
        log_message(run_log_file, msg)
        sys.exit(1)

    log_message(run_log_file, f"Selected Receipts File: {receipt_path.name}")

    # 3. Load Receipts
    receipt_col_mapping = config.get("receipt_columns", {})
    receipts = load_receipts(receipt_path, receipt_col_mapping)
    log_message(run_log_file, f"Loaded {len(receipts)} receipt entries from {receipt_path.name}.")

    # 4. Load Baseline Workbook (Dual-Mode: Day 1 Single-Sheet vs Day 2+ Multi-Sheet)
    baseline_data = load_baseline_workbook(baseline_path)
    detected_mode = baseline_data["mode"]
    mode_text = "DAY 1 SINGLE-SHEET AUTO-SPLIT" if detected_mode == "SINGLE_SHEET" else "DAY 2+ MULTI-SHEET ROLLING"
    input_customers = baseline_data["pending_dues"][0]
    input_total = len(input_customers)
    input_unique = len({c["loan_id"] for c in input_customers if c.get("loan_id")})
    input_dups = input_total - input_unique
    log_message(
        run_log_file,
        f"Detected Workbook Structure: {mode_text} | Input Accounts: {input_total} (Unique LANs: {input_unique})"
    )

    # 5. Execute Core Reconciliation
    reconciled = reconcile_daily(baseline_data, receipts, run_date, config)
    kpi = reconciled["kpi_summary"]
    matched_accounts = sum(1 for c in input_customers if (c.get("paid_today") or 0.0) > 0.001)
    cleared_today = len(reconciled["today_cleared"])
    output_active_mem = len(reconciled["active_customers"])

    # 6. Export Unmatched Receipts Log
    unmatched_csv_path = logs_dir / f"Unmatched_Receipts_{run_date_str}.csv"
    write_unmatched_receipts_csv(unmatched_csv_path, reconciled["unmatched_receipts"])
    log_message(run_log_file, f"Wrote {len(reconciled['unmatched_receipts'])} unmatched receipts to {unmatched_csv_path.name}.")

    # 7. Generate Branded Excel Output Workbook
    output_filename = f"Collection_Efficiency_{run_date_str}.xlsx"
    output_path = outputs_dir / output_filename
    write_collection_workbook(output_path, reconciled, run_date, assets_dir)
    log_message(run_log_file, f"Generated and saved branded output workbook to: {output_path.name}")

    # 8. Strict Post-Write Verification (re-read generated Excel from disk)
    verified_data = load_baseline_workbook(output_path)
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

    log_message(
        run_log_file,
        f"STRICT AUDIT: Input={input_total}, Cleared={cleared_today}, Expected={expected_output}, "
        f"VerifiedOutput={verified_output}, Status={'PASS' if audit_passed else 'FAIL'}"
    )

    # Check logo status
    detected_logo = find_logo_path(assets_dir)
    logo_text = f"Yes ({detected_logo.name})" if detected_logo else "No (Text Banner Fallback)"

    # 9. Print Executive Terminal KPI & Strict Audit Box
    print_terminal_summary(
        mode_text=mode_text,
        logo_text=logo_text,
        baseline_file=baseline_path.name,
        receipt_file=receipt_path.name,
        output_file=output_filename,
        kpi=kpi,
        audit=audit,
        unmatched_csv_path=str(unmatched_csv_path)
    )
    if not audit_passed:
        log_message(run_log_file, f"[ERROR] Strict account count audit FAILED (variance={variance:+d}).")
        sys.exit(2)

    # 10. Generate & Print Copy-Paste-Ready Email Draft
    email_draft = build_email_draft(
        run_date=run_date,
        output_filename=output_filename,
        reconciled=reconciled,
        audit=audit,
        config=config,
    )
    txt_draft_path, html_draft_path = save_email_drafts(logs_dir, run_date_str, email_draft)
    copied_to_clip = copy_draft_to_clipboard(email_draft["text"], email_draft["html"])

    print("=" * 78)
    print("  COPY-PASTE READY EMAIL DRAFT (START)")
    print("=" * 78)
    print()
    print(email_draft["text"])
    print()
    print("=" * 78)
    print("  COPY-PASTE READY EMAIL DRAFT (END)")
    print("=" * 78)
    print(f"  * Saved Text Draft : {txt_draft_path}")
    print(f"  * Saved HTML Draft : {html_draft_path} (Open in browser for styled Outlook/Gmail table)")
    if copied_to_clip:
        print("  * Clipboard Status : Rich HTML & Text body copied (press Ctrl+V in Outlook/Gmail)")
    print()

    log_message(run_log_file, f"Email draft saved: {txt_draft_path.name} / {html_draft_path.name} (Clipboard={copied_to_clip})")
    log_message(run_log_file, "Collection Efficiency Run completed successfully.")


if __name__ == "__main__":
    main()
