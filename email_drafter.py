"""
email_drafter.py — Short & Crisp Daily Email Summary Drafter
Builds a concise, one-line-per-item daily summary email (plain text + clean HTML)
ready to copy-paste into Outlook/Gmail after each run. No SMTP libraries used.
"""

import ctypes
import datetime
import html
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def format_inr(amount: float, decimals: int = 2) -> str:
    """Format a number using Indian numbering commas (e.g., 14,50,000.00)."""
    neg = amount < 0
    val = abs(float(amount))
    rounded = f"{val:.{decimals}f}"
    if "." in rounded:
        int_part, dec_part = rounded.split(".")
        dec_suffix = f".{dec_part}"
    else:
        int_part = rounded
        dec_suffix = ""

    if len(int_part) <= 3:
        formatted = int_part
    else:
        last3 = int_part[-3:]
        rest = int_part[:-3]
        groups = []
        while len(rest) > 2:
            groups.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.append(rest)
        formatted = ",".join(reversed(groups)) + "," + last3

    return f"-{formatted}{dec_suffix}" if neg else f"{formatted}{dec_suffix}"


def build_email_draft(
    run_date: datetime.date,
    output_filename: str,
    reconciled: Dict[str, Any],
    audit: Dict[str, Any],
    config: Dict[str, Any],
) -> Dict[str, str]:
    """
    Build a short, crisp, line-by-line daily email summary ready for copy-paste.
    """
    run_date_str = run_date.strftime("%d-%m-%Y")
    company_name = config.get("company_name", "AHAM Housing Finance")
    signoff = config.get("email_signoff", "Operations")

    kpi = reconciled["kpi_summary"]
    ce = kpi.get("ce_metrics", {})
    bm_blocks = reconciled.get("bucket_movement_updated", [])
    latest_bm = bm_blocks[0]["metrics"] if bm_blocks else {}
    today_cleared = reconciled.get("today_cleared", [])

    b_cnt = latest_bm.get("Count", {})
    b_pos = latest_bm.get("POS (value)", {})
    b_pos_aum = latest_bm.get("POS/AUM", {})
    b_aum_val = float(latest_bm.get("Total AUM", {}).get("Total", 0.0) or 0.0)

    total_pos_cr = float(b_pos.get("Total", 0.0) or 0.0)
    total_pos_aum_pct = float(b_pos_aum.get("Total", 0.0) or 0.0) * 100.0
    npa_90_cnt = int(b_cnt.get("90+", 0) or 0)
    npa_90_pos = float(b_pos.get("90+", 0.0) or 0.0)

    subject = f"{company_name} - Daily Collection Efficiency & NPA Summary ({run_date_str})"

    if today_cleared:
        cleared_amt = sum(float(c.get("opening_overdue", 0.0) or 0.0) for c in today_cleared)
        cleared_line = (
            f"Cleared Today: {len(today_cleared)} account(s) "
            f"(Rs. {format_inr(cleared_amt)} cleared; logged in 'Cleared Clients' sheet)"
        )
    else:
        cleared_line = f"Cleared Today: 0 accounts (Opening: {audit['input_total']:,} -> Closing: {kpi['active_cases']:,})"

    if kpi["unmatched_count"] > 0:
        unmatched_line = (
            f"Unmatched Receipts: {kpi['unmatched_count']:,} "
            f"(Rs. {format_inr(kpi['unmatched_amount'])})"
        )
    else:
        unmatched_line = "Unmatched Receipts: 0"

    bullets: List[str] = [
        f"Pending Accounts: {kpi['active_cases']:,} (Standard: {audit['std_cases']:,} | NPA: {kpi['npa_cases']:,})",
        cleared_line,
        (
            f"Today's Overdue Collection: Rs. {format_inr(kpi['total_overdue_coll'])} "
            f"(Standard: Rs. {format_inr(kpi['overdue_coll_std'])} | NPA: Rs. {format_inr(kpi['overdue_coll_npa'])})"
        ),
        (
            f"MTD Collection (D): Rs. {format_inr(ce.get('total_coll_d', 0.0))} "
            f"(Overall Eff. D/A: {ce.get('ratio_d_a', 0.0):.2f}% | Monthly Eff. C/B: {ce.get('ratio_c_b', 0.0):.2f}%)"
        ),
        (
            f"Closing Overdue: Rs. {format_inr(ce.get('total_close', 0.0))} "
            f"(Standard: Rs. {format_inr(ce.get('close_std', 0.0))} | NPA: Rs. {format_inr(ce.get('close_npa', 0.0))})"
        ),
        (
            f"Total Pending POS: Rs. {total_pos_cr:.2f} Cr. "
            f"({total_pos_aum_pct:.2f}% of Rs. {format_inr(b_aum_val)} Cr. AUM | 90+ DPD: {npa_90_cnt:,} cases, Rs. {npa_90_pos:.2f} Cr.)"
        ),
        unmatched_line,
    ]

    bullet_text = "\n".join(f"- {line}" for line in bullets)
    text_body = (
        f"Subject: {subject}\n\n"
        f"Dear Team,\n\n"
        f"Please find attached the updated Collection Efficiency report ({output_filename}) as of {run_date_str}.\n\n"
        f"Daily Summary:\n"
        f"{bullet_text}\n\n"
        f"Regards,\n"
        f"{signoff}"
    )

    bullet_html = "".join(
        f'<li style="margin:3px 0;">{html.escape(line)}</li>' for line in bullets
    )
    html_body = (
        '<!DOCTYPE html><html><head><meta charset="utf-8"></head>'
        '<body style="font-family:Calibri,Arial,sans-serif;font-size:14px;color:#111111;line-height:1.45;">'
        f'<p style="margin:0 0 10px 0;"><strong>Subject:</strong> {html.escape(subject)}</p>'
        '<p style="margin:0 0 10px 0;">Dear Team,</p>'
        f'<p style="margin:0 0 10px 0;">Please find attached the updated Collection Efficiency report (<strong>{html.escape(output_filename)}</strong>) as of <strong>{html.escape(run_date_str)}</strong>.</p>'
        '<p style="margin:0 0 4px 0;"><strong>Daily Summary:</strong></p>'
        f'<ul style="margin:0 0 12px 18px;padding:0;">{bullet_html}</ul>'
        f'<p style="margin:0;">Regards,<br>{html.escape(signoff)}</p>'
        "</body></html>"
    )

    return {"subject": subject, "text": text_body, "html": html_body}


def save_email_drafts(logs_dir: Path, run_date_str: str, draft: Dict[str, str]) -> Tuple[Path, Path]:
    """Save plain-text and HTML email drafts into the logs directory."""
    logs_dir.mkdir(parents=True, exist_ok=True)
    txt_path = logs_dir / f"Email_Draft_{run_date_str}.txt"
    html_path = logs_dir / f"Email_Draft_{run_date_str}.html"

    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(draft["text"] + "\n")

    with open(html_path, "w", encoding="utf-8") as f:
        f.write(draft["html"])

    return txt_path, html_path


def _build_cf_html_payload(html_body: str) -> bytes:
    """Build Windows CF_HTML clipboard payload with exact UTF-8 byte offsets."""
    start_marker = "<!--StartFragment-->"
    end_marker = "<!--EndFragment-->"
    body_start = html_body.find("<body")
    if body_start != -1:
        gt = html_body.find(">", body_start)
        body_end = html_body.rfind("</body>")
        fragment = html_body[gt + 1:body_end] if gt != -1 and body_end != -1 else html_body
    else:
        fragment = html_body

    # Strip the Subject line from pasted HTML body so user pastes straight into mail body
    subj_p_end = fragment.find("</p>")
    if "Subject:" in fragment[:200] and subj_p_end != -1:
        fragment = fragment[subj_p_end + 4:]

    header_template = (
        "Version:0.9\r\n"
        "StartHTML:{:010d}\r\n"
        "EndHTML:{:010d}\r\n"
        "StartFragment:{:010d}\r\n"
        "EndFragment:{:010d}\r\n"
        "SourceURL:about:blank\r\n"
    )
    prefix = f"<html><body>{start_marker}"
    suffix = f"{end_marker}</body></html>"

    dummy_header = header_template.format(0, 0, 0, 0)
    full_dummy = dummy_header + prefix + fragment + suffix

    start_html = len(dummy_header.encode("utf-8"))
    start_frag = len((dummy_header + prefix).encode("utf-8"))
    end_frag = len((dummy_header + prefix + fragment).encode("utf-8"))
    end_html = len(full_dummy.encode("utf-8"))

    final_header = header_template.format(start_html, end_html, start_frag, end_frag)
    return (final_header + prefix + fragment + suffix).encode("utf-8") + b"\x00"


def copy_draft_to_clipboard(text_body: str, html_body: str) -> bool:
    """
    Copy both rich CF_HTML and plain CF_UNICODETEXT to the Windows clipboard
    using pure ctypes (no extra packages). Fails gracefully if unavailable.
    """
    if sys.platform != "win32":
        return False

    try:
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32

        kernel32.GetConsoleWindow.argtypes = []
        kernel32.GetConsoleWindow.restype = ctypes.c_void_p
        kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
        kernel32.GlobalAlloc.restype = ctypes.c_void_p
        kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
        kernel32.GlobalLock.restype = ctypes.c_void_p
        kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
        kernel32.GlobalUnlock.restype = ctypes.c_bool
        kernel32.GlobalFree.argtypes = [ctypes.c_void_p]
        kernel32.GlobalFree.restype = ctypes.c_void_p

        user32.OpenClipboard.argtypes = [ctypes.c_void_p]
        user32.OpenClipboard.restype = ctypes.c_bool
        user32.EmptyClipboard.argtypes = []
        user32.EmptyClipboard.restype = ctypes.c_bool
        user32.CloseClipboard.argtypes = []
        user32.CloseClipboard.restype = ctypes.c_bool
        user32.RegisterClipboardFormatW.argtypes = [ctypes.c_wchar_p]
        user32.RegisterClipboardFormatW.restype = ctypes.c_uint
        user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
        user32.SetClipboardData.restype = ctypes.c_void_p

        GMEM_MOVEABLE_ZEROINIT = 0x0042
        CF_UNICODETEXT = 13
        cf_html_fmt = user32.RegisterClipboardFormatW("HTML Format")

        def _alloc_and_copy(raw_bytes: bytes) -> Optional[int]:
            h_mem = kernel32.GlobalAlloc(GMEM_MOVEABLE_ZEROINIT, len(raw_bytes))
            if not h_mem:
                return None
            ptr = kernel32.GlobalLock(h_mem)
            if not ptr:
                kernel32.GlobalFree(h_mem)
                return None
            ctypes.memmove(ptr, raw_bytes, len(raw_bytes))
            kernel32.GlobalUnlock(h_mem)
            return h_mem

        body_idx = text_body.find("Dear Team,")
        clip_text = text_body[body_idx:] if body_idx != -1 else text_body

        text_bytes = clip_text.replace("\n", "\r\n").encode("utf-16-le") + b"\x00\x00"
        html_bytes = _build_cf_html_payload(html_body)

        hwnd = kernel32.GetConsoleWindow() or None
        if not user32.OpenClipboard(hwnd):
            return False

        try:
            user32.EmptyClipboard()
            h_html = _alloc_and_copy(html_bytes)
            if h_html and cf_html_fmt:
                if not user32.SetClipboardData(cf_html_fmt, h_html):
                    kernel32.GlobalFree(h_html)

            h_txt = _alloc_and_copy(text_bytes)
            if h_txt:
                if not user32.SetClipboardData(CF_UNICODETEXT, h_txt):
                    kernel32.GlobalFree(h_txt)
        finally:
            user32.CloseClipboard()

        return True
    except Exception:
        return False
