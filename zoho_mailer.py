"""
zoho_mailer.py — Zoho Mail OAuth2 API Client & Recipient Parser
Exchanges Zoho OAuth2 refresh tokens for access tokens, uploads .xlsx attachments,
and dispatches HTML-formatted emails via the Zoho Mail REST API.
"""

import html
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote

import requests
from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent
ENV_PATH = BASE_DIR / ".env"

EMAIL_REGEX = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")


def load_zoho_env(env_path: Optional[Path] = None) -> Dict[str, str]:
    """Load Zoho Mail configuration from .env and return normalized settings."""
    target_env = env_path or ENV_PATH
    if target_env.exists():
        load_dotenv(dotenv_path=target_env, override=True)
    else:
        load_dotenv(override=False)

    domain = (os.getenv("ZOHO_DOMAIN") or "in").strip().lstrip(".")
    accounts_url = (
        os.getenv("ZOHO_ACCOUNTS_URL")
        or f"https://accounts.zoho.{domain}/oauth/v2/token"
    ).strip()
    mail_base_url = (
        os.getenv("ZOHO_MAIL_BASE_URL")
        or f"https://mail.zoho.{domain}"
    ).strip().rstrip("/")
    from_email = (
        os.getenv("ZOHO_FROM_EMAIL")
        or os.getenv("ZOHO_EMAIL")
        or ""
    ).strip()

    return {
        "domain": domain,
        "accounts_url": accounts_url,
        "mail_base_url": mail_base_url,
        "client_id": (os.getenv("ZOHO_CLIENT_ID") or "").strip(),
        "client_secret": (os.getenv("ZOHO_CLIENT_SECRET") or "").strip(),
        "refresh_token": (os.getenv("ZOHO_REFRESH_TOKEN") or "").strip(),
        "account_id": (os.getenv("ZOHO_ACCOUNT_ID") or "").strip(),
        "from_email": from_email,
        "default_to": (os.getenv("DEFAULT_MAIL_TO") or "").strip(),
        "default_cc": (os.getenv("DEFAULT_MAIL_CC") or "").strip(),
        "default_bcc": (os.getenv("DEFAULT_MAIL_BCC") or "").strip(),
    }


def parse_recipients(raw_text: str) -> Tuple[List[str], List[str]]:
    """
    Parse unlimited recipients separated by commas, semicolons, newlines, or whitespace,
    including 'Display Name <email@domain.com>' format.
    Deduplicates valid emails case-insensitively while preserving order and returns
    (valid_emails, invalid_tokens).
    """
    if not raw_text or not raw_text.strip():
        return [], []

    # Normalize Display Name <email@domain.com> blocks across chunks before splitting whitespace
    chunks = re.split(r"[,;\r\n]+", raw_text)
    normalized_tokens: List[str] = []
    for chunk in chunks:
        cleaned_chunk = chunk.strip()
        if not cleaned_chunk:
            continue
        if "<" in cleaned_chunk and ">" in cleaned_chunk:
            cleaned_chunk = re.sub(r"[^<>]*?<([^<>]+)>", r" \1 ", cleaned_chunk)
        for tok in re.split(r"\s+", cleaned_chunk.strip()):
            if tok:
                normalized_tokens.append(tok)

    valid: List[str] = []
    invalid: List[str] = []
    seen_lower = set()

    for tok in normalized_tokens:
        candidate = tok.strip()
        if not candidate:
            continue
        if EMAIL_REGEX.match(candidate):
            low = candidate.lower()
            if low not in seen_lower:
                seen_lower.add(low)
                valid.append(candidate)
        else:
            invalid.append(candidate)

    return valid, invalid


def plain_text_to_html(body_text: str) -> str:
    """Convert plain-text email content into clean HTML preserving line breaks."""
    escaped = html.escape(body_text or "")
    # Preserve double-spaces or indentation and convert newlines to <br>
    html_lines = []
    for line in escaped.splitlines():
        if line.startswith("- "):
            html_lines.append(f"&bull;&nbsp;{line[2:]}")
        else:
            html_lines.append(line)
    joined = "<br>\n".join(html_lines)
    return (
        '<div style="font-family: Calibri, Arial, sans-serif; '
        'font-size: 14px; color: #111111; line-height: 1.5;">'
        f"{joined}"
        "</div>"
    )


class ZohoMailError(RuntimeError):
    """Raised when Zoho OAuth2 or Mail API returns an error."""


class ZohoMailClient:
    """Zoho Mail REST API client using OAuth2 refresh-token flow."""

    def __init__(self, env_path: Optional[Path] = None, timeout: int = 30):
        self.config = load_zoho_env(env_path)
        self.timeout = timeout
        self.accounts_url = self.config["accounts_url"]
        self.mail_base_url = self.config["mail_base_url"]
        self.client_id = self.config["client_id"]
        self.client_secret = self.config["client_secret"]
        self.refresh_token = self.config["refresh_token"]
        self.account_id = self.config["account_id"]
        self.from_email = self.config["from_email"]

    def validate_config(self) -> None:
        """Ensure mandatory Zoho OAuth2 credentials and sender email are present."""
        missing = []
        if not self.client_id:
            missing.append("ZOHO_CLIENT_ID")
        if not self.client_secret:
            missing.append("ZOHO_CLIENT_SECRET")
        if not self.refresh_token:
            missing.append("ZOHO_REFRESH_TOKEN")
        if not self.from_email:
            missing.append("ZOHO_FROM_EMAIL / ZOHO_EMAIL")
        if missing:
            raise ZohoMailError(
                f"Missing required Zoho configuration in .env: {', '.join(missing)}"
            )

    def get_access_token(self) -> str:
        """Exchange ZOHO_REFRESH_TOKEN at ZOHO_ACCOUNTS_URL for a short-lived access token."""
        self.validate_config()
        payload = {
            "refresh_token": self.refresh_token,
            "client_id": self.client_id,
            "client_secret": self.client_secret,
            "grant_type": "refresh_token",
        }
        try:
            resp = requests.post(self.accounts_url, data=payload, timeout=self.timeout)
        except requests.RequestException as exc:
            raise ZohoMailError(f"Network error contacting Zoho OAuth endpoint: {exc}") from exc

        try:
            data = resp.json()
        except ValueError as exc:
            raise ZohoMailError(
                f"Unexpected non-JSON response from Zoho OAuth ({resp.status_code}): {resp.text[:300]}"
            ) from exc

        if resp.status_code >= 400 or "error" in data or not data.get("access_token"):
            err_detail = data.get("error_description") or data.get("error") or resp.text[:300]
            raise ZohoMailError(f"Zoho OAuth token exchange failed: {err_detail}")

        return str(data["access_token"])

    def get_account_id(self, access_token: str) -> str:
        """
        Return ZOHO_ACCOUNT_ID directly from .env if configured,
        falling back to GET {ZOHO_MAIL_BASE_URL}/api/accounts only when blank.
        """
        if self.account_id:
            return self.account_id

        url = f"{self.mail_base_url}/api/accounts"
        headers = {"Authorization": f"Zoho-oauthtoken {access_token}"}
        try:
            resp = requests.get(url, headers=headers, timeout=self.timeout)
        except requests.RequestException as exc:
            raise ZohoMailError(f"Network error fetching Zoho Mail accounts: {exc}") from exc

        try:
            data = resp.json()
        except ValueError as exc:
            raise ZohoMailError(
                f"Unexpected non-JSON response from Zoho Accounts API ({resp.status_code})"
            ) from exc

        if resp.status_code >= 400:
            raise ZohoMailError(f"Failed to resolve Zoho Account ID ({resp.status_code}): {data}")

        accounts = data.get("data") or []
        if isinstance(accounts, dict):
            accounts = [accounts]
        if not accounts:
            raise ZohoMailError("No Zoho Mail accounts returned for the authorized user.")

        # Prefer matching sender email if multiple accounts exist
        for acc in accounts:
            primary_addr = str(acc.get("primaryEmailAddress") or "").strip().lower()
            send_details = acc.get("sendMailDetails") or []
            send_addrs = {
                str(d.get("fromAddress") or "").strip().lower()
                for d in send_details
                if isinstance(d, dict)
            }
            if self.from_email.lower() == primary_addr or self.from_email.lower() in send_addrs:
                resolved = str(acc.get("accountId") or "").strip()
                if resolved:
                    return resolved

        resolved = str(accounts[0].get("accountId") or "").strip()
        if not resolved:
            raise ZohoMailError("Zoho Accounts API response did not contain an accountId.")
        return resolved

    def upload_attachment(
        self,
        access_token: str,
        account_id: str,
        file_bytes: bytes,
        filename: str,
    ) -> Dict[str, Any]:
        """
        Upload an attachment binary via:
        POST {ZOHO_MAIL_BASE_URL}/api/accounts/{accountId}/messages/attachments?fileName=...
        """
        encoded_name = quote(filename, safe="")
        url = f"{self.mail_base_url}/api/accounts/{account_id}/messages/attachments?fileName={encoded_name}"
        headers = {
            "Authorization": f"Zoho-oauthtoken {access_token}",
            "Content-Type": "application/octet-stream",
        }
        try:
            resp = requests.post(url, headers=headers, data=file_bytes, timeout=max(self.timeout, 60))
        except requests.RequestException as exc:
            raise ZohoMailError(f"Network error uploading attachment '{filename}': {exc}") from exc

        try:
            payload = resp.json()
        except ValueError as exc:
            raise ZohoMailError(
                f"Unexpected non-JSON response from attachment upload ({resp.status_code}): {resp.text[:300]}"
            ) from exc

        if resp.status_code >= 400:
            raise ZohoMailError(f"Zoho attachment upload failed ({resp.status_code}): {payload}")

        att_data = payload.get("data")
        if isinstance(att_data, list):
            att_data = att_data[0] if att_data else None
        if not isinstance(att_data, dict) or not att_data.get("storeName"):
            raise ZohoMailError(f"Zoho attachment upload returned unexpected data: {payload}")

        return {
            "storeName": att_data["storeName"],
            "attachmentPath": att_data.get("attachmentPath", ""),
            "attachmentName": att_data.get("attachmentName") or filename,
        }

    def _post_message(
        self,
        url: str,
        headers: Dict[str, str],
        message_payload: Dict[str, Any],
    ) -> Tuple[int, Dict[str, Any], Optional[str]]:
        """Execute POST to Zoho Mail messages endpoint and return (status_code, json, error_text)."""
        try:
            resp = requests.post(url, headers=headers, json=message_payload, timeout=self.timeout)
        except requests.RequestException as exc:
            raise ZohoMailError(f"Network error sending Zoho Mail message: {exc}") from exc

        try:
            resp_json = resp.json()
        except ValueError as exc:
            raise ZohoMailError(
                f"Unexpected non-JSON response from Zoho Send API ({resp.status_code}): {resp.text[:300]}"
            ) from exc

        status_block = resp_json.get("status") or {}
        status_code = status_block.get("code", resp.status_code)
        if resp.status_code >= 400 or (isinstance(status_code, int) and status_code >= 400):
            more_info = (resp_json.get("data") or {}).get("moreInfo") or status_block.get("description") or resp_json
            return int(status_code), resp_json, str(more_info)

        return int(status_code), resp_json, None

    def send_mail(
        self,
        to_recipients: Optional[List[str]] = None,
        subject: str = "",
        body_text: str = "",
        cc_recipients: Optional[List[str]] = None,
        bcc_recipients: Optional[List[str]] = None,
        attachment_bytes: Optional[bytes] = None,
        attachment_filename: Optional[str] = None,
        is_html: bool = False,
    ) -> Dict[str, Any]:
        """
        Authenticate via OAuth2, upload optional attachment, and send HTML email via Zoho Mail API.
        Allows sending when at least one valid recipient exists in To, CC, or BCC.
        """
        to_list = [e.strip() for e in (to_recipients or []) if e and e.strip()]
        cc_list = [e.strip() for e in (cc_recipients or []) if e and e.strip()]
        bcc_list = [e.strip() for e in (bcc_recipients or []) if e and e.strip()]

        if not (to_list or cc_list or bcc_list):
            raise ValueError("Enter at least one valid recipient in To, CC, or BCC.")
        if not subject or not subject.strip():
            raise ZohoMailError("Email subject cannot be empty.")

        access_token = self.get_access_token()
        account_id = self.get_account_id(access_token)

        attachments_payload: List[Dict[str, Any]] = []
        if attachment_bytes is not None and attachment_filename:
            uploaded = self.upload_attachment(
                access_token=access_token,
                account_id=account_id,
                file_bytes=attachment_bytes,
                filename=attachment_filename,
            )
            attachments_payload.append(uploaded)

        html_content = body_text if is_html else plain_text_to_html(body_text)

        message_payload: Dict[str, Any] = {
            "fromAddress": self.from_email,
            "subject": subject.strip(),
            "mailFormat": "html",
            "content": html_content,
        }
        if to_list:
            message_payload["toAddress"] = ", ".join(to_list)
        if cc_list:
            message_payload["ccAddress"] = ", ".join(cc_list)
        if bcc_list:
            message_payload["bccAddress"] = ", ".join(bcc_list)
        if attachments_payload:
            message_payload["attachments"] = attachments_payload

        url = f"{self.mail_base_url}/api/accounts/{account_id}/messages"
        headers = {
            "Authorization": f"Zoho-oauthtoken {access_token}",
            "Content-Type": "application/json",
        }

        status_code, resp_json, err_text = self._post_message(url, headers, message_payload)

        # Safeguard for BCC-only / CC-only sends if Zoho API requires a toAddress field
        if err_text is not None and not to_list:
            err_lower = err_text.lower()
            if any(k in err_lower for k in ("toaddress", "to address", "to_address", "recipient", "mandatory", "required")):
                retry_payload = dict(message_payload)
                retry_payload["toAddress"] = self.from_email
                status_code, resp_json, err_text = self._post_message(url, headers, retry_payload)

        if err_text is not None:
            raise ZohoMailError(f"Zoho Mail send failed ({status_code}): {err_text}")

        data_block = resp_json.get("data") or {}
        return {
            "status_code": status_code,
            "message_id": data_block.get("messageId") or data_block.get("mailId") or "",
            "from": self.from_email,
            "to": to_list,
            "cc": cc_list,
            "bcc": bcc_list,
            "subject": subject.strip(),
            "attachment": attachment_filename,
            "raw": resp_json,
        }

