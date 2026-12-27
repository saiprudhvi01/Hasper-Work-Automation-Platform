"""Send email via Google Cloud Console (Gmail API over HTTPS) or Brevo fallback.

Why Gmail API instead of SMTP?
Render Free Tier blocks outbound SMTP ports (25, 465, 587). Gmail API uses
standard HTTPS (port 443) with OAuth 2.0 refresh tokens, so it works reliably
on Render Free Tier.

Environment variables:
  EMAIL_PROVIDER       - "gmail", "brevo", or "auto" (default: "auto")
  GMAIL_CLIENT_ID      - OAuth 2.0 Client ID from Google Cloud Console
  GMAIL_CLIENT_SECRET  - OAuth 2.0 Client Secret from Google Cloud Console
  GMAIL_REFRESH_TOKEN  - Refresh token generated once via get_gmail_token.py
  GMAIL_SENDER_EMAIL   - Your Gmail address (defaults to authenticated account)
  GMAIL_SENDER_NAME    - Display name (defaults to "Fleet Reports")

Fallback (used when Gmail vars are not configured):
  BREVO_API_KEY, BREVO_SENDER_EMAIL, BREVO_SENDER_NAME
"""
import base64
import email.utils
from email.message import EmailMessage
import mimetypes
import os
import requests

GMAIL_TOKEN_URL = "https://oauth2.googleapis.com/token"
GMAIL_SEND_URL = "https://gmail.googleapis.com/gmail/v1/users/me/messages/send"
BREVO_URL = "https://api.brevo.com/v3/smtp/email"


def _gmail_configured():
    return all(
        (os.environ.get(k) or "").strip()
        for k in ("GMAIL_CLIENT_ID", "GMAIL_CLIENT_SECRET", "GMAIL_REFRESH_TOKEN")
    )


def _get_gmail_access_token():
    r = requests.post(
        GMAIL_TOKEN_URL,
        data={
            "client_id": os.environ["GMAIL_CLIENT_ID"].strip(),
            "client_secret": os.environ["GMAIL_CLIENT_SECRET"].strip(),
            "refresh_token": os.environ["GMAIL_REFRESH_TOKEN"].strip(),
            "grant_type": "refresh_token",
        },
        timeout=30,
    )
    if r.status_code >= 300:
        raise RuntimeError(f"Google OAuth token error {r.status_code}: {r.text}")
    token = r.json().get("access_token")
    if not token:
        raise RuntimeError("Google OAuth response did not contain access_token")
    return token


def _send_via_gmail_api(subject, html, to_email, attachments=None):
    token = _get_gmail_access_token()
    sender_name = os.environ.get("GMAIL_SENDER_NAME") or os.environ.get("BREVO_SENDER_NAME") or "Fleet Reports"
    sender_email = (os.environ.get("GMAIL_SENDER_EMAIL") or "").strip()

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["To"] = to_email
    if sender_email:
        msg["From"] = email.utils.formataddr((sender_name, sender_email))
    msg.set_content("This report contains HTML content. Please open it in an HTML-capable email client.")
    msg.add_alternative(html, subtype="html")

    if attachments:
        for path, name in attachments:
            ctype, _ = mimetypes.guess_type(name)
            if not ctype:
                ctype = "application/octet-stream"
            maintype, subtype = ctype.split("/", 1)
            with open(path, "rb") as f:
                data = f.read()
            msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=name)

    raw_b64 = base64.urlsafe_b64encode(msg.as_bytes()).decode("ascii")
    r = requests.post(
        GMAIL_SEND_URL,
        json={"raw": raw_b64},
        timeout=60,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
            "Accept": "application/json",
        },
    )
    if r.status_code >= 300:
        raise RuntimeError(f"Gmail API error {r.status_code}: {r.text}")
    return r.json().get("id")


def _send_via_brevo(subject, html, to_email, attachments=None):
    api_key = os.environ["BREVO_API_KEY"]
    payload = {
        "sender": {
            "name": os.environ.get("BREVO_SENDER_NAME", "Fleet Reports"),
            "email": os.environ["BREVO_SENDER_EMAIL"],
        },
        "to": [{"email": to_email}],
        "subject": subject,
        "htmlContent": html,
    }
    if attachments:
        items = []
        for path, name in attachments:
            with open(path, "rb") as f:
                items.append({"name": name, "content": base64.b64encode(f.read()).decode()})
        payload["attachment"] = items
    r = requests.post(
        BREVO_URL,
        json=payload,
        timeout=60,
        headers={"api-key": api_key, "accept": "application/json", "content-type": "application/json"},
    )
    if r.status_code >= 300:
        raise RuntimeError(f"Brevo error {r.status_code}: {r.text}")
    return r.json().get("messageId")


def active_provider():
    pref = (os.environ.get("EMAIL_PROVIDER") or "auto").strip().lower()
    if pref == "gmail":
        return "gmail"
    if pref == "brevo":
        return "brevo"
    return "gmail" if _gmail_configured() else "brevo"


def send_email(subject, html, to_email, attachments=None):
    provider = active_provider()
    if provider == "gmail":
        return _send_via_gmail_api(subject, html, to_email, attachments)
    return _send_via_brevo(subject, html, to_email, attachments)
