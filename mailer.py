"""Send email through Brevo's transactional API."""
import base64
import os
import requests

BREVO_URL = "https://api.brevo.com/v3/smtp/email"


def send_email(subject, html, to_email, attachments=None):
    api_key = os.environ["BREVO_API_KEY"]
    payload = {
        "sender": {"name": os.environ.get("BREVO_SENDER_NAME", "Fleet Reports"),
                   "email": os.environ["BREVO_SENDER_EMAIL"]},
        "to": [{"email": to_email}],
        "subject": subject,
        "htmlContent": html,
    }
    if attachments:
        payload["attachment"] = [
            {"name": name, "content": base64.b64encode(open(path, "rb").read()).decode()}
            for path, name in attachments
        ]
    r = requests.post(BREVO_URL, json=payload, timeout=60,
                      headers={"api-key": api_key, "accept": "application/json", "content-type": "application/json"})
    if r.status_code >= 300:
        raise RuntimeError(f"Brevo error {r.status_code}: {r.text}")
    return r.json().get("messageId")
