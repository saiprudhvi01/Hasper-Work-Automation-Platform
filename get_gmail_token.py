"""One-time helper to get GMAIL_REFRESH_TOKEN from Google Cloud Console OAuth 2.0.

Usage (run locally on your computer):
  1. Set GMAIL_CLIENT_ID and GMAIL_CLIENT_SECRET (or enter them when prompted).
  2. Run: python get_gmail_token.py
  3. Sign in with the Gmail account you want to send reports from.
  4. Copy the printed GMAIL_REFRESH_TOKEN into Render Environment variables.

Make sure this exact Authorized Redirect URI is added to your OAuth 2.0 Client
in Google Cloud Console (APIs & Services -> Credentials):
  http://localhost:8765/callback
"""
import http.server
import os
import urllib.parse
import webbrowser

import requests

REDIRECT_URI = "http://localhost:8765/callback"
SCOPE = "https://www.googleapis.com/auth/gmail.send"


def main():
    client_id = (os.environ.get("GMAIL_CLIENT_ID") or input("Enter GMAIL_CLIENT_ID: ")).strip()
    client_secret = (os.environ.get("GMAIL_CLIENT_SECRET") or input("Enter GMAIL_CLIENT_SECRET: ")).strip()
    if not client_id or not client_secret:
        raise SystemExit("Both GMAIL_CLIENT_ID and GMAIL_CLIENT_SECRET are required.")

    auth_params = {
        "client_id": client_id,
        "redirect_uri": REDIRECT_URI,
        "response_type": "code",
        "scope": SCOPE,
        "access_type": "offline",
        "prompt": "consent",
    }
    auth_url = "https://accounts.google.com/o/oauth2/v2/auth?" + urllib.parse.urlencode(auth_params)

    result = {}

    class Handler(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            parsed = urllib.parse.urlparse(self.path)
            if parsed.path != "/callback":
                self.send_response(404)
                self.end_headers()
                return
            qs = urllib.parse.parse_qs(parsed.query)
            if "error" in qs:
                result["error"] = qs["error"][0]
            elif "code" in qs:
                result["code"] = qs["code"][0]
            self.send_response(200)
            self.send_header("Content-Type", "text/html")
            self.end_headers()
            self.wfile.write(b"<h2>Done! You can close this tab and return to your terminal.</h2>")

        def log_message(self, format, *args):
            pass

    server = http.server.HTTPServer(("localhost", 8765), Handler)
    print("\nOpening browser for Google sign-in...")
    print("If it does not open automatically, visit:\n", auth_url, "\n")
    webbrowser.open(auth_url)
    server.handle_request()

    if "error" in result:
        raise SystemExit(f"Google OAuth error: {result['error']}")
    code = result.get("code")
    if not code:
        raise SystemExit("No authorization code received.")

    r = requests.post(
        "https://oauth2.googleapis.com/token",
        data={
            "client_id": client_id,
            "client_secret": client_secret,
            "code": code,
            "grant_type": "authorization_code",
            "redirect_uri": REDIRECT_URI,
        },
        timeout=30,
    )
    if r.status_code >= 300:
        raise SystemExit(f"Token exchange failed ({r.status_code}): {r.text}")

    data = r.json()
    refresh_token = data.get("refresh_token")
    if not refresh_token:
        raise SystemExit(f"No refresh_token returned. Response: {data}")

    print("\n=== Paste these into Render -> Environment ===")
    print("EMAIL_PROVIDER=gmail")
    print(f"GMAIL_CLIENT_ID={client_id}")
    print(f"GMAIL_CLIENT_SECRET={client_secret}")
    print(f"GMAIL_REFRESH_TOKEN={refresh_token}")
    print("GMAIL_SENDER_EMAIL=your-gmail@gmail.com")
    print("GMAIL_SENDER_NAME=Fleet Reports")


if __name__ == "__main__":
    main()
