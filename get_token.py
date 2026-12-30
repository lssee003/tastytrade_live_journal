#!/usr/bin/env python3
"""One-time OAuth2 helper to obtain a refresh_token from tastytrade.

Opens your browser to log in, catches the redirect, exchanges the code
for tokens, and saves the refresh_token to config/config.json.
"""

import json
import secrets
import sys
import webbrowser
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlencode, urlparse, parse_qs

import requests

from app.core.settings import CONFIG_FILE

AUTH_URL = "https://my.tastytrade.com/auth.html"
TOKEN_URL = "https://api.tastyworks.com/oauth/token"


def load_config():
    with open(CONFIG_FILE) as f:
        return json.load(f)


def save_config(config):
    with open(CONFIG_FILE, "w") as f:
        json.dump(config, f, indent=2)
        f.write("\n")


def main():
    if not CONFIG_FILE.exists():
        sys.exit("No config yet. Run: cp config/config.example.json config/config.json")
    config = load_config()
    client_id = config.get("client_id")
    client_secret = config.get("client_secret")
    if any(not v or v.startswith("YOUR_") for v in (client_id, client_secret)):
        sys.exit("Fill in client_id and client_secret in config/config.json first")
    redirect_uri = "http://localhost:8000/"

    state = secrets.token_urlsafe(32)

    auth_params = urlencode({
        "response_type": "code",
        "client_id": client_id,
        "redirect_uri": redirect_uri,
        "scope": "read openid",
        "state": state,
    })
    full_url = f"{AUTH_URL}?{auth_params}"

    # Will store the authorization code captured by the server
    captured = {}

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            qs = parse_qs(urlparse(self.path).query)
            code = qs.get("code", [None])[0]
            returned_state = qs.get("state", [None])[0]

            if returned_state != state:
                self.send_response(400)
                self.end_headers()
                self.wfile.write(b"State mismatch - possible CSRF. Try again.")
                return

            if code:
                captured["code"] = code
                self.send_response(200)
                self.send_header("Content-Type", "text/html")
                self.end_headers()
                self.wfile.write(
                    b"<html><body style='font-family:monospace;background:#1B1B1E;color:#4EC9B0;"
                    b"display:flex;justify-content:center;align-items:center;height:100vh'>"
                    b"<h1>Authorization successful! You can close this tab.</h1>"
                    b"</body></html>"
                )
            else:
                self.send_response(400)
                self.end_headers()
                self.wfile.write(b"No authorization code received.")

        def log_message(self, format, *args):
            pass  # Silence request logs

    server = HTTPServer(("localhost", 8000), Handler)

    print("Opening browser for tastytrade login...")
    print(f"  URL: {full_url}\n")
    webbrowser.open(full_url)
    print("Waiting for redirect on http://localhost:8000/ ...")

    # Handle exactly one request (the redirect)
    server.handle_request()
    server.server_close()

    if "code" not in captured:
        print("ERROR: No authorization code received.", file=sys.stderr)
        sys.exit(1)

    print(f"Authorization code received. Exchanging for tokens...")

    # Exchange code for tokens
    resp = requests.post(TOKEN_URL, data={
        "grant_type": "authorization_code",
        "client_id": client_id,
        "client_secret": client_secret,
        "code": captured["code"],
        "redirect_uri": redirect_uri,
    }, headers={"Accept": "application/json"})

    if resp.status_code != 200:
        print(f"ERROR: Token exchange failed ({resp.status_code})", file=sys.stderr)
        print(resp.text, file=sys.stderr)
        sys.exit(1)

    tokens = resp.json()
    refresh_token = tokens.get("refresh_token")
    if not refresh_token:
        print("ERROR: No refresh_token in response", file=sys.stderr)
        print(json.dumps(tokens, indent=2), file=sys.stderr)
        sys.exit(1)

    # Save to config
    config["refresh_token"] = refresh_token
    save_config(config)

    print(f"\nRefresh token saved to {CONFIG_FILE}")
    print("You can now run:  python main.py")


if __name__ == "__main__":
    main()
