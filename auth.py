"""
Sample delegated OAuth 2.0 authorization code flow for Microsoft Graph (for Teams bot delegated access)
- Uses MSAL for Python
- Provides /login and /getAToken endpoints for local testing
- You must configure your Azure AD app registration with a redirect URI (e.g. http://localhost:5000/getAToken)
- This is for demonstration; production bots should secure endpoints and manage tokens securely
"""
import os
from flask import Flask, session, redirect, url_for, request
import msal
import requests

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "replace-this-with-a-random-secret")

CLIENT_ID = os.getenv("MICROSOFT_APP_ID")
CLIENT_SECRET = os.getenv("MICROSOFT_APP_PASSWORD")
AUTHORITY = f"https://login.microsoftonline.com/{os.getenv('MICROSOFT_TENANT_ID')}"
REDIRECT_PATH = "/getAToken"
SCOPE = [
    "User.Read",
    "Chat.Read",
    "ChannelMessage.Read.All",
    "OnlineMeetingTranscript.Read.All",
    "Sites.Read.All",
    "Mail.Read",
    "People.Read.All"
]

@app.route("/")
def index():
    if not session.get("user"):
        return redirect(url_for("login"))
    return f"Logged in as: {session['user']['name']}<br><a href='/logout'>Logout</a>"

@app.route("/login")
def login():
    session["flow"] = _build_auth_code_flow()
    return redirect(session["flow"]["auth_uri"])

@app.route(REDIRECT_PATH)
def authorized():
    try:
        cache = _load_cache()
        result = _build_msal_app(cache=cache).acquire_token_by_auth_code_flow(
            session.get("flow", {}), request.args
        )
        if "error" in result:
            return f"Login failure: {result['error']} - {result.get('error_description')}"
        session["user"] = result.get("id_token_claims")
        _save_cache(cache)
        return redirect(url_for("index"))
    except ValueError as e:
        return f"Auth error: {e}"

@app.route("/logout")
def logout():
    session.clear()
    return redirect(
        f"{AUTHORITY}/oauth2/v2.0/logout?post_logout_redirect_uri={url_for('index', _external=True)}"
    )

def _build_msal_app(cache=None):
    return msal.ConfidentialClientApplication(
        CLIENT_ID, authority=AUTHORITY,
        client_credential=CLIENT_SECRET, token_cache=cache
    )

def _build_auth_code_flow():
    return _build_msal_app().initiate_auth_code_flow(
        SCOPE,
        redirect_uri=url_for("authorized", _external=True)
    )

def _load_cache():
    import pickle
    cache = msal.SerializableTokenCache()
    if os.path.exists("token_cache.bin"):
        cache.deserialize(open("token_cache.bin", "rb").read())
    return cache

def _save_cache(cache):
    if cache.has_state_changed:
        with open("token_cache.bin", "wb") as f:
            f.write(cache.serialize())

if __name__ == "__main__":
    app.run(debug=True, port=5000)
