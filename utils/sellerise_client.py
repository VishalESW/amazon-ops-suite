"""Sellerise MCP client (https://mcp.sellerise.com) with OAuth 2.1.

Sellerise's MCP is an OAuth-protected resource (scope mcp.read). Its auth server
(https://sellerise.com) supports dynamic client registration, PKCE (S256) and
public clients (no secret), so the app needs no pre-issued credentials: the user
clicks "Connect Sellerise", logs in once, and we keep an encrypted refresh token.

One Sellerise login covers every account linked inside Sellerise, so tokens are
stored globally (settings scope "sellerise").
"""

import base64
import hashlib
import json
import secrets
import threading
import time
from urllib.parse import urlencode

import requests

import db
from config import cfg
from utils.crypto import encrypt, decrypt

MCP_URL = "https://mcp.sellerise.com"
AUTH_BASE = "https://sellerise.com"
SCOPE = "mcp.read"
_S = "sellerise"


class SelleriseError(Exception):
    pass


def redirect_uri():
    return f"{cfg.APP_BASE_URL}/report/sellerise/callback"


# ------------------------------------------------------------------ OAuth ---

def _client_id():
    """Dynamically registered client id; re-registers if the redirect URI changed
    (e.g. local dev vs the deployed APP_BASE_URL)."""
    cid = db.get_setting(_S, "client_id")
    if cid and db.get_setting(_S, "client_redirect") == redirect_uri():
        return cid
    resp = requests.post(f"{AUTH_BASE}/oauth/register", json={
        "client_name": "Amazon Ops",
        "redirect_uris": [redirect_uri()],
        "grant_types": ["authorization_code", "refresh_token"],
        "response_types": ["code"],
        "token_endpoint_auth_method": "none",
        "scope": SCOPE,
    }, timeout=30)
    if resp.status_code >= 400:
        raise SelleriseError(f"Client registration failed: {resp.status_code} {resp.text[:300]}")
    cid = resp.json().get("client_id")
    if not cid:
        raise SelleriseError(f"Client registration returned no client_id: {resp.text[:300]}")
    db.set_setting(_S, "client_id", cid)
    db.set_setting(_S, "client_redirect", redirect_uri())
    return cid


def authorize_url(session):
    """Build the consent URL; stashes the PKCE verifier + state in the Flask session."""
    verifier = secrets.token_urlsafe(64)
    challenge = base64.urlsafe_b64encode(
        hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
    state = secrets.token_urlsafe(24)
    session["sellerise_verifier"], session["sellerise_state"] = verifier, state
    q = urlencode({
        "response_type": "code", "client_id": _client_id(), "redirect_uri": redirect_uri(),
        "scope": SCOPE, "state": state, "code_challenge": challenge,
        "code_challenge_method": "S256", "resource": MCP_URL,
    })
    return f"{AUTH_BASE}/oauth/authorize?{q}"


def _save_tokens(tok):
    if not tok.get("access_token"):
        raise SelleriseError(f"Token response had no access_token: {str(tok)[:200]}")
    db.set_setting(_S, "access_token", encrypt(tok["access_token"]))
    if tok.get("refresh_token"):
        db.set_setting(_S, "refresh_token", encrypt(tok["refresh_token"]))
    db.set_setting(_S, "expires_at", time.time() + int(tok.get("expires_in") or 3600) - 60)


def _token_request(data):
    resp = requests.post(f"{AUTH_BASE}/oauth/token", data=data, timeout=30,
                         headers={"Accept": "application/json"})
    if resp.status_code >= 400:
        raise SelleriseError(f"Token request failed: {resp.status_code} {resp.text[:300]}")
    return resp.json()


def exchange_code(code, verifier):
    _save_tokens(_token_request({
        "grant_type": "authorization_code", "code": code, "redirect_uri": redirect_uri(),
        "client_id": _client_id(), "code_verifier": verifier, "resource": MCP_URL,
    }))


def _access_token():
    tok = decrypt(db.get_setting(_S, "access_token") or "")
    if tok and time.time() < float(db.get_setting(_S, "expires_at") or 0):
        return tok
    rt = decrypt(db.get_setting(_S, "refresh_token") or "")
    if not rt:
        raise SelleriseError("Sellerise is not connected — click Connect Sellerise.")
    _save_tokens(_token_request({
        "grant_type": "refresh_token", "refresh_token": rt,
        "client_id": _client_id(), "resource": MCP_URL,
    }))
    return decrypt(db.get_setting(_S, "access_token") or "")


def is_connected():
    return bool(decrypt(db.get_setting(_S, "refresh_token") or "")
                or decrypt(db.get_setting(_S, "access_token") or ""))


def disconnect():
    for k in ("access_token", "refresh_token", "expires_at"):
        db.set_setting(_S, k, "")


# -------------------------------------------------------------------- MCP ---

class SelleriseClient:
    """JSON-RPC over Streamable HTTP, Bearer-authenticated."""

    def __init__(self):
        self._id = 0
        self._session = None       # Mcp-Session-Id, if the server issues one
        self._initialized = False
        self._lock = threading.Lock()

    def _post(self, method, params=None, notification=False, retried=False):
        payload = {"jsonrpc": "2.0", "method": method}
        if not notification:
            self._id += 1
            payload["id"] = self._id
        if params is not None:
            payload["params"] = params
        headers = {"Authorization": f"Bearer {_access_token()}",
                   "Content-Type": "application/json",
                   "Accept": "application/json, text/event-stream"}
        if self._session:
            headers["Mcp-Session-Id"] = self._session
        resp = requests.post(MCP_URL, headers=headers, data=json.dumps(payload), timeout=120)
        if resp.status_code == 401 and not retried:
            db.set_setting(_S, "expires_at", 0)           # force a refresh, retry once
            return self._post(method, params, notification, retried=True)
        if resp.headers.get("Mcp-Session-Id"):
            self._session = resp.headers["Mcp-Session-Id"]
        if notification:
            return None
        if resp.status_code >= 400:
            raise SelleriseError(f"{method} HTTP {resp.status_code}: {resp.text[:300]}")
        if "text/event-stream" in resp.headers.get("Content-Type", ""):
            for line in reversed(resp.text.splitlines()):
                if line.startswith("data:"):
                    try:
                        return json.loads(line[5:].strip())
                    except ValueError:
                        continue
            raise SelleriseError(f"Unparseable SSE body: {resp.text[:300]}")
        return resp.json()

    def _ensure_init(self):
        with self._lock:
            if self._initialized:
                return
            self._post("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                                      "clientInfo": {"name": "amazon-ops", "version": "1.0"}})
            self._post("notifications/initialized", notification=True)
            self._initialized = True

    def list_tools(self):
        self._ensure_init()
        res = self._post("tools/list", {})
        if "error" in res:
            raise SelleriseError(f"tools/list: {res['error']}")
        return (res.get("result") or {}).get("tools", [])

    def call_tool(self, name, arguments=None):
        """Returns (text, parsed) — parsed is the JSON payload when the tool returns
        JSON text or structuredContent, else None."""
        self._ensure_init()
        res = self._post("tools/call", {"name": name, "arguments": arguments or {}})
        if "error" in res:
            raise SelleriseError(f"{name}: {res['error']}")
        r = res.get("result") or {}
        text = "\n".join(c.get("text", "") for c in r.get("content", []) if c.get("type") == "text")
        if r.get("isError"):
            raise SelleriseError(f"{name}: {text[:300]}")
        parsed = r.get("structuredContent")
        if parsed is None:
            try:
                parsed = json.loads(text)
            except ValueError:
                parsed = None
        return text, parsed
