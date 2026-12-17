"""Sign in with Google or Microsoft (OpenID Connect), for a team on a self-host server. Off unless set up.

Nobody joins by signing in: the owner adds each person on the Team page with their work email, and Google or
Microsoft only proves that the person at the browser owns that email. Then they get the same session a sign-in
link gives. One-time links keep working alongside.

Set on the server (steps in docs/TEAMS.md):

    OYU_PUBLIC_URL              the HTTPS address people open, e.g. https://deals.yourfirm.com
    OYU_GOOGLE_CLIENT_ID        from Google Cloud console > APIs & Services > Credentials > OAuth client (Web)
    OYU_GOOGLE_CLIENT_SECRET
    OYU_GOOGLE_DOMAIN           optional: only accounts in this Google Workspace domain (e.g. yourfirm.com)
    OYU_MICROSOFT_CLIENT_ID     from Microsoft Entra admin center > App registrations
    OYU_MICROSOFT_CLIENT_SECRET
    OYU_MICROSOFT_TENANT        your firm's tenant ID (required; "common" is refused, see below)

Checks on every sign-in: the state and nonce we sent come back (signed cookie, 10 minutes), PKCE, the ID token's
audience is our client ID, its issuer is Google / your tenant, it hasn't expired, and the email is verified (Google)
or comes from your own tenant (Microsoft). The ID token comes straight from the provider's token endpoint over TLS,
which OpenID Connect Core 3.1.3.7 allows in place of checking its signature. Microsoft is tenant-only because a
"common" sign-in would accept an email typed by any outside tenant's admin.

No web framework here. The only network calls are the token request (and nothing else) to Google or Microsoft.
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import time
import urllib.parse
import urllib.request

STATE_SECONDS = 600
COOKIE = "oyu_sso"

PROVIDERS = {
    "google": {
        "name": "Google",
        "auth": "https://accounts.google.com/o/oauth2/v2/auth",
        "token": "https://oauth2.googleapis.com/token",
        "issuers": {"https://accounts.google.com", "accounts.google.com"},
    },
    "microsoft": {
        "name": "Microsoft",
        "auth": "https://login.microsoftonline.com/{tenant}/oauth2/v2.0/authorize",
        "token": "https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
        "issuers": {"https://login.microsoftonline.com/{tenant}/v2.0"},
    },
}
_GUID = re.compile(r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$")


class SSOError(ValueError):
    """Sign-in didn't work. The message says why, in plain words (never a token)."""


def _env(k: str) -> str:
    return os.environ.get(k, "").strip()


def public_url() -> str:
    return _env("OYU_PUBLIC_URL").rstrip("/")


def enabled() -> list[str]:
    """Providers that are set up, in the order the sign-in page shows them."""
    out = []
    if _env("OYU_GOOGLE_CLIENT_ID") and _env("OYU_GOOGLE_CLIENT_SECRET") and public_url():
        out.append("google")
    t = _env("OYU_MICROSOFT_TENANT").lower()
    if _env("OYU_MICROSOFT_CLIENT_ID") and _env("OYU_MICROSOFT_CLIENT_SECRET") and public_url() and _GUID.match(t):
        out.append("microsoft")
    return out


def _cfg(provider: str) -> dict:
    if provider not in enabled():
        raise SSOError("That sign-in isn't set up on this server.")
    p = dict(PROVIDERS[provider])
    if provider == "google":
        p.update(client_id=_env("OYU_GOOGLE_CLIENT_ID"), secret=_env("OYU_GOOGLE_CLIENT_SECRET"))
    else:
        t = _env("OYU_MICROSOFT_TENANT").lower()
        p.update(client_id=_env("OYU_MICROSOFT_CLIENT_ID"), secret=_env("OYU_MICROSOFT_CLIENT_SECRET"), tenant=t,
                 auth=p["auth"].format(tenant=t), token=p["token"].format(tenant=t),
                 issuers={i.format(tenant=t) for i in p["issuers"]})
    p["redirect"] = f"{public_url()}/auth/{provider}/callback"
    return p


def _b64(b: bytes) -> str:
    return base64.urlsafe_b64encode(b).rstrip(b"=").decode()


def _unb64(s: str) -> bytes:
    return base64.urlsafe_b64decode(s + "=" * (-len(s) % 4))


def _sign(key: bytes, payload: dict) -> str:
    body = _b64(json.dumps(payload, separators=(",", ":")).encode())
    return body + "." + _b64(hmac.new(key, body.encode(), hashlib.sha256).digest())


def _unsign(key: bytes, value: str) -> dict:
    try:
        body, sig = value.split(".", 1)
        good = _b64(hmac.new(key, body.encode(), hashlib.sha256).digest())
        if not hmac.compare_digest(sig, good):
            raise ValueError
        return json.loads(_unb64(body))
    except (ValueError, json.JSONDecodeError):
        raise SSOError("That sign-in attempt can't be checked. Start again from the sign-in page.") from None


def start(provider: str, key: bytes) -> tuple[str, str]:
    """(URL to send the browser to, value for the short-lived signed cookie)."""
    p = _cfg(provider)
    state, nonce, verifier = secrets.token_urlsafe(24), secrets.token_urlsafe(24), secrets.token_urlsafe(48)
    challenge = _b64(hashlib.sha256(verifier.encode()).digest())
    q = {"client_id": p["client_id"], "response_type": "code", "redirect_uri": p["redirect"],
         "scope": "openid email profile", "state": state, "nonce": nonce,
         "code_challenge": challenge, "code_challenge_method": "S256", "prompt": "select_account"}
    if provider == "google" and _env("OYU_GOOGLE_DOMAIN"):
        q["hd"] = _env("OYU_GOOGLE_DOMAIN")
    cookie = _sign(key, {"p": provider, "s": state, "n": nonce, "v": verifier, "t": int(time.time())})
    return p["auth"] + "?" + urllib.parse.urlencode(q), cookie


def _post_form(url: str, data: dict) -> dict:
    """POST to the provider's token endpoint. Tests replace this."""
    req = urllib.request.Request(url, data=urllib.parse.urlencode(data).encode(), method="POST",
                                 headers={"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=15) as r:  # noqa: S310 (fixed https URLs above)
            return json.loads(r.read())
    except Exception as e:  # noqa: BLE001
        raise SSOError(f"Couldn't reach the sign-in service ({type(e).__name__}). Try again.") from None


def finish(provider: str, key: bytes, cookie: str | None, state: str, code: str, now: float | None = None) -> str:
    """Check everything and return the signed-in email (lowercase). Raises SSOError with a plain reason."""
    if not cookie:
        raise SSOError("That sign-in attempt has expired. Start again from the sign-in page.")
    saved = _unsign(key, cookie)
    now = time.time() if now is None else now
    if saved.get("p") != provider or not hmac.compare_digest(str(saved.get("s", "")), state or ""):
        raise SSOError("That sign-in attempt doesn't match this browser. Start again from the sign-in page.")
    if now - int(saved.get("t", 0)) > STATE_SECONDS:
        raise SSOError("That sign-in attempt has expired. Start again from the sign-in page.")
    if not code:
        raise SSOError("Sign-in was cancelled.")
    p = _cfg(provider)
    tok = _post_form(p["token"], {"grant_type": "authorization_code", "code": code, "redirect_uri": p["redirect"],
                                  "client_id": p["client_id"], "client_secret": p["secret"], "code_verifier": saved["v"]})
    idt = tok.get("id_token") if isinstance(tok, dict) else None
    if not idt or idt.count(".") != 2:
        raise SSOError(f"{p['name']} didn't send back who you are. Try again.")
    try:
        claims = json.loads(_unb64(idt.split(".")[1]))
    except (ValueError, json.JSONDecodeError):
        raise SSOError(f"{p['name']}'s answer can't be read. Try again.") from None
    aud = claims.get("aud")
    if (aud if isinstance(aud, str) else (aud or [None])[0] if isinstance(aud, list) and len(aud) == 1 else None) != p["client_id"]:
        raise SSOError("That sign-in was for a different app.")
    if claims.get("iss") not in p["issuers"]:
        raise SSOError("That sign-in came from an account outside your firm.")
    if not isinstance(claims.get("exp"), (int, float)) or claims["exp"] < now:
        raise SSOError("That sign-in has expired. Try again.")
    if not hmac.compare_digest(str(claims.get("nonce", "")), str(saved.get("n", ""))):
        raise SSOError("That sign-in attempt doesn't match this browser. Start again from the sign-in page.")
    if provider == "google":
        if claims.get("email_verified") is not True:
            raise SSOError("Google hasn't verified that email address.")
        dom = _env("OYU_GOOGLE_DOMAIN").lower()
        if dom and str(claims.get("hd", "")).lower() != dom:
            raise SSOError(f"Sign in with your {dom} account.")
        email = claims.get("email", "")
    else:
        if str(claims.get("tid", "")).lower() != p["tenant"]:
            raise SSOError("That sign-in came from an account outside your firm.")
        email = claims.get("email") or claims.get("preferred_username") or ""
    email = str(email).strip().lower()
    if "@" not in email:
        raise SSOError(f"{p['name']} didn't share an email address.")
    return email
