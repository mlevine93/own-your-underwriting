"""Small signed tokens (HMAC-SHA256) for log-in links, session cookies and run tickets.

Nothing secret goes inside a token; the signature only proves the server issued it and it hasn't
been changed or expired.
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import json
import time


def _b64(b: bytes) -> str:
    return base64.urlsafe_b64encode(b).rstrip(b"=").decode()


def _unb64(s: str) -> bytes:
    return base64.urlsafe_b64decode(s + "=" * (-len(s) % 4))


def sign(secret: str, purpose: str, data: dict, ttl_seconds: int, now: float | None = None) -> str:
    body = dict(data, p=purpose, x=int((now or time.time()) + ttl_seconds))
    raw = _b64(json.dumps(body, separators=(",", ":"), sort_keys=True).encode())
    mac = hmac.new(secret.encode(), f"{purpose}.{raw}".encode(), hashlib.sha256).digest()
    return f"{raw}.{_b64(mac)}"


def verify(secret: str, purpose: str, token: str | None, now: float | None = None) -> dict | None:
    """The token's data if it is genuine, for this purpose and not expired; otherwise None."""
    if not token or token.count(".") != 1:
        return None
    raw, mac = token.split(".")
    want = hmac.new(secret.encode(), f"{purpose}.{raw}".encode(), hashlib.sha256).digest()
    try:
        if not hmac.compare_digest(want, _unb64(mac)):
            return None
        body = json.loads(_unb64(raw))
    except (ValueError, json.JSONDecodeError):
        return None
    if body.get("p") != purpose or body.get("x", 0) < (now or time.time()):
        return None
    return body


def files_fingerprint(*files: tuple[bytes, str] | None) -> str:
    """A one-way fingerprint of the uploaded bytes, so a run ticket only covers the same files.
    It goes into the ticket the browser holds; the server never stores it."""
    h = hashlib.sha256()
    for f in files:
        h.update(b"\x00" if f is None else hashlib.sha256(f[0]).digest())
    return h.hexdigest()[:32]
