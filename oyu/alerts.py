"""Email alerts for a team: "Avery mentioned you on Wrenfield Commons". Off unless the server has email set up.

Self-host only. Set these on the computer or server running the app (your firm's own mail server, Microsoft 365,
Google Workspace or any SMTP service):

    OYU_SMTP_HOST      e.g. smtp.office365.com           (no host = no email; the in-app inbox still works)
    OYU_SMTP_PORT      587 (default; STARTTLS) or 465 (SSL)
    OYU_SMTP_USER      the mailbox that sends
    OYU_SMTP_PASSWORD  its password or app password
    OYU_SMTP_FROM      the From address (default: OYU_SMTP_USER)
    OYU_PUBLIC_URL     the address people open, so the email can link back (e.g. https://deals.yourfirm.com)

An alert goes only to a team member with an email on the Team page, never to the person who wrote the comment. It
holds who, which deal, the comment and a link; no numbers from the deal. Sending runs in the background, so a slow
mail server never slows the page; a failure is logged by its type only (never the address or text).
"""

from __future__ import annotations

import logging
import os
import smtplib
import ssl
import threading
from email.message import EmailMessage

log = logging.getLogger("oyu.alerts")
_SENT: list[EmailMessage] | None = None  # tests set a list here to catch messages instead of sending


def configured() -> bool:
    return bool(os.environ.get("OYU_SMTP_HOST", "").strip())


def public_url() -> str:
    return os.environ.get("OYU_PUBLIC_URL", "").strip().rstrip("/")


def _message(to: str, subject: str, text: str) -> EmailMessage:
    m = EmailMessage()
    m["From"] = os.environ.get("OYU_SMTP_FROM") or os.environ.get("OYU_SMTP_USER", "")
    m["To"] = to
    m["Subject"] = subject
    m.set_content(text)
    return m


def _send(msg: EmailMessage) -> None:
    if _SENT is not None:
        _SENT.append(msg)
        return
    host = os.environ["OYU_SMTP_HOST"].strip()
    port = int(os.environ.get("OYU_SMTP_PORT", "587"))
    user, pw = os.environ.get("OYU_SMTP_USER", ""), os.environ.get("OYU_SMTP_PASSWORD", "")
    ctx = ssl.create_default_context()
    try:
        if port == 465:
            with smtplib.SMTP_SSL(host, port, context=ctx, timeout=20) as s:
                if user:
                    s.login(user, pw)
                s.send_message(msg)
        else:
            with smtplib.SMTP(host, port, timeout=20) as s:
                s.starttls(context=ctx)
                if user:
                    s.login(user, pw)
                s.send_message(msg)
    except Exception as e:  # noqa: BLE001  a lost email must never break the app
        log.warning("Email alert not sent (%s)", type(e).__name__)


def alert(entry: dict, members: list[dict], wait: bool = False) -> int:
    """Email each person a history line is for (entry["notify"]). Returns how many emails were queued."""
    if not configured() or not entry.get("notify"):
        return 0
    by_id = {m["id"]: m for m in members}
    who, deal = entry.get("who") or "Someone", entry.get("deal_name") or "a deal"
    link = public_url()
    msgs = []
    for mid in entry["notify"]:
        m = by_id.get(mid)
        if not m or not (m.get("email") or "").strip():
            continue
        if entry.get("what") == "comment":
            subject = f"{who} mentioned you on {deal}"
            body = f'{who} mentioned you in a comment on {deal}:\n\n"{entry.get("text", "")}"\n'
        else:
            subject = f"{who} made you the lead on {deal}"
            body = f"{who} made you the lead on {deal}.\n"
        if link:
            body += f"\nOpen your team's deals: {link}/deals\n"
        body += "\nSent by Own Your Underwriting for your team. Your firm's admin can turn these emails off.\n"
        msgs.append(_message(m["email"].strip(), subject, body))
    if not msgs:
        return 0

    def run():
        for msg in msgs:
            _send(msg)

    if wait or _SENT is not None:
        run()
    else:
        threading.Thread(target=run, daemon=True).start()
    return len(msgs)
