"""Sends the log-in link. Backends: console (local dev), resend (production), memory (tests).
The email holds the link and nothing else about the user."""

from __future__ import annotations

import json
import logging
import urllib.request

from .config import Settings

log = logging.getLogger("oyu.hosted.mail")


class Mailer:
    def __init__(self, settings: Settings):
        self.s = settings
        self.sent: list[dict] = []  # memory backend only

    def send_login_link(self, to: str, link: str) -> None:
        subject = "Your Own Your Underwriting log-in link"
        text = (f"Here's your log-in link. It works once and expires in 15 minutes:\n\n{link}\n\n"
                "If you didn't ask for it, ignore this email.")
        backend = self.s.mail_backend
        if backend == "memory":
            self.sent.append({"to": to, "subject": subject, "text": text, "link": link})
        elif backend == "console":
            # Local development only; config refuses this backend in production.
            log.warning("DEV log-in link for a user: %s", link)
            print(f"[oyu dev mail] log-in link: {link}", flush=True)
        elif backend == "resend":
            body = json.dumps({"from": self.s.mail_from, "to": [to], "subject": subject, "text": text}).encode()
            req = urllib.request.Request("https://api.resend.com/emails", data=body, method="POST", headers={
                "Authorization": f"Bearer {self.s.resend_api_key}", "Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=10) as r:  # noqa: S310 (fixed https URL)
                r.read()
        else:
            raise ValueError(f"Unknown mail backend '{backend}'.")
