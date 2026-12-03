"""Settings for the hosted app, read from environment variables. See docs/HOSTED.md for each one."""

from __future__ import annotations

import os
import secrets
from dataclasses import dataclass, field

# Tier limits. None means unlimited. Prices live in Stripe, not here.
PLANS: dict[str, dict] = {
    "free": {"name": "Free", "runs_per_month": 3, "seats": 1, "saved_mappings": False},
    "pro": {"name": "Pro", "runs_per_month": None, "seats": 1, "saved_mappings": True},
    "team": {"name": "Team", "runs_per_month": None, "seats": 5, "saved_mappings": True},
}

# Until Gate 4 is approved, only Stripe test keys are allowed. A live key stops the app from starting.
LIVE_STRIPE_UNLOCK = "gate-4-approved"


class ConfigError(RuntimeError):
    pass


def _bool(v: str | None, default: bool = False) -> bool:
    if v is None or v == "":
        return default
    return v.strip().lower() in ("1", "true", "yes", "on")


@dataclass
class Settings:
    database_url: str = "sqlite:///./oyu-hosted-dev.db"
    secret_key: str = ""
    base_url: str = "http://127.0.0.1:8000"
    production: bool = False
    signups_open: bool = False          # False = new sign-ups join the waitlist until approved
    allowlist: set[str] = field(default_factory=set)  # emails that skip the waitlist
    mail_backend: str = "console"       # console | resend | memory (tests)
    mail_from: str = ""
    resend_api_key: str = ""
    stripe_secret_key: str = ""
    stripe_webhook_secret: str = ""
    stripe_price_pro: str = ""
    stripe_price_team: str = ""
    allow_live_stripe: str = ""
    free_runs_per_month: int = 3

    @classmethod
    def from_env(cls) -> "Settings":
        e = os.environ.get
        s = cls(
            database_url=e("OYU_DATABASE_URL") or e("DATABASE_URL") or cls.database_url,
            secret_key=e("OYU_SECRET_KEY", ""),
            base_url=(e("OYU_BASE_URL") or cls.base_url).rstrip("/"),
            production=_bool(e("OYU_PRODUCTION")),
            signups_open=_bool(e("OYU_SIGNUPS_OPEN")),
            allowlist={x.strip().lower() for x in e("OYU_ALLOWLIST", "").split(",") if x.strip()},
            mail_backend=e("OYU_MAIL_BACKEND", "console"),
            mail_from=e("OYU_MAIL_FROM", ""),
            resend_api_key=e("RESEND_API_KEY", ""),
            stripe_secret_key=e("STRIPE_SECRET_KEY", ""),
            stripe_webhook_secret=e("STRIPE_WEBHOOK_SECRET", ""),
            stripe_price_pro=e("STRIPE_PRICE_PRO", ""),
            stripe_price_team=e("STRIPE_PRICE_TEAM", ""),
            allow_live_stripe=e("OYU_ALLOW_LIVE_STRIPE", ""),
            free_runs_per_month=int(e("OYU_FREE_RUNS_PER_MONTH", "3")),
        )
        return s.checked()

    def checked(self) -> "Settings":
        """Refuse unsafe combinations instead of running with them."""
        key = self.stripe_secret_key
        if key and not key.startswith(("sk_test_", "rk_test_")) and self.allow_live_stripe != LIVE_STRIPE_UNLOCK:
            raise ConfigError("Only Stripe TEST keys (sk_test_...) are allowed until Gate 4 is approved.")
        if self.database_url.startswith("postgres://"):  # Railway style; SQLAlchemy wants postgresql+psycopg://
            self.database_url = "postgresql+psycopg://" + self.database_url[len("postgres://"):]
        elif self.database_url.startswith("postgresql://"):
            self.database_url = "postgresql+psycopg://" + self.database_url[len("postgresql://"):]
        if self.production:
            if len(self.secret_key) < 32:
                raise ConfigError("OYU_SECRET_KEY must be set to a random value of 32+ characters in production.")
            if self.mail_backend not in ("resend",):
                raise ConfigError("In production, OYU_MAIL_BACKEND must be 'resend' (console mail would put log-in links in the logs).")
            if not self.base_url.startswith("https://"):
                raise ConfigError("OYU_BASE_URL must be https:// in production.")
            if self.database_url.startswith("sqlite"):
                raise ConfigError("Use Postgres (DATABASE_URL) in production, not SQLite.")
        if not self.secret_key:
            self.secret_key = secrets.token_urlsafe(32)  # dev only: sessions reset on restart
        PLANS["free"]["runs_per_month"] = self.free_runs_per_month
        return self

    def plan_limit(self, plan: str) -> int | None:
        return PLANS.get(plan, PLANS["free"])["runs_per_month"]

    @property
    def stripe_live(self) -> bool:
        return self.stripe_secret_key.startswith(("sk_live_", "rk_live_"))

    @property
    def billing_ready(self) -> bool:
        return bool(self.stripe_secret_key and self.stripe_price_pro and self.stripe_price_team)
