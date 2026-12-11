"""The hosted database: accounts, teams, plan status, monthly run counts, saved team mappings and
anonymous usage stats. It never holds an uploaded file, a workbook, a property name, a tenant or a
dollar amount. (Saved mappings hold a line-item label and a category, nothing else.)

SQLite for local development and tests; Postgres on Railway.
"""

from __future__ import annotations

import secrets
from datetime import date, datetime, timezone

from sqlalchemy import (
    Boolean, Column, DateTime, ForeignKey, Integer, MetaData, PrimaryKeyConstraint, String, Table,
    UniqueConstraint, create_engine, delete, func, insert, select, update,
)
from sqlalchemy.engine import Engine

from ..coa import CATEGORY_NAMES, normalize_label

meta = MetaData()


def _now() -> datetime:
    return datetime.now(timezone.utc)


teams = Table(
    "teams", meta,
    Column("id", Integer, primary_key=True),
    Column("name", String(200), nullable=False),
    Column("plan", String(20), nullable=False, default="free"),
    Column("stripe_customer_id", String(100)),
    Column("stripe_subscription_id", String(100)),
    Column("subscription_status", String(40)),
    Column("created_at", DateTime(timezone=True), default=_now),
)

users = Table(
    "users", meta,
    Column("id", Integer, primary_key=True),
    Column("email", String(320), nullable=False, unique=True),
    Column("name", String(200), nullable=False),
    Column("company", String(200), nullable=False),
    Column("role", String(100), nullable=False),
    Column("heard_about", String(200)),
    Column("team_id", Integer, ForeignKey("teams.id"), nullable=False),
    Column("is_owner", Boolean, nullable=False, default=False),
    Column("status", String(20), nullable=False),  # active | waitlist
    Column("login_nonce", String(40), nullable=False),
    Column("created_at", DateTime(timezone=True), default=_now),
    Column("last_login_at", DateTime(timezone=True)),
)

invites = Table(
    "invites", meta,
    Column("id", Integer, primary_key=True),
    Column("team_id", Integer, ForeignKey("teams.id"), nullable=False),
    Column("email", String(320), nullable=False),
    Column("created_at", DateTime(timezone=True), default=_now),
    UniqueConstraint("team_id", "email"),
)

usage = Table(
    "usage", meta,
    Column("team_id", Integer, ForeignKey("teams.id"), nullable=False),
    Column("month", String(7), nullable=False),  # YYYY-MM
    Column("runs", Integer, nullable=False, default=0),
    PrimaryKeyConstraint("team_id", "month"),
)

team_mappings = Table(
    "team_mappings", meta,
    Column("team_id", Integer, ForeignKey("teams.id"), nullable=False),
    Column("label", String(300), nullable=False),     # normalized line-item label
    Column("category", String(60), nullable=False),
    Column("updated_at", DateTime(timezone=True), default=_now),
    PrimaryKeyConstraint("team_id", "label"),
)

# Anonymous: no user, team, file name, label or amount. Day, not timestamp.
stats = Table(
    "stats", meta,
    Column("id", Integer, primary_key=True),
    Column("day", String(10), nullable=False),
    Column("event", String(30), nullable=False),      # run | unreadable | limit_hit | server_error
    Column("plan", String(20)),
    Column("rent_roll_type", String(10)),             # xlsx | csv | pdf | none
    Column("t12_type", String(10)),
    Column("rent_roll_rows", Integer),
    Column("t12_lines", Integer),
    Column("t12_mapped", Integer),
    Column("t12_flagged", Integer),
    Column("errors", Integer),
    Column("warnings", Integer),
    Column("used_mapping_file", Boolean),
)

stripe_events = Table(
    "stripe_events", meta,
    Column("id", String(100), primary_key=True),
    Column("received_at", DateTime(timezone=True), default=_now),
)


def connect(url: str) -> Engine:
    kw = {"connect_args": {"check_same_thread": False}} if url.startswith("sqlite") else {"pool_pre_ping": True}
    eng = create_engine(url, **kw)
    meta.create_all(eng)
    return eng


def month_key(d: date | None = None) -> str:
    return (d or datetime.now(timezone.utc).date()).strftime("%Y-%m")


class Store:
    """Every database read and write the hosted app does, in one place."""

    def __init__(self, engine: Engine):
        self.e = engine

    # ---- users and teams -------------------------------------------------------------------
    def user_by_email(self, email: str) -> dict | None:
        with self.e.connect() as c:
            r = c.execute(select(users).where(users.c.email == email.strip().lower())).mappings().first()
            return dict(r) if r else None

    def user(self, user_id: int) -> dict | None:
        with self.e.connect() as c:
            r = c.execute(select(users).where(users.c.id == user_id)).mappings().first()
            return dict(r) if r else None

    def team(self, team_id: int) -> dict | None:
        with self.e.connect() as c:
            r = c.execute(select(teams).where(teams.c.id == team_id)).mappings().first()
            return dict(r) if r else None

    def team_by_customer(self, customer_id: str) -> dict | None:
        with self.e.connect() as c:
            r = c.execute(select(teams).where(teams.c.stripe_customer_id == customer_id)).mappings().first()
            return dict(r) if r else None

    def members(self, team_id: int) -> list[dict]:
        with self.e.connect() as c:
            return [dict(r) for r in c.execute(select(users).where(users.c.team_id == team_id).order_by(users.c.id)).mappings()]

    def pending_invites(self, team_id: int) -> list[str]:
        with self.e.connect() as c:
            return [r[0] for r in c.execute(select(invites.c.email).where(invites.c.team_id == team_id).order_by(invites.c.id))]

    def invite_for(self, email: str) -> dict | None:
        with self.e.connect() as c:
            r = c.execute(select(invites).where(invites.c.email == email).order_by(invites.c.id)).mappings().first()
            return dict(r) if r else None

    def create_user(self, *, email: str, name: str, company: str, role: str, heard_about: str | None, status: str) -> dict:
        """New account. Joins the team that invited this email if it has a free seat; otherwise gets its own team."""
        email = email.strip().lower()
        with self.e.begin() as c:
            inv = c.execute(select(invites).where(invites.c.email == email).order_by(invites.c.id)).mappings().first()
            team_id, owner = None, True
            if inv:
                t = c.execute(select(teams).where(teams.c.id == inv["team_id"])).mappings().first()
                seats = _seats(t["plan"]) if t else 0
                n = c.execute(select(func.count()).select_from(users).where(users.c.team_id == inv["team_id"])).scalar_one()
                if t and n < seats:
                    team_id, owner, status = t["id"], False, "active"  # an invite skips the waitlist
                c.execute(delete(invites).where(invites.c.email == email))
            if team_id is None:
                team_id = c.execute(insert(teams).values(name=company or name, plan="free", created_at=_now())).inserted_primary_key[0]
            uid = c.execute(insert(users).values(
                email=email, name=name, company=company, role=role, heard_about=heard_about or None,
                team_id=team_id, is_owner=owner, status=status, login_nonce=secrets.token_urlsafe(16), created_at=_now(),
            )).inserted_primary_key[0]
        return self.user(uid)

    def set_status(self, email: str, status: str) -> bool:
        with self.e.begin() as c:
            return c.execute(update(users).where(users.c.email == email.strip().lower()).values(status=status)).rowcount > 0

    def waitlist(self) -> list[dict]:
        with self.e.connect() as c:
            q = select(users.c.email, users.c.name, users.c.company, users.c.role, users.c.heard_about, users.c.created_at)
            return [dict(r) for r in c.execute(q.where(users.c.status == "waitlist").order_by(users.c.id)).mappings()]

    def rotate_nonce(self, user_id: int) -> None:
        with self.e.begin() as c:
            c.execute(update(users).where(users.c.id == user_id).values(login_nonce=secrets.token_urlsafe(16), last_login_at=_now()))

    def add_invite(self, team_id: int, email: str) -> None:
        email = email.strip().lower()
        with self.e.begin() as c:
            if not c.execute(select(invites.c.id).where(invites.c.team_id == team_id, invites.c.email == email)).first():
                c.execute(insert(invites).values(team_id=team_id, email=email, created_at=_now()))

    def cancel_invite(self, team_id: int, email: str) -> None:
        with self.e.begin() as c:
            c.execute(delete(invites).where(invites.c.team_id == team_id, invites.c.email == email.strip().lower()))

    def move_to_own_team(self, user_id: int) -> None:
        """Remove a member from a team: they keep their account on a new Free team of their own."""
        u = self.user(user_id)
        with self.e.begin() as c:
            tid = c.execute(insert(teams).values(name=u["company"] or u["name"], plan="free", created_at=_now())).inserted_primary_key[0]
            c.execute(update(users).where(users.c.id == user_id).values(team_id=tid, is_owner=True))

    def delete_user(self, user_id: int) -> None:
        """Delete an account. If it was the last member, its team, usage and saved mappings go too."""
        u = self.user(user_id)
        if not u:
            return
        with self.e.begin() as c:
            c.execute(delete(users).where(users.c.id == user_id))
            left = c.execute(select(users.c.id).where(users.c.team_id == u["team_id"]).order_by(users.c.id)).first()
            if left is None:
                for t in (team_mappings, usage, invites):
                    c.execute(delete(t).where(t.c.team_id == u["team_id"]))
                c.execute(delete(teams).where(teams.c.id == u["team_id"]))
            elif u["is_owner"]:
                c.execute(update(users).where(users.c.id == left[0]).values(is_owner=True))

    # ---- billing ---------------------------------------------------------------------------
    def set_billing(self, team_id: int, **values) -> None:
        with self.e.begin() as c:
            c.execute(update(teams).where(teams.c.id == team_id).values(**values))

    def seen_stripe_event(self, event_id: str) -> bool:
        """Record a webhook event id; True if it was already handled (Stripe can send twice)."""
        with self.e.begin() as c:
            if c.execute(select(stripe_events.c.id).where(stripe_events.c.id == event_id)).first():
                return True
            c.execute(insert(stripe_events).values(id=event_id, received_at=_now()))
            return False

    # ---- usage -----------------------------------------------------------------------------
    def runs_this_month(self, team_id: int, month: str | None = None) -> int:
        with self.e.connect() as c:
            r = c.execute(select(usage.c.runs).where(usage.c.team_id == team_id, usage.c.month == (month or month_key()))).first()
            return r[0] if r else 0

    def add_run(self, team_id: int, limit: int | None, month: str | None = None) -> bool:
        """Count one run. With a limit, only if the team is still under it (safe if two runs race)."""
        m = month or month_key()
        with self.e.begin() as c:
            if not c.execute(select(usage.c.runs).where(usage.c.team_id == team_id, usage.c.month == m)).first():
                c.execute(insert(usage).values(team_id=team_id, month=m, runs=0))
            q = update(usage).where(usage.c.team_id == team_id, usage.c.month == m)
            if limit is not None:
                q = q.where(usage.c.runs < limit)
            return c.execute(q.values(runs=usage.c.runs + 1)).rowcount == 1

    # ---- saved mappings --------------------------------------------------------------------
    def saved_lines(self, team_id: int) -> dict[str, str]:
        with self.e.connect() as c:
            rows = c.execute(select(team_mappings.c.label, team_mappings.c.category).where(team_mappings.c.team_id == team_id))
            return {label: cat for label, cat in rows if cat in CATEGORY_NAMES}

    def save_lines(self, team_id: int, lines: dict[str, str]) -> int:
        n = 0
        with self.e.begin() as c:
            for label, cat in lines.items():
                key = normalize_label(label)
                if not key or cat not in CATEGORY_NAMES:
                    continue
                c.execute(delete(team_mappings).where(team_mappings.c.team_id == team_id, team_mappings.c.label == key))
                c.execute(insert(team_mappings).values(team_id=team_id, label=key[:300], category=cat, updated_at=_now()))
                n += 1
        return n

    def delete_line(self, team_id: int, label: str) -> None:
        with self.e.begin() as c:
            c.execute(delete(team_mappings).where(team_mappings.c.team_id == team_id, team_mappings.c.label == label))

    def clear_lines(self, team_id: int) -> None:
        with self.e.begin() as c:
            c.execute(delete(team_mappings).where(team_mappings.c.team_id == team_id))

    # ---- anonymous stats -------------------------------------------------------------------
    def record_stat(self, **values) -> None:
        allowed = {c.name for c in stats.columns} - {"id", "day"}
        bad = set(values) - allowed
        if bad:
            raise ValueError(f"not an anonymous stats field: {sorted(bad)}")
        with self.e.begin() as c:
            c.execute(insert(stats).values(day=date.today().isoformat(), **values))

    def stats_summary(self) -> list[dict]:
        with self.e.connect() as c:
            q = select(stats.c.event, stats.c.plan, func.count().label("n"),
                       func.sum(stats.c.t12_lines).label("t12_lines"), func.sum(stats.c.t12_mapped).label("t12_mapped"),
                       func.sum(stats.c.t12_flagged).label("t12_flagged"), func.sum(stats.c.errors).label("errors"))
            return [dict(r) for r in c.execute(q.group_by(stats.c.event, stats.c.plan).order_by(stats.c.event, stats.c.plan)).mappings()]


def _seats(plan: str) -> int:
    from .config import PLANS
    return PLANS.get(plan, PLANS["free"])["seats"]
