"""Hosted version (v0.3): accounts, limits, saved team mappings, Stripe test-mode billing, anonymous stats.

Expected numbers come from samples/expected.json and the sample files themselves, never from the parser.
"""

from __future__ import annotations

import hashlib
import hmac
import io
import json
import logging
import time
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from sqlalchemy import MetaData, select

from oyu import web as core
from oyu.hosted import tokens
from oyu.hosted.app import create_app
from oyu.hosted.config import LIVE_STRIPE_UNLOCK, ConfigError, Settings

SAMPLES = Path(__file__).resolve().parent.parent / "samples"
EXPECTED = json.loads((SAMPLES / "expected.json").read_text())
RR = ("rent_roll", ("larkspur-flats-rent-roll.xlsx", (SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes()))
T12_CSV = ("t12", ("larkspur-flats-t12.csv", (SAMPLES / "larkspur-flats-t12.csv").read_bytes()))
T12_XLSX = ("t12", ("larkspur-flats-t12.xlsx", (SAMPLES / "larkspur-flats-t12.xlsx").read_bytes()))
WHSEC = "whsec_test_secret"
BASE = "http://testserver"


def make_settings(tmp_path, **kw) -> Settings:
    d = dict(database_url=f"sqlite:///{tmp_path}/hosted.db", secret_key="t" * 40, base_url=BASE, mail_backend="memory",
             signups_open=True, stripe_secret_key="sk_test_fake", stripe_webhook_secret=WHSEC,
             stripe_price_pro="price_pro_test", stripe_price_team="price_team_test")
    d.update(kw)
    return Settings(**d).checked()


@pytest.fixture
def app(tmp_path):
    return create_app(make_settings(tmp_path))


def client(app) -> TestClient:
    return TestClient(app, base_url=BASE)


def signup(app, email="analyst@example.com", **kw) -> TestClient:
    """Sign up, click the emailed link, and return a logged-in client."""
    c = client(app)
    form = {"name": "Pat Analyst", "email": email, "company": "Example Capital", "role": "Analyst", **kw}
    r = c.post("/signup", data=form)
    assert r.status_code == 200
    return login_from_last_email(app, c, email)


def login_from_last_email(app, c, email):
    link = [m for m in app.state.mailer.sent if m["to"] == email][-1]["link"]
    token = link.split("token=")[1]
    assert c.get(f"/auth?token={token}").status_code == 200  # opening the link alone doesn't log in
    r = c.post("/auth", data={"token": token}, follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"] == "/app"
    return c


def run(c, *files, ticket=None, path="/api/review", **form):
    data = dict(form)
    if ticket:
        data["run_ticket"] = ticket
    return c.post(path, files=list(files), data=data)


def db_dump(app) -> str:
    """Every value in every table, as one string."""
    eng = app.state.store.e
    md = MetaData()
    md.reflect(eng)
    out = []
    with eng.connect() as conn:
        for t in md.sorted_tables:
            for row in conn.execute(select(t)):
                out.append(" ".join(str(v) for v in row))
    return "\n".join(out)


# ---- accounts ---------------------------------------------------------------------------------

def test_signup_collects_name_email_company_role_and_logs_in(app):
    c = signup(app, heard_about="a friend")
    u = app.state.store.user_by_email("analyst@example.com")
    assert (u["name"], u["company"], u["role"], u["heard_about"], u["status"]) == ("Pat Analyst", "Example Capital", "Analyst", "a friend", "active")
    assert c.get("/app").status_code == 200
    assert "Free plan" in c.get("/app").text


def test_signup_requires_every_field_and_a_listed_role(app):
    c = client(app)
    assert c.post("/signup", data={"name": "A", "email": "a@example.com", "company": "", "role": "Analyst"}).status_code == 422
    assert c.post("/signup", data={"name": "A", "email": "not-an-email", "company": "X", "role": "Analyst"}).status_code == 422
    assert c.post("/signup", data={"name": "A", "email": "a@example.com", "company": "X", "role": "Wizard"}).status_code == 422


def test_waitlist_when_signups_closed_then_approve(tmp_path):
    app = create_app(make_settings(tmp_path, signups_open=False, allowlist={"vip@example.com"}))
    c = client(app)
    r = c.post("/signup", data={"name": "W", "email": "wait@example.com", "company": "X", "role": "Associate"})
    assert "on the list" in r.text and app.state.mailer.sent == []
    c.post("/login", data={"email": "wait@example.com"})
    assert app.state.mailer.sent == []  # waitlisted accounts get no link
    # Allowlisted email skips the waitlist.
    signup(app, email="vip@example.com")
    # Approving sends the link and lets them in.
    app.state.store.set_status("wait@example.com", "active")
    app.state.send_link(app.state.store.user_by_email("wait@example.com"))
    assert login_from_last_email(app, c, "wait@example.com").get("/app").status_code == 200


def test_login_link_works_once_and_bad_tokens_fail(app):
    c = client(app)
    c.post("/signup", data={"name": "A", "email": "a@example.com", "company": "X", "role": "Analyst"})
    token = app.state.mailer.sent[-1]["link"].split("token=")[1]
    assert c.post("/auth", data={"token": token}, follow_redirects=False).status_code == 303
    c2 = client(app)
    assert "expired" in c2.post("/auth", data={"token": token}).text  # used up
    u = app.state.store.user_by_email("a@example.com")
    s = app.state.settings
    expired = tokens.sign(s.secret_key, "login", {"u": u["id"], "n": u["login_nonce"]}, -1)
    assert "expired" in c2.post("/auth", data={"token": expired}).text
    forged = tokens.sign("another-secret" * 3, "login", {"u": u["id"], "n": u["login_nonce"]}, 900)
    assert "expired" in c2.post("/auth", data={"token": forged}).text
    session_as_login = tokens.sign(s.secret_key, "session", {"u": u["id"], "n": u["login_nonce"]}, 900)
    assert "expired" in c2.post("/auth", data={"token": session_as_login}).text  # wrong purpose


def test_logged_out_users_cannot_run_anything(app):
    c = client(app)
    assert c.get("/app", follow_redirects=False).status_code == 303
    assert run(c, T12_CSV).status_code == 401
    assert run(c, T12_CSV, path="/process").status_code == 401


def test_cross_site_post_refused(app):
    c = signup(app)
    r = c.post("/api/review", files=[T12_CSV], headers={"Origin": "https://evil.example"})
    assert r.status_code == 403
    assert c.post("/api/review", files=[T12_CSV], headers={"Origin": BASE}).status_code == 200  # our own pages


# ---- the tool, limits and tickets -------------------------------------------------------------

def test_hosted_review_matches_sample_numbers(app):
    c = signup(app)
    r = run(c, RR, T12_CSV)
    assert r.status_code == 200
    kpi = {k["name"]: k["value"] for k in r.json()["summary"]}
    assert kpi["NOI (T-12)"] == pytest.approx(EXPECTED["t12"]["noi"], abs=0.01)
    assert kpi["Total units"] == EXPECTED["rent_roll"]["total_units"]
    assert r.headers["X-OYU-Run"]
    assert r.headers["X-OYU-Usage"] == "1 of 3 free deals used this month"
    assert r.headers["Cache-Control"] == "no-store"


def test_free_plan_stops_at_three_deals(app):
    c = signup(app)
    for files in ([RR], [T12_CSV], [T12_XLSX]):
        assert run(c, *files).status_code == 200
    r = run(c, RR, T12_CSV)
    assert r.status_code == 402 and "3 free deals" in r.json()["detail"]
    assert run(c, RR, T12_CSV, path="/process").status_code == 402
    assert app.state.store.runs_this_month(app.state.store.user_by_email("analyst@example.com")["team_id"]) == 3


def test_recheck_and_download_of_the_same_deal_count_once(app):
    c = signup(app)
    r = run(c, RR, T12_CSV)
    t = r.headers["X-OYU-Run"]
    r2 = run(c, RR, T12_CSV, ticket=t, overrides=json.dumps({"Pet Rent": "gpr"}))
    assert r2.status_code == 200
    d = run(c, RR, T12_CSV, ticket=r2.headers["X-OYU-Run"], path="/process")
    assert d.status_code == 200 and d.content[:2] == b"PK"  # an xlsx
    # Same download name as the self-host page: the property name the files print (QA pass, Dec 16).
    assert d.headers["Content-Disposition"] == 'attachment; filename="Larkspur Flats (sample data) underwriting.xlsx"'
    assert d.headers["X-OYU-Usage"] == "1 of 3 free deals used this month"
    # The ticket only covers the same files: new files count as a new deal.
    r3 = run(c, T12_XLSX, ticket=t)
    assert r3.headers["X-OYU-Usage"] == "2 of 3 free deals used this month"


def test_run_ticket_is_not_transferable_between_teams(app):
    a = signup(app, email="a@example.com")
    b = signup(app, email="b@example.com")
    t = run(a, T12_CSV).headers["X-OYU-Run"]
    r = run(b, T12_CSV, ticket=t)
    assert r.headers["X-OYU-Usage"] == "1 of 3 free deals used this month"  # b was charged


def test_pro_and_team_are_unlimited(app):
    c = signup(app)
    team_id = app.state.store.user_by_email("analyst@example.com")["team_id"]
    app.state.store.set_billing(team_id, plan="pro")
    for files in ([RR], [T12_CSV], [T12_XLSX], [RR, T12_CSV], [RR, T12_XLSX]):
        assert run(c, *files).status_code == 200
    assert app.state.store.runs_this_month(team_id) == 5


def test_unreadable_file_is_not_counted(app):
    c = signup(app)
    r = run(c, ("t12", ("junk.csv", b"nothing,here\n1,2\n")))
    assert r.status_code == 422
    team_id = app.state.store.user_by_email("analyst@example.com")["team_id"]
    assert app.state.store.runs_this_month(team_id) == 0


def test_server_error_logs_type_only_never_file_content(app, monkeypatch, caplog):
    c = signup(app)

    def boom(*a, **k):
        raise RuntimeError("Larkspur Flats unit 101 Jane Tenant $1,550")

    monkeypatch.setattr(core, "run", boom)
    with caplog.at_level(logging.INFO):
        r = run(c, T12_CSV)
    assert r.status_code == 500 and "Nothing was saved" in r.json()["detail"]
    assert "Larkspur" not in caplog.text and "Jane" not in caplog.text
    assert "RuntimeError" in caplog.text


# ---- nothing stored, anonymous stats ----------------------------------------------------------

def test_database_holds_no_file_content_names_or_dollars(app):
    c = signup(app)
    t = run(c, RR, T12_CSV).headers["X-OYU-Run"]
    run(c, RR, T12_CSV, ticket=t, path="/process")
    run(c, ("t12", ("junk.csv", b"nothing,here\n")))
    dump = db_dump(app).lower()
    for needle in ("larkspur", "rent-roll.xlsx", "t12.csv", "487916", "965367", "477451", "85600", "pet rent", "gross potential"):
        assert needle not in dump, needle


def test_stats_are_counts_only(app):
    c = signup(app)
    run(c, RR, T12_CSV)
    run(c, ("t12", ("junk.csv", b"nothing,here\n")))
    eng = app.state.store.e
    md = MetaData()
    md.reflect(eng)
    with eng.connect() as conn:
        rows = [dict(r._mapping) for r in conn.execute(select(md.tables["stats"]).order_by(md.tables["stats"].c.id))]
    assert set(rows[0]) == {"id", "day", "event", "plan", "rent_roll_type", "t12_type", "rent_roll_rows", "t12_lines",
                            "t12_mapped", "t12_flagged", "errors", "warnings", "used_mapping_file"}
    ok = rows[0]
    assert (ok["event"], ok["plan"], ok["rent_roll_type"], ok["t12_type"]) == ("run", "free", "xlsx", "csv")
    assert ok["rent_roll_rows"] == EXPECTED["rent_roll"]["total_units"]
    assert ok["t12_lines"] == EXPECTED["t12"]["line_items"]
    assert ok["t12_mapped"] + ok["t12_flagged"] == EXPECTED["t12"]["line_items"]
    assert rows[1]["event"] == "unreadable" and rows[1]["t12_lines"] is None
    with pytest.raises(ValueError):
        app.state.store.record_stat(event="run", property_name="x")  # no field for it


# ---- saved mappings ---------------------------------------------------------------------------

def _pet_rent_category(resp) -> str:
    return next(l["category"] for l in resp.json()["lines"] if l["label"] == "Pet Rent")


def test_saved_mapping_applies_to_the_next_run_on_paid_plans(app):
    c = signup(app)
    store = app.state.store
    team_id = store.user_by_email("analyst@example.com")["team_id"]
    store.set_billing(team_id, plan="pro")
    r = run(c, T12_CSV)
    assert _pet_rent_category(r) == "other_income"  # built-in rule
    run(c, T12_CSV, ticket=r.headers["X-OYU-Run"], path="/process", overrides=json.dumps({"Pet Rent": "gpr"}), save_mapping="1")
    assert store.saved_lines(team_id) == {"pet rent": "gpr"}
    assert _pet_rent_category(run(c, T12_XLSX)) == "gpr"  # a new file maps itself
    assert "line,pet rent,gpr" in c.post("/api/mapping").text
    assert "pet rent" in c.get("/account").text
    c.post("/account/mappings/delete", data={"label": "pet rent"})
    assert store.saved_lines(team_id) == {}


def test_free_plan_does_not_save_mappings(app):
    c = signup(app)
    r = run(c, T12_CSV)
    run(c, T12_CSV, ticket=r.headers["X-OYU-Run"], path="/process", overrides=json.dumps({"Pet Rent": "gpr"}), save_mapping="1")
    team_id = app.state.store.user_by_email("analyst@example.com")["team_id"]
    assert app.state.store.saved_lines(team_id) == {}


def test_team_invites_share_mapping_and_cap_at_five_seats(tmp_path):
    app = create_app(make_settings(tmp_path, signups_open=False, allowlist={"owner@example.com"}))
    store = app.state.store
    owner = signup(app, email="owner@example.com")
    team_id = store.user_by_email("owner@example.com")["team_id"]
    assert owner.post("/account/invite", data={"email": "m1@example.com"}).status_code == 403  # Team plan only
    store.set_billing(team_id, plan="team")
    store.save_lines(team_id, {"Pet Rent": "gpr"})
    for i in range(1, 5):
        assert owner.post("/account/invite", data={"email": f"m{i}@example.com"}, follow_redirects=False).status_code == 303
    assert owner.post("/account/invite", data={"email": "m5@example.com"}).status_code == 422  # 1 owner + 4 invites = 5
    member = signup(app, email="m1@example.com")  # invite skips the waitlist
    m = store.user_by_email("m1@example.com")
    assert (m["team_id"], m["is_owner"], m["status"]) == (team_id, False, "active")
    assert _pet_rent_category(run(member, T12_CSV)) == "gpr"
    assert member.post("/account/invite", data={"email": "x@example.com"}).status_code == 403  # members can't invite
    owner.post("/account/member/remove", data={"user_id": m["id"]})
    assert store.user(m["id"])["team_id"] != team_id


def test_delete_account_removes_team_usage_and_mappings(app):
    c = signup(app)
    store = app.state.store
    team_id = store.user_by_email("analyst@example.com")["team_id"]
    store.set_billing(team_id, plan="pro")
    store.save_lines(team_id, {"Pet Rent": "gpr"})
    run(c, T12_CSV)
    assert c.post("/account/delete").status_code == 200
    assert store.user_by_email("analyst@example.com") is None and store.team(team_id) is None
    assert store.saved_lines(team_id) == {} and store.runs_this_month(team_id) == 0


# ---- Stripe (test mode) -----------------------------------------------------------------------

def test_live_stripe_keys_are_refused_until_gate_4(tmp_path):
    with pytest.raises(ConfigError):
        make_settings(tmp_path, stripe_secret_key="sk_live_abc")
    with pytest.raises(ConfigError):
        make_settings(tmp_path, stripe_secret_key="rk_live_abc")
    assert make_settings(tmp_path, stripe_secret_key="sk_live_abc", allow_live_stripe=LIVE_STRIPE_UNLOCK).stripe_live


def test_production_settings_refuse_unsafe_defaults(tmp_path):
    good = dict(production=True, secret_key="x" * 40, mail_backend="resend", base_url="https://app.example.com",
                database_url="postgresql://u:p@h/db")
    s = make_settings(tmp_path, **good)
    assert s.database_url.startswith("postgresql+psycopg://")
    for bad in ({"secret_key": "short"}, {"mail_backend": "console"}, {"base_url": "http://x"}, {"database_url": "sqlite:///x.db"}):
        with pytest.raises(ConfigError):
            make_settings(tmp_path, **{**good, **bad})


class _FakeSessions:
    def __init__(self):
        self.calls = []

    def create(self, params):
        self.calls.append(params)
        return type("S", (), {"url": "https://checkout.stripe.test/session"})()


def test_checkout_sends_team_and_plan_to_stripe(app):
    c = signup(app)
    fake = _FakeSessions()
    app.state.billing.client = type("C", (), {"v1": type("V", (), {"checkout": type("K", (), {"sessions": fake})()})()})()
    r = c.post("/billing/checkout", data={"plan": "team"}, follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"] == "https://checkout.stripe.test/session"
    p = fake.calls[0]
    team_id = app.state.store.user_by_email("analyst@example.com")["team_id"]
    assert p["mode"] == "subscription" and p["line_items"] == [{"price": "price_team_test", "quantity": 1}]
    assert p["metadata"] == {"team_id": str(team_id), "plan": "team"} and p["customer_email"] == "analyst@example.com"
    assert c.post("/billing/checkout", data={"plan": "enterprise"}).status_code == 422


def _webhook(c, event: dict, secret: str = WHSEC):
    payload = json.dumps(event)
    ts = int(time.time())
    sig = hmac.new(secret.encode(), f"{ts}.{payload}".encode(), hashlib.sha256).hexdigest()
    return c.post("/billing/webhook", content=payload, headers={"Stripe-Signature": f"t={ts},v1={sig}", "Content-Type": "application/json"})


def _sub_event(eid, kind, status, price, customer="cus_1"):
    return {"id": eid, "type": kind, "data": {"object": {"id": "sub_1", "customer": customer, "status": status,
                                                          "items": {"data": [{"price": {"id": price}}]}, "metadata": {}}}}


def test_webhook_updates_plan_and_rejects_forgeries(app):
    c = signup(app)
    store = app.state.store
    team_id = store.user_by_email("analyst@example.com")["team_id"]
    done = {"id": "evt_1", "type": "checkout.session.completed", "data": {"object": {
        "mode": "subscription", "customer": "cus_1", "subscription": "sub_1", "client_reference_id": str(team_id),
        "metadata": {"team_id": str(team_id), "plan": "pro"}}}}
    assert _webhook(c, done, secret="whsec_wrong").status_code == 400
    assert store.team(team_id)["plan"] == "free"
    assert _webhook(c, done).json()["result"] == f"team {team_id} -> pro"
    assert _webhook(c, done).json()["result"] == "duplicate"
    t = store.team(team_id)
    assert (t["plan"], t["stripe_customer_id"], t["stripe_subscription_id"]) == ("pro", "cus_1", "sub_1")
    # Out-of-order "incomplete" event doesn't downgrade; past_due keeps access; an upgrade to Team applies.
    _webhook(c, _sub_event("evt_2", "customer.subscription.created", "incomplete", "price_pro_test"))
    assert store.team(team_id)["plan"] == "pro"
    _webhook(c, _sub_event("evt_3", "customer.subscription.updated", "past_due", "price_pro_test"))
    assert store.team(team_id)["plan"] == "pro"
    _webhook(c, _sub_event("evt_4", "customer.subscription.updated", "active", "price_team_test"))
    assert store.team(team_id)["plan"] == "team"
    _webhook(c, _sub_event("evt_5", "customer.subscription.deleted", "canceled", "price_team_test"))
    t = store.team(team_id)
    assert (t["plan"], t["stripe_subscription_id"]) == ("free", None)
    assert "Free plan" in c.get("/app").text


def test_health_reports_test_mode(app):
    r = client(app).get("/health")
    assert r.json()["stripe_mode"] == "test"
    assert r.headers["Referrer-Policy"] == "same-origin" and r.headers["X-Frame-Options"] == "DENY"


def test_login_and_signup_posts_are_rate_limited_per_ip(app, monkeypatch):
    from oyu.hosted import app as hosted

    monkeypatch.setattr(hosted, "FORM_POSTS_PER_IP_PER_HOUR", 3)
    c = client(app)
    for _ in range(3):
        assert c.post("/login", data={"email": "nobody@example.com"}).status_code == 200
    r = c.post("/login", data={"email": "nobody@example.com"})
    assert r.status_code == 429 and "try again in an hour" in r.text
    form = {"name": "A", "email": "b@example.com", "company": "X", "role": "Analyst"}
    assert c.post("/signup", data=form).status_code == 429  # one budget for both forms
    assert app.state.store.user_by_email("b@example.com") is None  # nothing was saved


def test_login_emails_are_capped_per_address(app, monkeypatch):
    from oyu.hosted import app as hosted

    c = client(app)
    c.post("/signup", data={"name": "A", "email": "a@example.com", "company": "X", "role": "Analyst"})
    clock = [time.time()]
    monkeypatch.setattr(hosted.time, "time", lambda: clock[0])
    for _ in range(10):
        clock[0] += 61  # past the one-a-minute gate each time
        assert c.post("/login", data={"email": "a@example.com"}).status_code == 200
    sent = [m for m in app.state.mailer.sent if m["to"] == "a@example.com"]
    assert len(sent) == hosted.LOGIN_EMAILS_PER_HOUR  # 1 from sign-up + 4 more, then silent
    clock[0] += 3600
    c.post("/login", data={"email": "a@example.com"})
    assert len([m for m in app.state.mailer.sent if m["to"] == "a@example.com"]) == hosted.LOGIN_EMAILS_PER_HOUR + 1


def test_fill_my_template_counts_as_the_same_deal_and_stores_nothing(app):
    from openpyxl import Workbook, load_workbook

    wb = Workbook()
    wb.active.title = "Inputs"
    buf = io.BytesIO()
    wb.save(buf)
    c = signup(app)
    r = run(c, RR, T12_CSV)
    tpl = ("my-model.xlsx", buf.getvalue())
    fmap = ("map.csv", b"sheet,cell,key\nInputs,B2,t12_noi\n")
    d = run(c, RR, T12_CSV, ("template", tpl), ("fill_map", fmap), ticket=r.headers["X-OYU-Run"], path="/api/fill")
    assert d.status_code == 200
    assert load_workbook(io.BytesIO(d.content))["Inputs"]["B2"].value == pytest.approx(EXPECTED["t12"]["noi"], abs=0.01)
    assert d.headers["X-OYU-Usage"] == "1 of 3 free deals used this month"
    assert "my-model" not in db_dump(app)
