"""The hosted app: the same review-and-download tool as oyu/web.py, behind accounts, plans and limits.

What it stores: name, email, company, role, how they heard about it; team, plan and billing status;
a monthly run count per team; the team's saved mapping (line-item label -> category, Pro and Team only);
anonymous usage stats (see db.stats). What it never stores: uploaded files, the workbook, file names,
property names, tenants or dollar amounts. Errors are logged by type only, never by message, because a
parser message can quote a cell.

Run: uvicorn oyu.hosted.app:app --reload   (settings come from env vars; see docs/HOSTED.md)
"""

from __future__ import annotations

import html
import json
import logging
import re
import time
from urllib.parse import urlsplit

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, Response

from .. import __version__
from .. import web as core
from ..coa import CATEGORY_NAMES
from ..pipeline import Report, to_workbook
from . import tokens
from .billing import Billing
from .config import PLANS, Settings
from .db import Store, connect
from .mailer import Mailer

log = logging.getLogger("oyu.hosted")

SESSION_COOKIE = "oyu_session"
SESSION_DAYS = 30
LOGIN_LINK_MINUTES = 15
RUN_TICKET_HOURS = 6  # re-checks and re-downloads of the same files within this window don't count again
ROLES = ["Analyst", "Associate", "VP / Director", "Principal / Owner", "Asset manager", "Broker", "Lender", "Other"]
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

STYLE = """<style>
body{font:16px/1.5 system-ui,sans-serif;max-width:980px;margin:40px auto;padding:0 20px;color:#111}
h1{font-size:28px;margin:0 0 6px} h2{font-size:20px;margin:28px 0 8px} p.lead{color:#555;margin:0 0 24px}
form.card,.card{border:1px solid #ddd;border-radius:12px;padding:20px;display:grid;gap:12px;margin:0 0 18px}
label{font-weight:600;display:grid;gap:6px} input,select{font:inherit;padding:6px 8px}
button{font:inherit;font-weight:600;background:#111;color:#fff;border:0;border-radius:8px;padding:10px 16px;cursor:pointer}
button.secondary{background:#fff;color:#111;border:1px solid #111} button.link{background:none;color:#111;padding:0;text-decoration:underline;font-weight:400}
small,.muted{color:#666;font-weight:400} table{border-collapse:collapse;width:100%;font-size:14px}
th,td{text-align:left;padding:6px 8px;border-bottom:1px solid #eee} th{background:#f6f6f6}
.grid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:18px} .note{background:#f6f6f6;border-radius:10px;padding:12px 14px}
footer{margin-top:28px;color:#777;font-size:14px}
</style>"""

TOPBAR = """<div style="display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;margin:0 0 18px;font-size:14px;color:#555">
<span>{plan} plan &middot; <span id="usage">{usage}</span></span>
<span><a href="/account">Account</a> &middot; <form method="post" action="/logout" style="display:inline"><button class="link">Log out</button></form></span></div>"""


def _e(v) -> str:
    return html.escape("" if v is None else str(v))


def page(title: str, body: str) -> HTMLResponse:
    return HTMLResponse(f"""<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_e(title)} | Own Your Underwriting</title>{STYLE}</head><body>{body}
<footer>Your files are processed in memory and never stored. Open source under AGPLv3, v{__version__}.</footer></body></html>""")


# Abuse limits, kept in memory (one app process; they reset on restart). Behind a proxy the client IP
# comes from X-Forwarded-For only when uvicorn trusts the proxy (see docs/HOSTED.md, FORWARDED_ALLOW_IPS).
LOGIN_EMAILS_PER_HOUR = 5  # log-in emails to one address (plus at most one a minute)
FORM_POSTS_PER_IP_PER_HOUR = 30  # /signup and /login posts from one IP


class RateLimit:
    """Sliding one-hour window of event times per key."""

    def __init__(self) -> None:
        self.hits: dict[str, list[float]] = {}

    def allow(self, key: str, limit: int, window: float = 3600.0, now: float | None = None) -> bool:
        now = time.time() if now is None else now
        recent = [t for t in self.hits.get(key, []) if now - t < window]
        if len(recent) >= limit:
            self.hits[key] = recent
            return False
        recent.append(now)
        self.hits[key] = recent
        return True


def create_app(settings: Settings | None = None) -> FastAPI:
    s = settings or Settings.from_env()
    store = Store(connect(s.database_url))
    mailer = Mailer(s)
    billing = Billing(s, store)
    last_mail: dict[str, float] = {}
    mail_limit, form_limit = RateLimit(), RateLimit()

    app = FastAPI(title="Own Your Underwriting (hosted)", version=__version__, docs_url=None, redoc_url=None, openapi_url=None)
    app.state.settings, app.state.store, app.state.mailer, app.state.billing = s, store, mailer, billing

    app.add_middleware(core.UploadLimit)  # uploads stay in memory, with a size cap and a plain error
    base_origin = "{0.scheme}://{0.netloc}".format(urlsplit(s.base_url))

    @app.middleware("http")
    async def guard(request: Request, call_next):
        # Cross-site form posts: refuse a POST whose Origin is another site (the Stripe webhook has none).
        origin = request.headers.get("origin")
        if request.method == "POST" and origin and origin != base_origin and request.url.path != "/billing/webhook":
            return Response("Cross-site request refused.", status_code=403)
        resp = await call_next(request)
        resp.headers["Cache-Control"] = "no-store"
        resp.headers["X-Content-Type-Options"] = "nosniff"
        resp.headers["Referrer-Policy"] = "same-origin"  # log-in links never leak to other sites via Referer (no-referrer would make browsers send Origin: null)
        resp.headers["X-Frame-Options"] = "DENY"
        return resp

    # ---- helpers -----------------------------------------------------------------------------
    def current(request: Request) -> tuple[dict, dict] | None:
        data = tokens.verify(s.secret_key, "session", request.cookies.get(SESSION_COOKIE))
        if not data:
            return None
        u = store.user(int(data["u"]))
        if not u or u["status"] != "active":
            return None
        return u, store.team(u["team_id"])

    def need(request: Request) -> tuple[dict, dict]:
        cur = current(request)
        if not cur:
            raise HTTPException(401, "Please log in again.")
        return cur

    def usage_text(team: dict) -> str:
        limit = s.plan_limit(team["plan"])
        used = store.runs_this_month(team["id"])
        if limit is None:
            return f"{used} deals run this month (unlimited)"
        return f"{used} of {limit} free deals used this month"

    def send_link(u: dict) -> None:
        now = time.time()
        if now - last_mail.get(u["email"], 0) < 60:
            return  # one email a minute per address
        if not mail_limit.allow(u["email"], LOGIN_EMAILS_PER_HOUR, now=now):
            return  # and a few an hour; silent, so the page never reveals whether an account exists
        last_mail[u["email"]] = now
        t = tokens.sign(s.secret_key, "login", {"u": u["id"], "n": u["login_nonce"]}, LOGIN_LINK_MINUTES * 60)
        mailer.send_login_link(u["email"], f"{s.base_url}/auth?token={t}")

    app.state.send_link = send_link

    def check_form_rate(request: Request) -> None:
        ip = request.client.host if request.client else "unknown"
        if not form_limit.allow(ip, FORM_POSTS_PER_IP_PER_HOUR):
            raise HTTPException(429, "Too many sign-up or log-in tries from your network. Please try again in an hour.")

    def stat(event: str, team: dict | None, rr=None, tt=None, report: Report | None = None, payload: dict | None = None, mf=None) -> None:
        ext = lambda f: (f[1].rsplit(".", 1)[-1].lower()[:10] if "." in f[1] else "other") if f else "none"  # noqa: E731
        values = {"event": event, "plan": team["plan"] if team else None, "rent_roll_type": ext(rr), "t12_type": ext(tt),
                  "used_mapping_file": mf is not None}
        if report is not None:
            lines = (payload or {}).get("lines", [])
            values.update(
                rent_roll_rows=len(report.rent_roll.units) if report.rent_roll else None,
                t12_lines=len(report.t12.items) if report.t12 else None,
                t12_mapped=sum(1 for l in lines if not l["needs_review"]) if report.t12 else None,
                t12_flagged=sum(1 for l in lines if l["needs_review"]) if report.t12 else None,
                errors=len(report.errors), warnings=sum(f.severity == "warning" for f in report.flags))
        try:
            store.record_stat(**values)
        except Exception as e:  # stats must never break a run
            log.warning("stats write failed: %s", type(e).__name__)

    async def hosted_run(user: dict, team: dict, rent_roll, t12, as_of, mapping, overrides, run_ticket, thresholds=None) -> tuple[Report, object, dict, str]:
        rr, tt, mf = await core._read(rent_roll), await core._read(t12), await core._read(mapping)
        thf = await core._read(thresholds)
        if rr is None and tt is None:
            raise HTTPException(422, "Upload a rent roll, a T-12, or both.")
        fp = tokens.files_fingerprint(rr, tt)
        tk = tokens.verify(s.secret_key, "run", run_ticket)
        covered = bool(tk and tk.get("t") == team["id"] and tk.get("f") == fp)
        limit = s.plan_limit(team["plan"])
        over = HTTPException(402, f"You've used your {limit} free deals this month. Upgrade to Pro on your Account page for unlimited deals.")
        if not covered and limit is not None and store.runs_this_month(team["id"]) >= limit:
            stat("limit_hit", team, rr, tt, mf=mf)
            raise over
        saved = store.saved_lines(team["id"]) if PLANS[team["plan"]]["saved_mappings"] else None
        try:
            report, m = core.run(rr, tt, mf, as_of, overrides, saved, thf)
            payload = core.review_payload(report)
        except HTTPException:
            stat("unreadable", team, rr, tt, mf=mf)
            raise
        except Exception as e:
            log.error("run failed: %s", type(e).__name__)  # type only: a message could quote a cell
            stat("server_error", team, rr, tt, mf=mf)
            raise HTTPException(500, "Something went wrong reading that file. Nothing was saved. Try again, or send us a description of the file (never the file).") from None
        if not covered:
            if not store.add_run(team["id"], limit):
                stat("limit_hit", team, rr, tt, mf=mf)
                raise over
            stat("run", team, rr, tt, report, payload, mf=mf)
        ticket = tokens.sign(s.secret_key, "run", {"t": team["id"], "f": fp}, RUN_TICKET_HOURS * 3600)
        return report, m, payload, ticket

    def run_headers(team: dict, ticket: str) -> dict:
        return {"X-OYU-Run": ticket, "X-OYU-Usage": usage_text(team)}

    # ---- pages: sign-up and log-in -------------------------------------------------------------
    @app.get("/api/thresholds")
    def thresholds_file() -> Response:
        return core.thresholds_file()

    @app.get("/health")
    def health() -> dict:
        return {"ok": True, "version": __version__, "hosted": True, "stripe_mode": "live" if s.stripe_live else "test"}

    @app.get("/", response_class=HTMLResponse)
    def home(request: Request):
        if current(request):
            return RedirectResponse("/app", status_code=303)
        roles = "".join(f"<option>{_e(r)}</option>" for r in ROLES)
        waitlist = "" if s.signups_open else "<p class='muted'>We're letting people in in small groups. Sign up and we'll email you when you're in.</p>"
        return page("Sign up", f"""<h1>Own Your Underwriting</h1>
<p class="lead">Turn a rent roll and T-12 into clean, standardized underwriting, with every number traced to the cell it came from.
Your files are processed in memory and never stored.</p>
<div class="grid2">
<form class="card" method="post" action="/signup"><h2 style="margin:0">Create an account</h2>{waitlist}
<label>Name<input name="name" required maxlength="200" autocomplete="name"></label>
<label>Work email<input name="email" type="email" required maxlength="320" autocomplete="email"></label>
<label>Company<input name="company" required maxlength="200" autocomplete="organization"></label>
<label>Role<select name="role" required><option value="">Choose one</option>{roles}</select></label>
<label>How did you hear about us? <small>optional</small><input name="heard_about" maxlength="200"></label>
<button>Sign up</button>
<small>Free: 3 deals a month. No card needed.</small></form>
<form class="card" method="post" action="/login" style="align-self:start"><h2 style="margin:0">Log in</h2>
<label>Email<input name="email" type="email" required maxlength="320" autocomplete="email"></label>
<button>Email me a log-in link</button><small>No passwords. We email you a link that works once.</small></form>
</div>""")

    @app.post("/signup", response_class=HTMLResponse)
    def signup(request: Request, name: str = Form(""), email: str = Form(""), company: str = Form(""), role: str = Form(""), heard_about: str = Form("")):
        check_form_rate(request)
        name, email, company, role, heard_about = (x.strip() for x in (name, email, company, role, heard_about))
        email = email.lower()
        missing = [k for k, v in (("name", name), ("email", email), ("company", company), ("role", role)) if not v]
        if missing:
            raise HTTPException(422, f"Please fill in: {', '.join(missing)}.")
        if not EMAIL_RE.match(email) or len(email) > 320:
            raise HTTPException(422, "That email address doesn't look right.")
        if role not in ROLES:
            raise HTTPException(422, "Pick a role from the list.")
        existing = store.user_by_email(email)
        if existing:
            if existing["status"] == "active":
                send_link(existing)
            return page("Check your email", "<h1>Check your email</h1><p>If that address has an account, a log-in link is on its way.</p>")
        status = "active" if (s.signups_open or email in s.allowlist) else "waitlist"
        u = store.create_user(email=email, name=name[:200], company=company[:200], role=role, heard_about=heard_about[:200], status=status)
        if u["status"] == "active":
            send_link(u)
            return page("Check your email", f"<h1>Check your email</h1><p>We sent a log-in link to {_e(email)}. It works once and expires in {LOGIN_LINK_MINUTES} minutes.</p>")
        return page("You're on the list", "<h1>You're on the list</h1><p>Thanks for signing up. We're letting people in in small groups and will email you a log-in link when you're in.</p>")

    @app.post("/login", response_class=HTMLResponse)
    def login(request: Request, email: str = Form("")):
        check_form_rate(request)
        u = store.user_by_email(email.strip().lower()) if email else None
        if u and u["status"] == "active":
            send_link(u)
        return page("Check your email", "<h1>Check your email</h1><p>If that address has an account, a log-in link is on its way. It works once and expires in 15 minutes.</p>")

    @app.get("/auth", response_class=HTMLResponse)
    def auth_page(token: str = ""):
        # A button, not an automatic log-in: email scanners open links, and that must not use up the link.
        return page("Log in", f"""<h1>Log in</h1><form class="card" method="post" action="/auth" style="max-width:420px">
<input type="hidden" name="token" value="{_e(token)}"><button>Log in to Own Your Underwriting</button></form>""")

    @app.post("/auth")
    def auth(token: str = Form("")):
        data = tokens.verify(s.secret_key, "login", token)
        u = store.user(int(data["u"])) if data else None
        if not u or u["login_nonce"] != data.get("n") or u["status"] != "active":
            return page("Link expired", "<h1>That link has expired or was already used</h1><p><a href='/'>Get a new one</a></p>")
        store.rotate_nonce(u["id"])  # the link works once
        resp = RedirectResponse("/app", status_code=303)
        resp.set_cookie(SESSION_COOKIE, tokens.sign(s.secret_key, "session", {"u": u["id"]}, SESSION_DAYS * 86400),
                        max_age=SESSION_DAYS * 86400, httponly=True, secure=s.base_url.startswith("https://"), samesite="lax")
        return resp

    @app.post("/logout")
    def logout():
        resp = RedirectResponse("/", status_code=303)
        resp.delete_cookie(SESSION_COOKIE)
        return resp

    # ---- the tool ------------------------------------------------------------------------------
    @app.get("/app", response_class=HTMLResponse)
    def tool(request: Request):
        cur = current(request)
        if not cur:
            return RedirectResponse("/", status_code=303)
        _, team = cur
        topbar = TOPBAR.format(plan=_e(PLANS[team["plan"]]["name"]), usage=_e(usage_text(team)))
        if PLANS[team["plan"]]["saved_mappings"]:
            n = len(store.saved_lines(team["id"]))
            extra = (f"<label style='font-weight:400;display:flex;gap:8px;align-items:center'><input type='checkbox' name='save_mapping' value='1' checked> "
                     f"Save my re-maps to {'my team' if team['plan'] == 'team' else 'my'} saved mapping when I download "
                     f"<small>({n} saved line{'s' if n != 1 else ''} applied automatically; manage them on your Account page)</small></label>")
        else:
            extra = "<p class='muted' style='margin:0'>Pro and Team save your re-maps, so the next T-12 from the same manager maps itself.</p>"
        return HTMLResponse(core.render_page(topbar=topbar, extra_form=extra, scrub=False))

    @app.post("/api/review")
    async def review(request: Request, rent_roll: UploadFile | None = File(None), t12: UploadFile | None = File(None),
                     as_of: str | None = Form(None), mapping: UploadFile | None = File(None),
                     overrides: str | None = Form(None), run_ticket: str | None = Form(None),
                     thresholds: UploadFile | None = File(None)):
        user, team = need(request)
        _, _, payload, ticket = await hosted_run(user, team, rent_roll, t12, as_of, mapping, overrides, run_ticket, thresholds)
        return JSONResponse(payload, headers=run_headers(store.team(team["id"]), ticket))

    @app.post("/process")
    async def process_upload(request: Request, rent_roll: UploadFile | None = File(None), t12: UploadFile | None = File(None),
                             as_of: str | None = Form(None), mapping: UploadFile | None = File(None),
                             overrides: str | None = Form(None), run_ticket: str | None = Form(None), thresholds: UploadFile | None = File(None),
                             save_mapping: str | None = Form(None)):
        user, team = need(request)
        report, _, _, ticket = await hosted_run(user, team, rent_roll, t12, as_of, mapping, overrides, run_ticket, thresholds)
        if save_mapping == "1" and overrides and PLANS[team["plan"]]["saved_mappings"]:
            ov = json.loads(overrides)
            store.save_lines(team["id"], {str(k): str(v) for k, v in ov.items() if str(v) in CATEGORY_NAMES})
        headers = {"Content-Disposition": 'attachment; filename="underwriting.xlsx"', **run_headers(store.team(team["id"]), ticket)}
        return Response(content=to_workbook(report), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers=headers)

    @app.post("/api/fill")
    async def fill_upload(request: Request, rent_roll: UploadFile | None = File(None), t12: UploadFile | None = File(None),
                          as_of: str | None = Form(None), mapping: UploadFile | None = File(None),
                          overrides: str | None = Form(None), run_ticket: str | None = Form(None), thresholds: UploadFile | None = File(None),
                          template: UploadFile | None = File(None), fill_map: UploadFile | None = File(None)):
        user, team = need(request)
        report, _, _, ticket = await hosted_run(user, team, rent_roll, t12, as_of, mapping, overrides, run_ticket, thresholds)
        return await core.fill_response(report, template, fill_map, run_headers(store.team(team["id"]), ticket))

    @app.post("/api/mapping")
    async def mapping_file(request: Request, mapping: UploadFile | None = File(None), overrides: str | None = Form(None)):
        _, team = need(request)
        mf = await core._read(mapping)
        saved = store.saved_lines(team["id"]) if PLANS[team["plan"]]["saved_mappings"] else None
        try:
            m = core.build_mapping(mf, core.split_overrides(overrides)[0], saved)
        except (ValueError, json.JSONDecodeError) as e:
            raise HTTPException(422, str(e)) from e
        return Response(content=m.to_csv(), media_type="text/csv", headers={"Content-Disposition": 'attachment; filename="oyu-mapping.csv"'})

    # ---- account -------------------------------------------------------------------------------
    @app.get("/account", response_class=HTMLResponse)
    def account(request: Request):
        cur = current(request)
        if not cur:
            return RedirectResponse("/", status_code=303)
        user, team = cur
        plan = PLANS[team["plan"]]
        msg = {"success": "Thanks. Your plan updates as soon as Stripe confirms the payment (usually a few seconds; refresh).",
               "cancelled": "Checkout cancelled. Nothing was charged."}.get(request.query_params.get("billing", ""), "")
        parts = [TOPBAR.format(plan=_e(plan["name"]), usage=_e(usage_text(team))), "<h1>Account</h1>"]
        if msg:
            parts.append(f"<p class='note'>{_e(msg)}</p>")
        parts.append(f"""<div class="card"><h2 style="margin:0">You</h2>
<p style="margin:0">{_e(user['name'])} &middot; {_e(user['email'])} &middot; {_e(user['company'])} &middot; {_e(user['role'])}</p></div>""")

        bill = ["<div class='card'><h2 style='margin:0'>Plan</h2>",
                f"<p style='margin:0'>You're on <b>{_e(plan['name'])}</b>. {_e(usage_text(team))}.</p>"]
        if not s.billing_ready:
            bill.append("<p class='muted' style='margin:0'>Paid plans aren't switched on yet.</p>")
        elif user["is_owner"]:
            if team["plan"] == "free":
                bill.append("<div style='display:flex;gap:10px;flex-wrap:wrap'>"
                            "<form method='post' action='/billing/checkout'><input type='hidden' name='plan' value='pro'><button>Upgrade to Pro</button></form>"
                            "<form method='post' action='/billing/checkout'><input type='hidden' name='plan' value='team'><button class='secondary'>Upgrade to Team (5 seats)</button></form></div>")
            if team.get("stripe_customer_id"):
                bill.append("<form method='post' action='/billing/portal'><button class='secondary'>Manage billing, change plan or cancel</button></form>")
            if s.stripe_secret_key and not s.stripe_live:
                bill.append("<p class='muted' style='margin:0'>Test mode: no real cards are charged.</p>")
        else:
            bill.append("<p class='muted' style='margin:0'>Your team owner manages billing.</p>")
        bill.append("</div>")
        parts.append("".join(bill))

        if team["plan"] == "team" or len(store.members(team["id"])) > 1:
            rows = "".join(
                f"<tr><td>{_e(m['name'])}</td><td>{_e(m['email'])}</td><td>{'Owner' if m['is_owner'] else 'Member'}</td><td>"
                + (f"<form method='post' action='/account/member/remove'><input type='hidden' name='user_id' value='{m['id']}'><button class='link'>Remove</button></form>"
                   if user["is_owner"] and m["id"] != user["id"] else "") + "</td></tr>"
                for m in store.members(team["id"]))
            rows += "".join(
                f"<tr><td class='muted'>Invited</td><td>{_e(e)}</td><td></td><td>"
                + (f"<form method='post' action='/account/invite/cancel'><input type='hidden' name='email' value='{_e(e)}'><button class='link'>Cancel</button></form>" if user["is_owner"] else "")
                + "</td></tr>" for e in store.pending_invites(team["id"]))
            seats = plan["seats"]
            used = len(store.members(team["id"])) + len(store.pending_invites(team["id"]))
            invite = (f"<form method='post' action='/account/invite' style='display:flex;gap:10px;flex-wrap:wrap'><input name='email' type='email' required placeholder='colleague@firm.com'>"
                      f"<button>Invite</button></form><small>{used} of {seats} seats used.</small>") if user["is_owner"] and team["plan"] == "team" else ""
            parts.append(f"<div class='card'><h2 style='margin:0'>Team</h2><table><tr><th>Name</th><th>Email</th><th>Role</th><th></th></tr>{rows}</table>{invite}</div>")

        if plan["saved_mappings"]:
            saved = store.saved_lines(team["id"])
            rows = "".join(f"<tr><td>{_e(label)}</td><td>{_e(CATEGORY_NAMES[cat])}</td><td><form method='post' action='/account/mappings/delete'>"
                           f"<input type='hidden' name='label' value='{_e(label)}'><button class='link'>Delete</button></form></td></tr>"
                           for label, cat in sorted(saved.items()))
            clear = ("<form method='post' action='/account/mappings/clear'><button class='secondary'>Delete all saved lines</button></form>" if saved else "")
            parts.append(f"""<div class="card"><h2 style="margin:0">Saved mapping</h2>
<p class="muted" style="margin:0">Line items you re-mapped, applied automatically to every run. We save the line-item label and its category, nothing else.</p>
<table><tr><th>Line item</th><th>Category</th><th></th></tr>{rows or "<tr><td colspan='3' class='muted'>Nothing saved yet.</td></tr>"}</table>{clear}</div>""")

        parts.append("""<div class="card"><h2 style="margin:0">Your data</h2>
<p style="margin:0">We store your name, email, company, role, plan, a monthly count of deals run, and your saved mapping. We never store your files or the workbook.
Usage stats are anonymous counts (file type, row counts, lines mapped vs flagged, errors) with no names, tenants or dollar amounts.</p>
<form method="post" action="/account/delete" onsubmit="return confirm('Delete your account? This cannot be undone.')"><button class="secondary">Delete my account</button></form></div>
<p><a href="/app">Back to the tool</a></p>""")
        return page("Account", "".join(parts))

    def owner(request: Request) -> tuple[dict, dict]:
        user, team = need(request)
        if not user["is_owner"]:
            raise HTTPException(403, "Only the team owner can do that.")
        return user, team

    @app.post("/account/invite")
    def invite(request: Request, email: str = Form("")):
        _, team = owner(request)
        email = email.strip().lower()
        if team["plan"] != "team":
            raise HTTPException(403, "Invites come with the Team plan.")
        if not EMAIL_RE.match(email):
            raise HTTPException(422, "That email address doesn't look right.")
        if len(store.members(team["id"])) + len(store.pending_invites(team["id"])) >= PLANS["team"]["seats"]:
            raise HTTPException(422, f"All {PLANS['team']['seats']} seats are used.")
        existing = store.user_by_email(email)
        if existing:
            raise HTTPException(422, "That person already has an account. For now, ask them to delete it and sign up again from your invite.")
        store.add_invite(team["id"], email)
        return RedirectResponse("/account", status_code=303)

    @app.post("/account/invite/cancel")
    def cancel_invite(request: Request, email: str = Form("")):
        _, team = owner(request)
        store.cancel_invite(team["id"], email)
        return RedirectResponse("/account", status_code=303)

    @app.post("/account/member/remove")
    def remove_member(request: Request, user_id: int = Form(...)):
        user, team = owner(request)
        m = store.user(user_id)
        if not m or m["team_id"] != team["id"] or m["id"] == user["id"]:
            raise HTTPException(404, "Not on your team.")
        store.move_to_own_team(m["id"])
        return RedirectResponse("/account", status_code=303)

    @app.post("/account/mappings/delete")
    def delete_mapping(request: Request, label: str = Form("")):
        _, team = need(request)
        store.delete_line(team["id"], label)
        return RedirectResponse("/account", status_code=303)

    @app.post("/account/mappings/clear")
    def clear_mappings(request: Request):
        _, team = need(request)
        store.clear_lines(team["id"])
        return RedirectResponse("/account", status_code=303)

    @app.post("/account/delete")
    def delete_account(request: Request):
        user, team = need(request)
        if user["is_owner"] and team.get("stripe_subscription_id") and team["plan"] != "free" and len(store.members(team["id"])) == 1:
            raise HTTPException(409, "Cancel your subscription first (Account, Manage billing), then delete your account.")
        store.delete_user(user["id"])
        resp = page("Deleted", "<h1>Your account is deleted</h1><p>Thanks for trying Own Your Underwriting.</p>")
        resp.delete_cookie(SESSION_COOKIE)
        return resp

    # ---- billing -------------------------------------------------------------------------------
    @app.post("/billing/checkout")
    def checkout(request: Request, plan: str = Form("")):
        user, team = owner(request)
        if plan not in ("pro", "team"):
            raise HTTPException(422, "Unknown plan.")
        if not s.billing_ready:
            raise HTTPException(503, "Paid plans aren't switched on yet.")
        return RedirectResponse(billing.checkout_url(team, user, plan), status_code=303)

    @app.post("/billing/portal")
    def portal(request: Request):
        _, team = owner(request)
        if not s.billing_ready or not team.get("stripe_customer_id"):
            raise HTTPException(404, "No billing account yet.")
        return RedirectResponse(billing.portal_url(team), status_code=303)

    @app.post("/billing/webhook")
    async def webhook(request: Request):
        payload = await request.body()
        try:
            result = billing.handle_webhook(payload, request.headers.get("stripe-signature"))
        except Exception as e:
            log.warning("stripe webhook refused: %s", type(e).__name__)
            raise HTTPException(400, "Invalid webhook.") from None
        return {"ok": True, "result": result}

    return app


def _lazy_app():
    """`uvicorn oyu.hosted.app:app` builds the app from env vars on import."""
    return create_app()


def __getattr__(name):  # module-level lazy attribute so importing this file in tests doesn't touch env/db
    if name == "app":
        a = _lazy_app()
        globals()["app"] = a
        return a
    raise AttributeError(name)
