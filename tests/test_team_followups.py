"""Team follow-ups (Dec 17): team setup from the desktop app, sharing on the office network, @mentions with an inbox
and email alerts, and Google / Microsoft sign-in (oyu/team.py, oyu/deals.py, oyu/alerts.py, oyu/sso.py, oyu/desktop.py,
oyu/web.py).

What must hold:
- The desktop app can make a team and share it without a command line, but only from its own computer; the network
  never gets the deals without a team.
- @Name alerts the person named (never the writer, never a guess when two people share a first name).
- Email alerts go only when the server set up email, only to members with an email, and hold no deal numbers.
- Google / Microsoft sign-in never adds anyone: it signs in a member whose email the owner typed, and every check on the
  ID token (state, nonce, audience, issuer, expiry, verified email / tenant) must pass. No real network calls.
"""

from __future__ import annotations

import base64
import json
import time
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import pytest
from fastapi.testclient import TestClient

from oyu import alerts, sso
from oyu import deals as D
from oyu import desktop
from oyu.deals import Workspace, find_mentions, inbox
from oyu.team import Team, TeamError

try:
    from test_report import larkspur_book
except ImportError:  # pragma: no cover
    from tests.test_report import larkspur_book

H = {"X-OYU-Deals": "1"}
TENANT = "11111111-2222-3333-4444-555555555555"


@pytest.fixture(scope="module")
def book() -> bytes:
    return larkspur_book()


@pytest.fixture
def desk(monkeypatch, tmp_path):
    """The desktop app with saved deals on in tmp_path/ws, settings in tmp_path/settings.json."""
    ws = tmp_path / "ws"
    ws.mkdir()
    monkeypatch.setenv(D.ENV, str(ws))
    monkeypatch.setenv(D.DESKTOP_ENV, "1")
    monkeypatch.setenv(D.SETTINGS_ENV, str(tmp_path / "settings.json"))
    for k in ("OYU_SHARING", "OYU_SHARE_ADDRESS", "OYU_PUBLIC_URL"):
        monkeypatch.setenv(k, "")  # recorded first, so whatever desktop.main sets is undone after the test
        monkeypatch.delenv(k)
    from oyu import web

    return web, ws


# ---------- team setup from the desktop app ----------

def test_desktop_makes_a_team_without_a_command_line(desk):
    web, ws = desk
    remote = TestClient(web.app, client=("192.168.1.20", 5000))
    assert remote.post("/api/team/create", data={"owner": "Dana Owner"}, headers=H).status_code == 404
    c = TestClient(web.app)
    assert c.get("/api/deals").json()["can_make_team"] is True
    assert c.post("/api/team/create", data={"owner": "Dana Owner"}).status_code == 403  # needs the app's header
    r = c.post("/api/team/create", data={"owner": "Dana Owner", "firm": "Example Capital", "email": "Dana@Example.com"}, headers=H)
    assert r.status_code == 200 and r.json()["me"]["role"] == "owner"
    assert c.get("/api/deals").json()["me"]["name"] == "Dana Owner"  # signed in straight away
    assert Team(ws).members()[0]["email"] == "dana@example.com"
    assert c.post("/api/team/create", data={"owner": "Someone"}, headers=H).status_code == 422  # one team only
    # Signed out, the owner at this computer can sign back in without a link; the network can't.
    c.post("/api/team/signout", headers=H)
    assert c.get("/api/deals").status_code == 401
    assert "Sign in as the owner on this computer" in c.get("/signin").text
    assert "Sign in as the owner" not in remote.get("/signin").text
    assert remote.post("/api/team/local-signin", headers=H).status_code == 404
    assert c.post("/api/team/local-signin", headers=H).json()["me"]["name"] == "Dana Owner"


def test_not_desktop_has_no_page_setup(monkeypatch, tmp_path):
    monkeypatch.setenv(D.ENV, str(tmp_path))
    monkeypatch.delenv(D.DESKTOP_ENV, raising=False)
    from oyu import web

    c = TestClient(web.app)
    assert c.get("/api/deals").json()["can_make_team"] is False
    assert c.post("/api/team/create", data={"owner": "Dana"}, headers=H).status_code == 404
    assert c.post("/api/team/local-signin", headers=H).status_code == 404


def test_share_on_the_network_needs_a_team_and_a_restart(desk, monkeypatch):
    web, ws = desk
    assert desktop.share_host() is None
    D.update_settings(share=True)
    assert desktop.share_host() is None  # no team: never shared
    D.update_settings(share=False)
    c = TestClient(web.app)
    c.post("/api/team/create", data={"owner": "Dana Owner"}, headers=H)
    st = c.get("/api/team").json()
    assert st["local"] and st["share"] == {"desktop": True, "share_saved": False, "sharing_now": False, "address": ""}
    r = c.post("/api/team/share", data={"on": "1"}, headers=H).json()
    assert r["share_saved"] is True and r["sharing_now"] is False  # takes effect on the next start
    assert D.read_settings()["share"] is True and D.read_settings().get("workspace") is None  # other settings kept
    assert desktop.share_host() == "0.0.0.0"
    # An editor can't switch it; nor can anyone off this computer.
    ed, tok = Team(ws).invite(Team(ws).members()[0], "Avery Analyst", "editor")
    ec = TestClient(web.app)
    ec.post("/api/team/signin", data={"t": tok}, headers=H)
    assert ec.post("/api/team/share", data={"on": ""}, headers=H).status_code == 403
    # Running shared: the app says the address, and sign-in links use it.
    monkeypatch.setenv("OYU_SHARING", "1")
    monkeypatch.setenv("OYU_SHARE_ADDRESS", "http://192.168.1.10:8765")
    monkeypatch.setenv("OYU_PUBLIC_URL", "http://192.168.1.10:8765")
    st = c.get("/api/team").json()["share"]
    assert st["sharing_now"] and st["address"] == "http://192.168.1.10:8765"
    link = c.post("/api/team/invite", data={"name": "Vic Viewer"}, headers=H).json()["link"]
    assert link.startswith("http://192.168.1.10:8765/signin?t=")
    assert c.post("/api/team/share", data={"on": ""}, headers=H).json()["share_saved"] is False
    assert desktop.share_host() is None


def test_desktop_binds_the_network_only_when_shared(desk, monkeypatch):
    web, ws = desk
    Team(ws).init("Dana Owner")
    D.update_settings(share=True)
    seen = {}

    class FakeServer:
        def __init__(self, config):
            pass

        def run(self):
            pass

    import uvicorn

    monkeypatch.setattr(uvicorn, "Server", FakeServer)
    monkeypatch.setattr(uvicorn, "Config", lambda app, host, port, **k: seen.update(host=host, port=port))
    monkeypatch.setattr(desktop, "_our_app_on", lambda port: False)
    monkeypatch.setattr(desktop, "lan_address", lambda: "192.168.1.10")
    monkeypatch.setattr(desktop, "pick_port", lambda preferred=8765, host="127.0.0.1": 8765)
    assert desktop.main(["--no-browser"]) == 0
    assert seen["host"] == "0.0.0.0"
    import os

    assert os.environ["OYU_SHARE_ADDRESS"] == "http://192.168.1.10:8765"
    D.update_settings(share=False)
    for k in ("OYU_SHARING", "OYU_SHARE_ADDRESS", "OYU_PUBLIC_URL"):
        monkeypatch.delenv(k, raising=False)
    assert desktop.main(["--no-browser"]) == 0
    assert seen["host"] == "127.0.0.1" and "OYU_SHARING" not in os.environ


# ---------- @mentions, inbox, email alerts ----------

MEMBERS = [{"id": "a1", "name": "Avery Analyst"}, {"id": "b1", "name": "Dana Owner"},
           {"id": "c1", "name": "Dana Smith"}, {"id": "d1", "name": "Vic Viewer"}]


@pytest.mark.parametrize("text, ids", [
    ("@avery can you check taxes", ["a1"]),
    ("@Dana Owner and @Dana please", ["b1"]),  # "@Dana" alone fits two people: nobody
    ("send to x@avery.com", []),  # an email address isn't a mention
    ("(@Vic) agreed", ["d1"]),
    ("@Avery Analyst, @vic viewer", ["a1", "d1"]),
    ("@nobody here", []),
])
def test_find_mentions(text, ids):
    assert find_mentions(text, MEMBERS) == ids


def test_mentions_reach_the_inbox_and_email(tmp_path, book, monkeypatch):
    team = Team(tmp_path)
    owner, _ = team.init("Dana Owner", email="dana@example.com")
    av, _ = team.invite(owner, "Avery Analyst", "editor", "avery@example.com")
    vv, _ = team.invite(owner, "Vic Viewer", "viewer")  # no email
    ws = Workspace(tmp_path)
    d = ws.save(book, "underwriting.xlsx", actor=owner)
    d = ws.comment(d["id"], "@Avery check the tax bill. @Vic FYI. @Dana Owner note to self", actor=owner, members=team.members())
    assert d["comments"][0]["mentions"] == [av["id"], vv["id"], owner["id"]]
    ia = inbox(tmp_path, av["id"])
    assert ia["unread"] == 1 and ia["items"][0]["text"].startswith("@Avery check")
    assert inbox(tmp_path, owner["id"])["unread"] == 0  # never alerted about your own comment
    seen = team.mark_seen(av["id"])
    assert inbox(tmp_path, av["id"], seen)["unread"] == 0
    # Being made lead is an alert too.
    ws.update(d["id"], lead=vv["id"], lead_name=vv["name"], actor=owner)
    assert inbox(tmp_path, vv["id"])["items"][0]["what"] == "lead"
    # Email: off without a server set up; on, only members with an email, never the writer.
    sent = []
    monkeypatch.setattr(alerts, "_SENT", sent)
    monkeypatch.delenv("OYU_SMTP_HOST", raising=False)
    entry = {"what": "comment", "who": "Dana Owner", "deal_name": d["name"], "text": "@Avery check the tax bill",
             "notify": [av["id"], vv["id"]]}
    assert alerts.alert(entry, team.members()) == 0 and sent == []
    monkeypatch.setenv("OYU_SMTP_HOST", "smtp.example.com")
    monkeypatch.setenv("OYU_SMTP_FROM", "deals@example.com")
    monkeypatch.setenv("OYU_PUBLIC_URL", "https://deals.example.com")
    assert alerts.alert(entry, team.members()) == 1
    msg = sent[0]
    assert msg["To"] == "avery@example.com" and msg["Subject"] == f"Dana Owner mentioned you on {d['name']}"
    body = msg.get_content()
    assert "@Avery check the tax bill" in body and "https://deals.example.com/deals" in body
    assert "$" not in body  # no numbers from the deal


def test_web_mentions_inbox_and_alerts(monkeypatch, tmp_path, book):
    monkeypatch.setenv(D.ENV, str(tmp_path))
    monkeypatch.delenv(D.DESKTOP_ENV, raising=False)
    monkeypatch.setenv("OYU_SMTP_HOST", "smtp.example.com")
    sent = []
    monkeypatch.setattr(alerts, "_SENT", sent)
    from oyu import web

    team = Team(tmp_path)
    owner, otok = team.init("Dana Owner")
    av, atok = team.invite(owner, "Avery Analyst", "editor", "avery@example.com")
    oc, ac = TestClient(web.app), TestClient(web.app)
    oc.post("/api/team/signin", data={"t": otok}, headers=H)
    ac.post("/api/team/signin", data={"t": atok}, headers=H)
    did = oc.post("/api/deals", files={"model": ("underwriting.xlsx", book)}, headers=H).json()["id"]
    oc.post(f"/api/deals/{did}/comments", data={"text": "@Avery can you take this one?"}, headers=H)
    oc.post(f"/api/deals/{did}", data={"lead": av["id"]}, headers=H)
    assert [m["Subject"] for m in sent] == ["Dana Owner mentioned you on Larkspur Flats (sample data)",
                                           "Dana Owner made you the lead on Larkspur Flats (sample data)"]
    box = ac.get("/api/inbox").json()
    assert box["unread"] == 2 and [i["what"] for i in box["items"]] == ["lead", "comment"]
    ac.post("/api/inbox/seen", headers=H)
    assert ac.get("/api/inbox").json()["unread"] == 0
    # The owner sets an email from the Team page; duplicates and junk are refused.
    assert oc.post(f"/api/team/members/{owner['id']}/email", data={"email": "Dana@Example.com"}, headers=H).json()["email"] == "dana@example.com"
    assert oc.post(f"/api/team/members/{owner['id']}/email", data={"email": "avery@example.com"}, headers=H).status_code == 422
    assert oc.post(f"/api/team/members/{owner['id']}/email", data={"email": "not an email"}, headers=H).status_code == 422
    assert ac.post(f"/api/team/members/{av['id']}/email", data={"email": "x@example.com"}, headers=H).status_code == 403
    with pytest.raises(TeamError, match="already on the team"):
        team.invite(owner, "Someone New", "viewer", "AVERY@example.com")


# ---------- Google / Microsoft sign-in ----------

def _jwt(claims: dict) -> str:
    enc = lambda d: base64.urlsafe_b64encode(json.dumps(d).encode()).rstrip(b"=").decode()  # noqa: E731
    return enc({"alg": "RS256"}) + "." + enc(claims) + ".sig"


@pytest.fixture
def sso_env(monkeypatch):
    monkeypatch.setenv("OYU_PUBLIC_URL", "https://deals.example.com")
    monkeypatch.setenv("OYU_GOOGLE_CLIENT_ID", "gid")
    monkeypatch.setenv("OYU_GOOGLE_CLIENT_SECRET", "gsecret")
    monkeypatch.setenv("OYU_MICROSOFT_CLIENT_ID", "mid")
    monkeypatch.setenv("OYU_MICROSOFT_CLIENT_SECRET", "msecret")
    monkeypatch.setenv("OYU_MICROSOFT_TENANT", TENANT)
    monkeypatch.delenv("OYU_GOOGLE_DOMAIN", raising=False)
    calls = []

    def fake_post(url, data):
        calls.append((url, data))
        return {"id_token": fake_post.token}

    monkeypatch.setattr(sso, "_post_form", fake_post)
    return fake_post, calls


def _begin(provider, key=b"k" * 32):
    url, cookie = sso.start(provider, key)
    q = parse_qs(urlsplit(url).query)
    return url, cookie, q["state"][0], q["nonce"][0], q


def test_sso_off_until_set_up(monkeypatch):
    for k in ("OYU_GOOGLE_CLIENT_ID", "OYU_MICROSOFT_CLIENT_ID", "OYU_PUBLIC_URL"):
        monkeypatch.delenv(k, raising=False)
    assert sso.enabled() == []
    monkeypatch.setenv("OYU_PUBLIC_URL", "https://deals.example.com")
    monkeypatch.setenv("OYU_MICROSOFT_CLIENT_ID", "mid")
    monkeypatch.setenv("OYU_MICROSOFT_CLIENT_SECRET", "s")
    monkeypatch.setenv("OYU_MICROSOFT_TENANT", "common")
    assert sso.enabled() == []  # "common" would let any tenant vouch for any email
    with pytest.raises(sso.SSOError):
        sso.start("microsoft", b"k")


def test_google_checks(sso_env):
    fake, calls = sso_env
    url, cookie, state, nonce, q = _begin("google")
    assert url.startswith("https://accounts.google.com/o/oauth2/v2/auth?")
    assert q["redirect_uri"] == ["https://deals.example.com/auth/google/callback"] and q["code_challenge_method"] == ["S256"]
    now = time.time()
    good = {"iss": "https://accounts.google.com", "aud": "gid", "exp": now + 300, "nonce": nonce,
            "email": "Avery@Example.com", "email_verified": True}
    fake.token = _jwt(good)
    assert sso.finish("google", b"k" * 32, cookie, state, "code1") == "avery@example.com"
    assert calls[-1][0] == "https://oauth2.googleapis.com/token" and calls[-1][1]["code_verifier"]
    bad = [({"aud": "other"}, "different app"), ({"iss": "https://evil.example"}, "outside your firm"),
           ({"exp": now - 1}, "expired"), ({"nonce": "x"}, "doesn't match"), ({"email_verified": False}, "verified")]
    for change, why in bad:
        fake.token = _jwt(good | change)
        with pytest.raises(sso.SSOError, match=why):
            sso.finish("google", b"k" * 32, cookie, state, "code1")
    fake.token = _jwt(good)
    with pytest.raises(sso.SSOError, match="doesn't match"):
        sso.finish("google", b"k" * 32, cookie, "other-state", "code1")
    with pytest.raises(sso.SSOError, match="can't be checked"):
        sso.finish("google", b"z" * 32, cookie, state, "code1")  # cookie signed with another key
    with pytest.raises(sso.SSOError, match="expired"):
        sso.finish("google", b"k" * 32, cookie, state, "code1", now=now + sso.STATE_SECONDS + 5)


def test_google_domain_and_microsoft_tenant(sso_env, monkeypatch):
    fake, _ = sso_env
    monkeypatch.setenv("OYU_GOOGLE_DOMAIN", "example.com")
    _, cookie, state, nonce, q = _begin("google")
    assert q["hd"] == ["example.com"]
    fake.token = _jwt({"iss": "accounts.google.com", "aud": "gid", "exp": time.time() + 60, "nonce": nonce,
                       "email": "x@gmail.com", "email_verified": True, "hd": ""})
    with pytest.raises(sso.SSOError, match="example.com account"):
        sso.finish("google", b"k" * 32, cookie, state, "c")
    url, cookie, state, nonce, _ = _begin("microsoft")
    assert url.startswith(f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/authorize?")
    good = {"iss": f"https://login.microsoftonline.com/{TENANT}/v2.0", "aud": "mid", "exp": time.time() + 60,
            "nonce": nonce, "tid": TENANT, "preferred_username": "Avery@Example.com"}
    fake.token = _jwt(good)
    assert sso.finish("microsoft", b"k" * 32, cookie, state, "c") == "avery@example.com"
    fake.token = _jwt(good | {"tid": "99999999-2222-3333-4444-555555555555"})
    with pytest.raises(sso.SSOError, match="outside your firm"):
        sso.finish("microsoft", b"k" * 32, cookie, state, "c")


def test_web_sso_signs_in_only_people_on_the_team(sso_env, monkeypatch, tmp_path):
    fake, _ = sso_env
    monkeypatch.setenv(D.ENV, str(tmp_path))
    monkeypatch.delenv(D.DESKTOP_ENV, raising=False)
    from oyu import web

    team = Team(tmp_path)
    owner, _ = team.init("Dana Owner")
    team.invite(owner, "Avery Analyst", "editor", "avery@example.com")
    c = TestClient(web.app, base_url="https://deals.example.com")
    page = c.get("/signin").text
    assert "Sign in with Google" in page and "Sign in with Microsoft" in page
    r = c.get("/auth/google/start", follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"].startswith("https://accounts.google.com/")
    q = parse_qs(urlsplit(r.headers["location"]).query)
    claims = {"iss": "https://accounts.google.com", "aud": "gid", "exp": time.time() + 60, "nonce": q["nonce"][0],
              "email": "stranger@example.com", "email_verified": True}
    fake.token = _jwt(claims)
    r = c.get(f"/auth/google/callback?state={q['state'][0]}&code=c1", follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"].startswith("/signin?e=")
    assert "isn%27t%20on%20this%20team" in r.headers["location"] or "isn't on this team" in r.headers["location"]
    assert c.get("/api/deals").status_code == 401
    # Start again (the failed attempt's cookie is gone), now as Avery.
    r = c.get("/auth/google/start", follow_redirects=False)
    q = parse_qs(urlsplit(r.headers["location"]).query)
    fake.token = _jwt(claims | {"email": "Avery@example.com", "nonce": q["nonce"][0]})
    r = c.get(f"/auth/google/callback?state={q['state'][0]}&code=c2", follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"] == "/deals"
    assert c.get("/api/deals").json()["me"]["name"] == "Avery Analyst"
    acts = Workspace(tmp_path).activity()
    assert acts[0]["detail"] == "signed in for the first time (with Google)"
    # Cancelled at Google: back to sign-in with a plain reason.
    r = c.get("/auth/google/callback?error=access_denied", follow_redirects=False)
    assert "cancelled" in r.headers["location"]


def test_page_scripts_parse(tmp_path):
    """Every page script in the team and deals pages is valid JavaScript (a bad quote once broke the Team page)."""
    import shutil
    import subprocess

    node = shutil.which("node")
    if not node:
        pytest.skip("needs node")
    from oyu import web

    for name in ("TEAM_PAGE", "DEALS_PAGE", "SIGNIN_JS", "SETUP_PAGE"):
        for i, js in enumerate(getattr(web, name).split("<script>")[1:]):
            f = tmp_path / f"{name}{i}.js"
            f.write_text(js.split("</script>")[0])
            r = subprocess.run([node, "--check", str(f)], capture_output=True, text=True)
            assert r.returncode == 0, (name, r.stderr)
