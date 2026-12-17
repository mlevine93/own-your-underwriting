"""Teams on a shared workspace (oyu/team.py, oyu/wslock.py, the team parts of oyu/deals.py and oyu/web.py).

What must hold:
- No team.json = everything works exactly as the one-person workspace did (no sign-in, every action allowed).
- With a team, nothing but /signin and /health answers without a signed-in member.
- Roles: owner does everything; editor saves and changes deals but can't delete them or manage people; viewer reads,
  downloads, compares and comments only. The server enforces this, not just the page.
- Sign-in links work once, expire, are previewable without being used up, and only their hashes are stored.
- Every change carries the name of the person who made it, in the deal and in activity.jsonl.
- Two people saving at the same time never lose a change (the workspace lock).
Expected numbers come from samples/expected.json, never from running the code.
"""

from __future__ import annotations

import json
import threading
from datetime import UTC, datetime, timedelta
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from oyu import deals as D
from oyu import team as T
from oyu.deals import Workspace
from oyu.team import NotAllowed, Team, TeamError

try:
    from test_report import larkspur_book
except ImportError:  # pragma: no cover
    from tests.test_report import larkspur_book

ROOT = Path(__file__).parent.parent
EXPECTED = json.loads((ROOT / "samples" / "expected.json").read_text())
H = {"X-OYU-Deals": "1"}


@pytest.fixture(scope="module")
def book() -> bytes:
    return larkspur_book()


def _token(link: str) -> str:
    return link.split("t=", 1)[1]


# ---------- the team file ----------

def test_init_invite_redeem_and_hashes_only(tmp_path):
    team = Team(tmp_path)
    owner, tok = team.init("Dana Owner", firm="Example Capital")
    assert owner["role"] == "owner" and not owner["joined"]
    with pytest.raises(TeamError):
        team.init("Someone Else")  # one team per workspace
    assert team.link_owner(tok)["name"] == "Dana Owner"  # opening the link shows whose it is...
    assert team.link_owner(tok)["name"] == "Dana Owner"  # ...and doesn't use it up
    me, session = team.redeem(tok)
    assert me["joined"] and team.session(session)["id"] == owner["id"]
    with pytest.raises(TeamError, match="used or is too old"):
        team.redeem(tok)  # works once
    raw = (tmp_path / "team.json").read_text()
    assert tok not in raw and session not in raw  # only hashes are kept
    assert T._hash(session) in raw


def test_links_expire_and_new_link_replaces_old(tmp_path):
    team = Team(tmp_path)
    owner, _ = team.init("Dana Owner")
    m, first = team.invite(owner, "Avery Analyst", "editor")
    second = team.new_link(owner, m["id"])
    with pytest.raises(TeamError):
        team.redeem(first)  # one live link per person
    data = json.loads(team.path.read_text())
    for x in data["links"]:
        x["expires_at"] = (datetime.now(UTC) - timedelta(seconds=1)).isoformat()
    team.path.write_text(json.dumps(data))
    assert team.link_owner(second) is None
    with pytest.raises(TeamError):
        team.redeem(second)


def test_roles_and_last_owner(tmp_path):
    team = Team(tmp_path)
    owner, _ = team.init("Dana Owner")
    ed, _ = team.invite(owner, "Avery Analyst", "editor")
    with pytest.raises(NotAllowed):
        team.invite(ed, "Not Allowed", "viewer")  # editors can't add people
    with pytest.raises(TeamError, match="already on the team"):
        team.invite(owner, "avery analyst", "viewer")
    with pytest.raises(TeamError, match="at least one owner"):
        team.set_role(owner, owner["id"], "editor")
    with pytest.raises(TeamError, match="at least one owner"):
        team.remove(owner, owner["id"])
    assert team.set_role(owner, ed["id"], "owner")["role"] == "owner"
    assert team.set_role(owner, owner["id"], "viewer")["role"] == "viewer"  # fine now: Avery is an owner
    assert T.can(None, "delete")  # no team: one person, everything allowed
    assert T.CAN["viewer"] == {"view", "comment"}
    assert T.CAN["editor"] == {"view", "comment", "edit"}


def test_removed_member_is_signed_out_at_once(tmp_path):
    team = Team(tmp_path)
    owner, _ = team.init("Dana Owner")
    m, tok = team.invite(owner, "Avery Analyst", "viewer")
    _, session = team.redeem(tok)
    assert team.session(session)
    team.remove(owner, m["id"])
    assert team.session(session) is None


# ---------- deals with people on them ----------

def test_changes_carry_who_made_them(tmp_path, book):
    team = Team(tmp_path)
    owner, _ = team.init("Dana Owner")
    ed, _ = team.invite(owner, "Avery Analyst", "editor")
    ws = Workspace(tmp_path)
    d = ws.save(book, "underwriting.xlsx", actor=ed)
    assert d["lead"] == ed["id"] and d["latest"]["saved_by"] == "Avery Analyst" and d["comments"] == []
    assert d["latest"]["figs"]["units"]["value"] == EXPECTED["rent_roll"]["total_units"]
    ws.update(d["id"], stage="underwriting", actor=ed)
    ws.update(d["id"], lead=owner["id"], lead_name=owner["name"], actor=ed)
    ws.comment(d["id"], "Taxes look low for a sale.", actor=owner)
    d = ws.save(book, "underwriting.xlsx", deal_id=d["id"], actor=owner)
    assert d["latest"]["n"] == 2 and d["latest"]["saved_by"] == "Dana Owner" and d["lead"] == owner["id"]
    acts = ws.activity(d["id"])
    assert [(a["who"], a["what"]) for a in acts] == [
        ("Dana Owner", "version_saved"), ("Dana Owner", "comment"), ("Avery Analyst", "lead"),
        ("Avery Analyst", "stage"), ("Avery Analyst", "deal_saved")]
    assert acts[3]["detail"] == "moved it from Screening to Underwriting"
    assert acts[2]["detail"] == "made Dana Owner the lead"
    # No-op changes leave no history line.
    ws.update(d["id"], stage="underwriting", actor=ed)
    assert len(ws.activity(d["id"])) == 5
    # The team-wide feed has the team's own lines too, newest first.
    assert ws.activity()[-1]["what"] == "team_created"


def test_comments_own_or_owner(tmp_path, book):
    team = Team(tmp_path)
    owner, _ = team.init("Dana Owner")
    v, _ = team.invite(owner, "Vic Viewer", "viewer")
    ws = Workspace(tmp_path)
    d = ws.save(book, "underwriting.xlsx", actor=owner)
    d = ws.comment(d["id"], "  Check the bad debt.  ", actor=v)
    c = d["comments"][0]
    assert c["text"] == "Check the bad debt." and c["who"] == "Vic Viewer"
    with pytest.raises(D.WorkspaceError):
        ws.comment(d["id"], "   ", actor=v)
    with pytest.raises(D.WorkspaceError):
        ws.comment(d["id"], "x" * (D.MAX_COMMENT + 1), actor=v)
    d2 = ws.comment(d["id"], "Owner note", actor=owner)
    oc = d2["comments"][1]
    with pytest.raises(D.WorkspaceError, match="only your own"):
        ws.delete_comment(d["id"], oc["id"], actor=v, any_comment=False)
    ws.delete_comment(d["id"], c["id"], actor=v, any_comment=False)
    d3 = ws.delete_comment(d["id"], oc["id"], actor=owner, any_comment=True)
    assert d3["comments"] == []


def test_two_people_saving_at_once_lose_nothing(tmp_path, book):
    ws = Workspace(tmp_path)
    d = ws.save(book, "underwriting.xlsx")
    errors = []

    def work(i):
        try:
            if i % 2:
                ws.comment(d["id"], f"comment {i}", actor={"id": f"{i:08x}", "name": f"P{i}"})
            else:
                ws.save(book, "underwriting.xlsx", deal_id=d["id"], actor={"id": f"{i:08x}", "name": f"P{i}"})
        except Exception as e:  # pragma: no cover
            errors.append(e)

    threads = [threading.Thread(target=work, args=(i,)) for i in range(12)]
    [t.start() for t in threads]
    [t.join() for t in threads]
    assert not errors
    d = ws.get(d["id"])
    assert len(d["comments"]) == 6
    assert [v["n"] for v in d["versions"]] == list(range(1, 8))  # v1 + six new versions, none lost, none repeated
    assert all((tmp_path / "deals" / d["id"] / f"v{n}.xlsx").exists() for n in range(1, 8))
    assert len(ws.activity(d["id"], limit=100)) == 13


def test_old_deals_files_still_read(tmp_path, book):
    """deals.json written before teams (no lead, no comments) loads and takes the new fields."""
    ws = Workspace(tmp_path)
    d = ws.save(book, "underwriting.xlsx")
    data = json.loads((tmp_path / "deals.json").read_text())
    for x in data["deals"]:
        x.pop("lead"), x.pop("comments"), x.pop("created_by")
    (tmp_path / "deals.json").write_text(json.dumps(data))
    got = ws.get(d["id"])
    assert got["lead"] == "" and got["comments"] == []
    assert ws.comment(d["id"], "still works")["comments"][0]["text"] == "still works"


# ---------- the web app ----------

@pytest.fixture
def server(monkeypatch, tmp_path):
    monkeypatch.setenv(D.ENV, str(tmp_path))
    monkeypatch.delenv(D.DESKTOP_ENV, raising=False)
    from oyu import web

    team = Team(tmp_path)
    owner, tok = team.init("Dana Owner", firm="Example Capital")
    return web, team, owner, tok


def _client(web, tok=None):
    c = TestClient(web.app, base_url="https://testserver")
    if tok:
        r = c.post("/api/team/signin", data={"t": tok}, headers=H)
        assert r.status_code == 200, r.text
    return c


def test_web_needs_sign_in_with_a_team(server):
    web, team, owner, tok = server
    c = _client(web)
    assert c.get("/health").status_code == 200
    r = c.get("/deals", follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"] == "/signin"
    r = c.get("/", follow_redirects=False)
    assert r.status_code == 303
    for path in ("/api/deals", "/api/team", "/api/deals.csv"):
        assert c.get(path).status_code == 401, path
    assert c.post("/api/review", files={}).status_code == 401
    # Opening the link shows the name and a button; it doesn't sign in or use the link up.
    page = c.get(f"/signin?t={tok}").text
    assert "Sign in as Dana Owner" in page and 'name="referrer" content="no-referrer"' in page
    assert c.get("/api/deals").status_code == 401
    assert "used or is too old" in c.get("/signin?t=nope").text
    # The sign-in itself needs the app's header (a form on another site can't sign someone in).
    assert c.post("/api/team/signin", data={"t": tok}).status_code == 403
    r = c.post("/api/team/signin", data={"t": tok}, headers=H)
    assert r.status_code == 200
    ck = r.headers["set-cookie"].lower()
    assert "httponly" in ck and "samesite=lax" in ck and "secure" in ck
    assert c.get("/api/deals").json()["me"]["name"] == "Dana Owner"
    assert "Signed in as Dana Owner" in c.get("/").text
    c.post("/api/team/signout", headers=H)
    assert c.get("/api/deals").status_code == 401


def test_web_roles_are_enforced_by_the_server(server, book):
    web, team, owner, tok = server
    oc = _client(web, tok)
    r = oc.post("/api/team/invite", data={"name": "Avery Analyst", "role": "editor", "email": "avery@example.com"}, headers=H)
    assert r.status_code == 200
    ed_link = r.json()["link"]
    assert ed_link.startswith("https://testserver/signin?t=")
    vr = oc.post("/api/team/invite", data={"name": "Vic Viewer", "role": "viewer"}, headers=H).json()
    ec, vc = _client(web, _token(ed_link)), _client(web, _token(vr["link"]))

    # Editor saves a deal; viewer can't.
    files = {"model": ("underwriting.xlsx", book)}
    assert vc.post("/api/deals", files=files, headers=H).status_code == 403
    d = ec.post("/api/deals", files=files, headers=H).json()
    assert d["latest"]["saved_by"] == "Avery Analyst"
    did = d["id"]
    # Viewer reads, downloads, comments; can't move, rename or delete.
    lst = vc.get("/api/deals").json()
    assert lst["can"] == ["comment", "view"] and lst["deals"][0]["lead_name"] == "Avery Analyst"
    assert vc.get(f"/api/deals/{did}/workbook").content == book
    assert vc.post(f"/api/deals/{did}", data={"stage": "loi"}, headers=H).status_code == 403
    assert vc.post(f"/api/deals/{did}/comments", data={"text": "Looks thin on parking."}, headers=H).status_code == 200
    # Editor moves it and sets the lead; can't delete or manage people.
    assert ec.post(f"/api/deals/{did}", data={"stage": "loi", "lead": owner["id"]}, headers=H).json()["lead"] == owner["id"]
    assert ec.post(f"/api/deals/{did}", data={"lead": "deadbeef"}, headers=H).status_code == 422  # not on the team
    assert ec.post(f"/api/deals/{did}/delete", headers=H).status_code == 403
    assert ec.post("/api/team/invite", data={"name": "X Y"}, headers=H).status_code == 403
    vid = vr["member"]["id"]
    assert ec.post(f"/api/team/members/{vid}", data={"role": "owner"}, headers=H).status_code == 403
    # Editor can't delete the viewer's comment; the owner can.
    cid = ec.get("/api/deals").json()["deals"][0]["comments"][0]["id"]
    assert ec.post(f"/api/deals/{did}/comments/{cid}/delete", headers=H).status_code == 422
    assert oc.post(f"/api/deals/{did}/comments/{cid}/delete", headers=H).status_code == 200
    # History names each person.
    hist = oc.get(f"/api/deals/{did}/activity").json()["activity"]
    assert [(a["who"], a["what"]) for a in hist] == [
        ("Dana Owner", "comment_deleted"), ("Avery Analyst", "lead"), ("Avery Analyst", "stage"),
        ("Vic Viewer", "comment"), ("Avery Analyst", "deal_saved")]
    assert hist[0]["detail"] == "deleted a comment by Vic Viewer"
    # Owner promotes the viewer, then removes them: signed out at once.
    assert oc.post(f"/api/team/members/{vid}", data={"role": "editor"}, headers=H).json()["role"] == "editor"
    assert oc.post(f"/api/team/members/{vid}/remove", headers=H).status_code == 200
    assert vc.get("/api/deals").status_code == 401
    assert oc.post(f"/api/team/members/{owner['id']}/remove", headers=H).status_code == 422  # not yourself
    # Owner deletes the deal.
    assert oc.post(f"/api/deals/{did}/delete", headers=H).status_code == 200
    assert oc.get("/api/team").json()["activity"][0]["what"] == "deal_deleted"
    # The team page and the deals page render.
    assert "Add someone" in oc.get("/team").text
    assert "Recent activity" in oc.get("/deals").text


def test_no_team_works_as_before(monkeypatch, tmp_path, book):
    monkeypatch.setenv(D.ENV, str(tmp_path))
    from oyu import web

    c = TestClient(web.app)
    d = c.post("/api/deals", files={"model": ("underwriting.xlsx", book)}, headers=H).json()
    j = c.get("/api/deals").json()
    assert j["me"] is None and j["team"] is None and j["can"] == ["comment", "delete", "edit", "manage", "view"]
    assert c.post(f"/api/deals/{d['id']}/comments", data={"text": "note to self"}, headers=H).status_code == 200
    assert c.post(f"/api/deals/{d['id']}", data={"lead": "abcdef12"}, headers=H).status_code == 422  # no team, no lead
    assert c.get("/api/team").status_code == 404
    assert "has no team yet" in c.get("/team").text
    assert c.post(f"/api/deals/{d['id']}/delete", headers=H).status_code == 200


def test_cli(tmp_path, capsys):
    assert T.main(["--workspace", str(tmp_path), "--url", "https://deals.example.com/", "init", "--owner", "Dana Owner"]) == 0
    out = capsys.readouterr().out
    assert "https://deals.example.com/signin?t=" in out
    assert T.main(["--workspace", str(tmp_path), "add", "Avery Analyst", "--role", "editor"]) == 0
    assert "/signin?t=" in capsys.readouterr().out
    assert T.main(["--workspace", str(tmp_path), "list"]) == 0
    out = capsys.readouterr().out
    assert "Avery Analyst  [Editor]" in out and "hasn't signed in yet" in out
    assert T.main(["--workspace", str(tmp_path), "role", "avery analyst", "viewer"]) == 0
    assert T.main(["--workspace", str(tmp_path), "link", "Avery Analyst"]) == 0
    assert T.main(["--workspace", str(tmp_path), "remove", "Dana Owner"]) == 1  # last owner
    assert "at least one owner" in capsys.readouterr().err
    assert T.main(["--workspace", str(tmp_path), "remove", "Avery Analyst"]) == 0
    assert [m["name"] for m in Team(tmp_path).members()] == ["Dana Owner"]


def test_saved_deals_without_a_team_stay_on_this_computer(monkeypatch, tmp_path):
    """No team = no sign-in, so the deal routes answer only on this computer. The stateless tool still works remotely."""
    monkeypatch.setenv(D.ENV, str(tmp_path))
    from oyu import web

    remote = TestClient(web.app, client=("10.0.0.5", 50000))
    for path in ("/deals", "/api/deals", "/api/deals.csv"):
        r = remote.get(path)
        assert r.status_code == 403 and "need a team" in r.json()["detail"], path
    assert remote.get("/").status_code == 200 and remote.get("/health").status_code == 200
    local = TestClient(web.app, client=("127.0.0.1", 50000))
    assert local.get("/api/deals").status_code == 200
    # With a team, a remote browser signs in like anyone else.
    _, tok = Team(tmp_path).init("Dana Owner")
    assert remote.get("/api/deals").status_code == 401
    assert remote.post("/api/team/signin", data={"t": tok}, headers=H).status_code == 200
    assert remote.get("/api/deals").status_code == 200
