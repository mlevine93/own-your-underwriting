"""Teams: several people sharing one workspace of saved deals, each with a role.

Off unless the workspace folder has a team.json (made by `oyu-team init`). With no team the deals page works as
before, for whoever runs the app. With a team, the self-host server asks everyone to sign in first, and each change
to a deal is recorded with the name of the person who made it (oyu/deals.py, activity.jsonl).

    <workspace>/team.json    the firm name, members, their roles, and (hashed) sign-in links and sessions

Roles:
    owner   everything: invite people, change roles, remove people, delete deals
    editor  save deals and versions, change stage, name, notes and lead, comment
    viewer  see deals, download workbooks, compare, export, comment

Sign-in works with links, not passwords. The owner makes a link for a person and sends it to them however they like
(email, Teams, Slack); this app sends no email. A link works once, within LINK_DAYS days, and only after the person
presses "Sign in" on the page it opens (so a chat app previewing the link doesn't use it up). Signing in gives that
browser a session cookie for SESSION_DAYS days. Only SHA-256 hashes of links and sessions are stored, so a copy of
team.json can't be used to sign in.

No web framework here: the web app (oyu/web.py) and the command line (`oyu-team`) both use this module.
"""

from __future__ import annotations

import hashlib
import json
import os
import secrets
import tempfile
from datetime import UTC, datetime, timedelta
from pathlib import Path

from .wslock import locked

TEAM_FILE = "team.json"
FORMAT = 1
ROLES: list[tuple[str, str]] = [("owner", "Owner"), ("editor", "Editor"), ("viewer", "Viewer")]
ROLE_NAMES = dict(ROLES)
LINK_DAYS = 7
SESSION_DAYS = 30
SEEN_EVERY = timedelta(minutes=10)  # write last_seen at most this often, not on every request
MAX_MEMBERS = 200
MAX_NAME = 80

# What each role may do. The web app checks these on every change; the page only hides what you can't use.
CAN: dict[str, set[str]] = {
    "owner": {"view", "comment", "edit", "delete", "manage"},
    "editor": {"view", "comment", "edit"},
    "viewer": {"view", "comment"},
}
NEEDS = {"comment": "comment", "edit": "save or change deals", "delete": "delete deals", "manage": "manage the team"}


class TeamError(ValueError):
    """Something the user can fix (unknown person, last owner, bad role). The message says what."""


class NotAllowed(TeamError):
    """Signed in, but this role can't do that."""


def _now() -> datetime:
    return datetime.now(UTC).replace(microsecond=0)


def _iso(t: datetime) -> str:
    return t.isoformat()


def _hash(token: str) -> str:
    return hashlib.sha256(token.encode()).hexdigest()


def _clean(name: str | None) -> str:
    return " ".join((name or "").split())[:MAX_NAME]


def _role(role: str | None) -> str:
    r = (role or "").strip().lower()
    if r not in ROLE_NAMES:
        raise TeamError(f"Pick a role: {', '.join(ROLE_NAMES.values())}.")
    return r


def can(member: dict | None, action: str) -> bool:
    """None = no team (one person on their own computer): they can do everything."""
    if member is None:
        return True
    return action in CAN.get(member.get("role", ""), set())


def require(member: dict | None, action: str) -> None:
    if not can(member, action):
        role = ROLE_NAMES.get((member or {}).get("role", ""), "This role")
        raise NotAllowed(f"{role}s can't {NEEDS.get(action, action)}. Ask your team's owner if you need to.")


def public(m: dict) -> dict:
    """A member as the page sees them: no hashes, no sessions."""
    return {"id": m["id"], "name": m["name"], "email": m.get("email", ""), "role": m["role"],
            "role_name": ROLE_NAMES.get(m["role"], m["role"]), "joined": bool(m.get("joined_at")),
            "joined_at": m.get("joined_at"), "last_seen": m.get("last_seen"), "added_at": m.get("added_at")}


class Team:
    """The team that shares one workspace folder."""

    def __init__(self, root: str | os.PathLike):
        self.root = Path(root).expanduser()
        self.path = self.root / TEAM_FILE

    def exists(self) -> bool:
        return self.path.exists()

    # -- storage

    def _load(self) -> dict:
        if not self.path.exists():
            raise TeamError("This workspace has no team. Make one with: oyu-team init --owner \"Your Name\".")
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as e:
            raise TeamError(f"{self.path} can't be read ({type(e).__name__}). Nothing was changed.") from None
        if not isinstance(data, dict) or not isinstance(data.get("members"), list):
            raise TeamError(f"{self.path} isn't a team file this version understands. Nothing was changed.")
        data.setdefault("links", [])
        return data

    def _save(self, data: dict) -> None:
        now = _now()
        data["links"] = [x for x in data["links"] if datetime.fromisoformat(x["expires_at"]) > now]
        for m in data["members"]:
            m["sessions"] = [s for s in m.get("sessions", []) if datetime.fromisoformat(s["expires_at"]) > now]
        fd, tmp = tempfile.mkstemp(dir=self.root, prefix=".team-", suffix=".json")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
            os.replace(tmp, self.path)
        except BaseException:
            if os.path.exists(tmp):
                os.unlink(tmp)
            raise

    @staticmethod
    def _find(data: dict, member_id: str) -> dict:
        for m in data["members"]:
            if m["id"] == member_id:
                return m
        raise TeamError("Unknown person. They may have been removed.")

    def _log(self, actor: dict | None, what: str, detail: str) -> None:
        from .deals import log_activity

        log_activity(self.root, actor, what, detail)

    @staticmethod
    def _link(data: dict, member: dict, by: dict | None) -> str:
        token = secrets.token_urlsafe(32)
        now = _now()
        data["links"] = [x for x in data["links"] if x["member_id"] != member["id"]]  # one live link per person
        data["links"].append({"hash": _hash(token), "member_id": member["id"], "created_at": _iso(now),
                              "expires_at": _iso(now + timedelta(days=LINK_DAYS)), "created_by": (by or {}).get("id")})
        return token

    # -- reading

    def info(self) -> dict:
        data = self._load()
        return {"firm": data.get("firm", ""), "members": [public(m) for m in data["members"]]}

    def members(self) -> list[dict]:
        return self.info()["members"]

    def member(self, member_id: str) -> dict:
        return public(self._find(self._load(), member_id))

    def by_name(self, who: str) -> dict:
        """A member by id, exact name or email (case ignored), for the command line."""
        w = (who or "").strip().lower()
        hits = [m for m in self.members() if w in (m["id"], m["name"].lower(), (m["email"] or "").lower())]
        if len(hits) != 1:
            raise TeamError(f"No one called '{who}'." if not hits else f"More than one person matches '{who}'. Use their id.")
        return hits[0]

    def link_owner(self, token: str) -> dict | None:
        """Who a sign-in link is for (to show their name before they press Sign in), or None if it's used up or old."""
        if not token or not self.exists():
            return None
        data = self._load()
        h, now = _hash(token), _now()
        for x in data["links"]:
            if secrets.compare_digest(x["hash"], h) and datetime.fromisoformat(x["expires_at"]) > now:
                try:
                    return public(self._find(data, x["member_id"]))
                except TeamError:
                    return None
        return None

    def session(self, token: str | None) -> dict | None:
        """The signed-in member for a session cookie, or None."""
        if not token or not self.exists():
            return None
        h, now = _hash(token), _now()
        data = self._load()
        for m in data["members"]:
            for s in m.get("sessions", []):
                if secrets.compare_digest(s["hash"], h) and datetime.fromisoformat(s["expires_at"]) > now:
                    seen = m.get("last_seen")
                    if not seen or now - datetime.fromisoformat(seen) > SEEN_EVERY:
                        with locked(self.root):
                            fresh = self._load()
                            try:
                                fm = self._find(fresh, m["id"])
                                fm["last_seen"] = _iso(now)
                                self._save(fresh)
                            except TeamError:
                                return None
                    return public(m)
        return None

    # -- changing

    def init(self, owner_name: str, firm: str = "", email: str = "") -> tuple[dict, str]:
        """Make the team with its first owner. Returns (owner, their one-time sign-in link token)."""
        name = _clean(owner_name)
        if not name:
            raise TeamError("Give the owner's name.")
        with locked(self.root):
            if self.exists():
                raise TeamError(f"This workspace already has a team ({self.path}).")
            now = _now()
            m = {"id": secrets.token_hex(4), "name": name, "email": _clean(email).lower(), "role": "owner", "added_at": _iso(now),
                 "added_by": None, "joined_at": None, "last_seen": None, "sessions": []}
            data = {"format": FORMAT, "firm": _clean(firm), "created_at": _iso(now), "members": [m], "links": []}
            token = self._link(data, m, None)
            self._save(data)
            self._log(public(m), "team_created", f"made the team{' for ' + data['firm'] if data['firm'] else ''}")
            return public(m), token

    def invite(self, by: dict | None, name: str, role: str = "viewer", email: str = "") -> tuple[dict, str]:
        """Add a person with a role. Returns (member, their one-time sign-in link token)."""
        require(by, "manage")
        name, role = _clean(name), _role(role)
        if not name:
            raise TeamError("Give the person's name.")
        with locked(self.root):
            data = self._load()
            if len(data["members"]) >= MAX_MEMBERS:
                raise TeamError(f"A team can have up to {MAX_MEMBERS} people.")
            email = _clean(email).lower()
            if email and any((m.get("email") or "").lower() == email for m in data["members"]):
                raise TeamError(f"{email} is already on the team.")
            if any(m["name"].lower() == name.lower() for m in data["members"]):
                raise TeamError(f"{name} is already on the team. Make them a new sign-in link instead.")
            ids = {m["id"] for m in data["members"]}
            mid = secrets.token_hex(4)
            while mid in ids:
                mid = secrets.token_hex(4)
            m = {"id": mid, "name": name, "email": email, "role": role, "added_at": _iso(_now()),
                 "added_by": (by or {}).get("id"), "joined_at": None, "last_seen": None, "sessions": []}
            data["members"].append(m)
            token = self._link(data, m, by)
            self._save(data)
        self._log(by, "member_invited", f"added {name} as {ROLE_NAMES[role].lower()}")
        return public(m), token

    def new_link(self, by: dict | None, member_id: str) -> str:
        """A fresh one-time sign-in link for a member (an older unused link stops working)."""
        require(by, "manage")
        with locked(self.root):
            data = self._load()
            m = self._find(data, member_id)
            token = self._link(data, m, by)
            self._save(data)
        self._log(by, "link_made", f"made a new sign-in link for {m['name']}")
        return token

    def redeem(self, token: str) -> tuple[dict, str]:
        """Use a sign-in link: returns (member, session token). The link stops working."""
        h, now = _hash(token or ""), _now()
        with locked(self.root):
            data = self._load()
            link = next((x for x in data["links"] if secrets.compare_digest(x["hash"], h)), None)
            if link is None or datetime.fromisoformat(link["expires_at"]) <= now:
                raise TeamError("This sign-in link has been used or is too old. Ask your team's owner for a new one.")
            data["links"].remove(link)
            m = self._find(data, link["member_id"])
            first, session = self._new_session(m)
            self._save(data)
        if first:
            self._log(public(m), "member_joined", "signed in for the first time")
        return public(m), session

    @staticmethod
    def _new_session(m: dict) -> tuple[bool, str]:
        now = _now()
        first = not m.get("joined_at")
        session = secrets.token_urlsafe(32)
        m.setdefault("sessions", []).append({"hash": _hash(session), "created_at": _iso(now),
                                             "expires_at": _iso(now + timedelta(days=SESSION_DAYS))})
        m["joined_at"] = m.get("joined_at") or _iso(now)
        m["last_seen"] = _iso(now)
        return first, session

    def sign_in(self, member_id: str, how: str) -> tuple[dict, str]:
        """A session for a member the caller has already checked (Google / Microsoft sign-in by email, or the owner at
        the desktop app's own computer). `how` goes in the history the first time."""
        with locked(self.root):
            data = self._load()
            m = self._find(data, member_id)
            first, session = self._new_session(m)
            self._save(data)
        if first:
            self._log(public(m), "member_joined", f"signed in for the first time ({how})")
        return public(m), session

    def by_email(self, email: str) -> dict | None:
        """The one member with this email (case ignored), or None. Used by Google / Microsoft sign-in."""
        e = (email or "").strip().lower()
        if not e or "@" not in e:
            return None
        hits = [m for m in self.members() if (m["email"] or "").strip().lower() == e]
        return hits[0] if len(hits) == 1 else None

    def mark_seen(self, member_id: str) -> str:
        """Everything in this person's inbox up to now counts as read. Returns the time."""
        with locked(self.root):
            data = self._load()
            m = self._find(data, member_id)
            m["inbox_seen_at"] = _iso(_now())
            self._save(data)
            return m["inbox_seen_at"]

    def inbox_seen(self, member_id: str) -> str:
        try:
            return self._find(self._load(), member_id).get("inbox_seen_at") or ""
        except TeamError:
            return ""

    def secret(self) -> bytes:
        """A random key kept in team.json, for signing the short-lived Google / Microsoft sign-in cookie."""
        with locked(self.root):
            data = self._load()
            if not data.get("key"):
                data["key"] = secrets.token_hex(32)
                self._save(data)
            return bytes.fromhex(data["key"])

    def sign_out(self, token: str | None) -> None:
        if not token:
            return
        h = _hash(token)
        with locked(self.root):
            data = self._load()
            for m in data["members"]:
                m["sessions"] = [s for s in m.get("sessions", []) if not secrets.compare_digest(s["hash"], h)]
            self._save(data)

    def set_role(self, by: dict | None, member_id: str, role: str) -> dict:
        require(by, "manage")
        role = _role(role)
        with locked(self.root):
            data = self._load()
            m = self._find(data, member_id)
            if m["role"] == "owner" and role != "owner" and sum(x["role"] == "owner" for x in data["members"]) == 1:
                raise TeamError("A team needs at least one owner. Make someone else an owner first.")
            old, m["role"] = m["role"], role
            self._save(data)
        if old != role:
            self._log(by, "role_changed", f"changed {m['name']} from {ROLE_NAMES[old].lower()} to {ROLE_NAMES[role].lower()}")
        return public(m)

    def set_email(self, by: dict | None, member_id: str, email: str) -> dict:
        """Owners set a person's work email (used for alerts and Google / Microsoft sign-in). Blank clears it."""
        require(by, "manage")
        email = _clean(email).lower()
        if email and ("@" not in email or " " in email):
            raise TeamError("That doesn't look like an email address.")
        with locked(self.root):
            data = self._load()
            m = self._find(data, member_id)
            if email and any(x is not m and (x.get("email") or "").lower() == email for x in data["members"]):
                raise TeamError(f"{email} is already someone else's on this team.")
            old, m["email"] = m.get("email", ""), email
            self._save(data)
        if old != email:
            self._log(by, "email_changed", f"set {m['name']}'s email" if email else f"cleared {m['name']}'s email")
        return public(m)

    def remove(self, by: dict | None, member_id: str) -> None:
        """Take a person off the team: their sessions and links stop working at once. Their comments and history stay."""
        require(by, "manage")
        with locked(self.root):
            data = self._load()
            m = self._find(data, member_id)
            if m["role"] == "owner" and sum(x["role"] == "owner" for x in data["members"]) == 1:
                raise TeamError("A team needs at least one owner. Make someone else an owner first.")
            data["members"].remove(m)
            data["links"] = [x for x in data["links"] if x["member_id"] != member_id]
            self._save(data)
        self._log(by, "member_removed", f"removed {m['name']} from the team")


# ---------------------------------------------------------------- command line


def main(argv: list[str] | None = None) -> int:
    """oyu-team: make a team for a workspace, add people, make sign-in links, change roles."""
    import argparse
    import sys

    from .deals import ENV, workspace_from_env

    p = argparse.ArgumentParser(prog="oyu-team", description="Share a workspace of saved deals with your team. Run the "
                                "web app on one computer or server everyone can reach; each person signs in with a link.")
    p.add_argument("--workspace", help=f"workspace folder (or set {ENV})")
    p.add_argument("--url", default="", help="the address people open, e.g. https://deals.yourfirm.com, so links print in full")
    sub = p.add_subparsers(dest="cmd", required=True)
    i = sub.add_parser("init", help="make the team, with you as its owner")
    i.add_argument("--owner", required=True, help="your name")
    i.add_argument("--firm", default="", help="firm name shown on the pages")
    i.add_argument("--email", default="")
    a = sub.add_parser("add", help="add a person and print their sign-in link")
    a.add_argument("name")
    a.add_argument("--role", default="viewer", choices=[k for k, _ in ROLES])
    a.add_argument("--email", default="")
    sub.add_parser("list", help="who's on the team")
    lk = sub.add_parser("link", help="a new sign-in link for someone (lost the old one, new computer)")
    lk.add_argument("who", help="id, name or email")
    r = sub.add_parser("role", help="change someone's role")
    r.add_argument("who")
    r.add_argument("role", choices=[k for k, _ in ROLES])
    rm = sub.add_parser("remove", help="take someone off the team (signs them out everywhere)")
    rm.add_argument("who")
    args = p.parse_args(argv)

    root = Path(args.workspace).expanduser() if args.workspace else workspace_from_env()
    if root is None:
        print(f"No workspace. Name a folder with --workspace or {ENV}.", file=sys.stderr)
        return 2
    team = Team(root)
    base = args.url.rstrip("/")
    show = lambda tok: f"{base}/signin?t={tok}" if base else f"/signin?t={tok}  (put your server's address in front)"  # noqa: E731
    admin = {"id": None, "name": "oyu-team (command line)", "role": "owner"}  # whoever can open the folder runs the team
    try:
        if args.cmd == "init":
            m, tok = team.init(args.owner, args.firm, args.email)
            print(f"Made the team with {m['name']} as owner. Your sign-in link (works once, for {LINK_DAYS} days):")
            print("  " + show(tok))
        elif args.cmd == "add":
            m, tok = team.invite(admin, args.name, args.role, args.email)
            print(f"Added {m['name']} as {m['role_name'].lower()}. Send them this link (works once, for {LINK_DAYS} days):")
            print("  " + show(tok))
        elif args.cmd == "list":
            info = team.info()
            if info["firm"]:
                print(info["firm"])
            for m in info["members"]:
                state = f"last seen {m['last_seen'][:16].replace('T', ' ')} UTC" if m["last_seen"] else "hasn't signed in yet"
                print(f"{m['id']}  {m['name']}  [{m['role_name']}]  {m['email']}  {state}")
        elif args.cmd == "link":
            m = team.by_name(args.who)
            print(f"New sign-in link for {m['name']} (works once, for {LINK_DAYS} days; any older link stops working):")
            print("  " + show(team.new_link(admin, m["id"])))
        elif args.cmd == "role":
            m = team.set_role(admin, team.by_name(args.who)["id"], args.role)
            print(f"{m['name']} is now {m['role_name'].lower()}.")
        elif args.cmd == "remove":
            m = team.by_name(args.who)
            team.remove(admin, m["id"])
            print(f"Removed {m['name']}. They're signed out everywhere.")
    except (TeamError, OSError) as e:
        print(str(e), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
