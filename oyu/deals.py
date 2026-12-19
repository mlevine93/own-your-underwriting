"""Saved deals and the pipeline: the opt-in workspace.

Private mode (the default) stores nothing, exactly as before. The workspace is on only when you name a folder for it
(`OYU_WORKSPACE`, `oyu-app --workspace`, `oyu-deals --workspace`). Then you can save a finished workbook as a deal, move
it through pipeline stages and save new versions of it. Everything lives in that folder on your own computer:

    <workspace>/deals.json            the list of deals, stages, notes and each version's headline numbers
    <workspace>/deals/<id>/v<n>.xlsx  the workbook you saved, one file per version
    <workspace>/activity.jsonl        history: who saved, moved, renamed, commented on or deleted which deal, and when

Only the finished workbook is kept, never the rent roll, T-12 or OM it was built from. Delete removes the deal's
folder and its entry for real; there is no trash.

Numbers come from the saved workbook only, read by row label the same way the IC memo reads them (report.deal_figs).
Each one keeps its cell (e.g. "Deal Summary!B12"). A blank cell stays blank. The pipeline roll-up only adds up those
saved numbers, and says how many deals had a blank.

Teams (oyu/team.py): with a team.json in the folder, several people share these deals. Each change carries the
person who made it (`actor`), deals have a lead and comments, and activity.jsonl keeps the history. Every
read-modify-write holds the workspace lock (oyu/wslock.py), so two people saving at once can't lose a change.

No web framework here: the web app (oyu/web.py) and the command line (`oyu-deals`) both use this module.
"""

from __future__ import annotations

import csv
import io
import json
import os
import re
import secrets
import shutil
import tempfile
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

from .report import DASH, SU, Model, NotRecalculated, deal_figs, fmt_value, recalculate
from .wslock import locked

ENV = "OYU_WORKSPACE"
INDEX = "deals.json"
ACTIVITY = "activity.jsonl"
FORMAT = 1

# Pipeline stages, in order. Keys are stored; names are shown.
STAGES: list[tuple[str, str]] = [
    ("screening", "Screening"),
    ("underwriting", "Underwriting"),
    ("loi", "LOI sent"),
    ("contract", "Under contract"),
    ("closed", "Closed"),
    ("passed", "Passed"),
]
STAGE_NAMES = dict(STAGES)
ACTIVE = ("screening", "underwriting", "loi", "contract")  # still being worked

# The headline numbers kept with each version (keys of report.deal_figs) and shown in the pipeline, in this order.
PIPELINE_FIGS: list[str] = [
    "units", "occupancy", "price", "price_unit", "noi_uw", "cap_t12", "irr_lev", "em", "dscr", "flags",
]
# Kept with each version too, so a later screen can show them without opening the workbook.
KEPT_FIGS: list[str] = PIPELINE_FIGS + [
    "avg_rent", "noi_t12", "loan", "ltv", "debt_yield", "hold", "irr_unlev", "coc", "exit_cap", "equity", "breakeven",
]

MAX_NAME = 120
MAX_COMPARE = 4
MAX_NOTES = 4000
MAX_COMMENT = 2000
MAX_COMMENTS = 500  # per deal


class WorkspaceError(ValueError):
    """Something the user can fix (no workspace, unknown deal, bad stage). The message says what."""


def _now() -> str:
    return datetime.now(UTC).replace(microsecond=0).isoformat()


def workspace_from_env() -> Path | None:
    """The workspace folder named in OYU_WORKSPACE, or None (private mode)."""
    v = os.environ.get(ENV, "").strip()
    return Path(v).expanduser() if v else None


# ---------------------------------------------------------------- the desktop app's on/off switch
#
# The double-click app can turn saved deals on from the page, so nobody needs a command line. The choice is remembered
# in a small settings file (the folder path, nothing else) so the next launch starts the same way. Only oyu-app reads
# it; `uvicorn oyu.web:app` and the hosted app never do.

SETTINGS_ENV = "OYU_SETTINGS"  # tests point this at a temp file
DESKTOP_ENV = "OYU_DESKTOP"  # set by oyu-app only: the page may show the on/off switch


def is_desktop() -> bool:
    return os.environ.get(DESKTOP_ENV) == "1"


def settings_path() -> Path:
    v = os.environ.get(SETTINGS_ENV, "").strip()
    if v:
        return Path(v).expanduser()
    if os.name == "nt" and os.environ.get("APPDATA"):
        return Path(os.environ["APPDATA"]) / "Own Your Underwriting" / "settings.json"
    base = os.environ.get("XDG_CONFIG_HOME") or str(Path.home() / ".config")
    return Path(base) / "own-your-underwriting" / "settings.json"


def default_folder() -> Path:
    """Where the page suggests keeping saved deals: Documents/Own Your Underwriting Deals."""
    docs = Path.home() / "Documents"
    return (docs if docs.is_dir() else Path.home()) / "Own Your Underwriting Deals"


def read_settings() -> dict:
    try:
        v = json.loads(settings_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return v if isinstance(v, dict) else {}


def update_settings(**changes) -> dict:
    """Change some desktop settings and keep the rest. Settings hold the folder path and on/off choices, nothing else."""
    cur = read_settings()
    cur.update(changes)
    p = settings_path()
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(cur, indent=2), encoding="utf-8")
    return cur


def saved_workspace() -> Path | None:
    """The folder the desktop app was last told to use, or None (off, or no settings file)."""
    v = read_settings().get("workspace")
    return Path(v) if isinstance(v, str) and v else None


def remember_workspace(folder: Path | None) -> None:
    """Write the on/off choice (the folder, or None for off). Never touches the deals themselves."""
    update_settings(workspace=str(folder) if folder else None)


def turn_on(folder: str | os.PathLike | None) -> Path:
    """Check the folder, create it if needed, switch saved deals on for this run and remember it. Returns the folder."""
    raw = str(folder or "").strip().strip('"')
    path = Path(raw).expanduser() if raw else default_folder()
    if not path.is_absolute():
        raise WorkspaceError("Type the full folder path, like C:\\Users\\you\\Documents\\Deals.")
    if path.exists() and not path.is_dir():
        raise WorkspaceError(f"{path} is a file, not a folder.")
    try:
        path.mkdir(parents=True, exist_ok=True)
        probe = path / ".oyu-write-check"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
    except OSError as e:
        raise WorkspaceError(f"Can't save to {path} ({type(e).__name__}). Pick another folder.") from None
    path = path.resolve()
    os.environ[ENV] = str(path)
    remember_workspace(path)
    return path


def turn_off() -> None:
    """Switch saved deals off for this run and the next launches. The folder and its deals stay where they are."""
    os.environ.pop(ENV, None)
    remember_workspace(None)


def _slug(name: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")[:40].strip("-")
    return s or "deal"


def _clean_name(name: str | None) -> str:
    name = " ".join((name or "").split())
    return name[:MAX_NAME]


def _check_stage(stage: str) -> str:
    stage = (stage or "").strip().lower()
    if stage not in STAGE_NAMES:
        raise WorkspaceError(f"Pick a stage: {', '.join(STAGE_NAMES.values())}.")
    return stage


def _who(actor: dict | None) -> dict:
    """The person as stored with a change: id and name at the time (a later rename or removal doesn't rewrite history)."""
    if not actor:
        return {"who": None, "who_id": None}
    return {"who": actor.get("name"), "who_id": actor.get("id")}


def log_activity(root: str | os.PathLike, actor: dict | None, what: str, detail: str, deal: dict | None = None,
                 notify: list[str] | None = None, text: str | None = None) -> dict:
    """Add one line to the workspace history. Never holds numbers from the files, only what someone did.
    notify = member ids this line is for (an @mention, being made lead): it shows in their inbox. text = the whole
    comment, kept only on lines that notify someone, so the inbox can show it."""
    entry = {"at": _now(), **_who(actor), "what": what, "detail": detail[:500]}
    if deal:
        entry["deal_id"], entry["deal_name"] = deal["id"], deal["name"]
    me = (actor or {}).get("id")
    notify = [i for i in dict.fromkeys(notify or []) if i and i != me]
    if notify:
        entry["notify"] = notify
        if text:
            entry["text"] = text[:MAX_COMMENT]
    root = Path(root).expanduser()
    with locked(root):
        with open(root / ACTIVITY, "a", encoding="utf-8") as f:
            f.write(json.dumps(entry, ensure_ascii=False) + "\n")
    return entry


def find_mentions(text: str, members: list[dict]) -> list[str]:
    """Member ids named with @ in a comment: "@Avery Analyst" (full name), or "@Avery" when only one person on the
    team has that first name. Case is ignored. A name that fits nobody, or more than one person, alerts no one."""
    names = [(m["id"], m["name"].lower()) for m in members if m.get("name")]
    firsts: dict[str, list[str]] = {}
    for mid, n in names:
        firsts.setdefault(n.split()[0], []).append(mid)
    low, out = text.lower(), []
    for at in re.finditer(r"(?:^|(?<=[\s(\[,;:]))@", low):
        rest = low[at.end():]
        full = [(len(n), mid) for mid, n in names if rest.startswith(n) and not rest[len(n):len(n) + 1].isalnum()]
        if full:
            out.append(max(full)[1])
            continue
        w = re.match(r"[\w'-]+", rest)
        if w and len(firsts.get(w.group(0), [])) == 1:
            out.append(firsts[w.group(0)][0])
    return list(dict.fromkeys(out))


def inbox(root: str | os.PathLike, member_id: str, seen_at: str = "", limit: int = 50) -> dict:
    """What's for one person (mentions, deals they were made lead on), newest first, and how many are new."""
    items = [e for e in read_activity(root, limit=500) if member_id in (e.get("notify") or [])]
    return {"items": items[:limit], "unread": sum(1 for e in items if e["at"] > (seen_at or ""))}


def read_activity(root: str | os.PathLike, deal_id: str | None = None, limit: int = 50) -> list[dict]:
    """Newest first. A damaged line is skipped, not fatal."""
    p = Path(root).expanduser() / ACTIVITY
    if not p.exists():
        return []
    out = []
    for line in p.read_text(encoding="utf-8", errors="replace").splitlines():
        try:
            e = json.loads(line)
        except json.JSONDecodeError:
            continue
        if isinstance(e, dict) and (deal_id is None or e.get("deal_id") == deal_id):
            out.append(e)
    out.reverse()
    return out[: max(1, min(limit, 500))]


@dataclass
class Snapshot:
    """What we keep from one saved workbook: its property name (if printed) and the headline numbers with their cells."""

    property_name: str
    figs: dict[str, dict[str, Any]]


def snapshot(m: Model) -> Snapshot:
    f = deal_figs(m)
    figs = {}
    for k in KEPT_FIGS:
        g = f[k]
        v = g.value
        if isinstance(v, datetime):
            v = v.isoformat()
        figs[k] = {"label": g.label, "value": v, "ref": g.ref, "text": g.text}
    return Snapshot(property_name=m.text(SU, "B5"), figs=figs)


class Workspace:
    """The deals in one workspace folder. Every change rewrites deals.json in one step (write, then rename)."""

    def __init__(self, root: str | os.PathLike):
        self.root = Path(root).expanduser()
        self.index = self.root / INDEX

    # -- storage

    def _load(self) -> dict:
        if not self.index.exists():
            return {"format": FORMAT, "deals": []}
        try:
            data = json.loads(self.index.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as e:
            raise WorkspaceError(f"{self.index} can't be read ({type(e).__name__}). Nothing was changed.") from None
        if not isinstance(data, dict) or not isinstance(data.get("deals"), list):
            raise WorkspaceError(f"{self.index} isn't a deals file this version understands. Nothing was changed.")
        return data

    def _save(self, data: dict) -> None:
        self.root.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(dir=self.root, prefix=".deals-", suffix=".json")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
            os.replace(tmp, self.index)
        except BaseException:
            if os.path.exists(tmp):
                os.unlink(tmp)
            raise

    def _deal_dir(self, deal_id: str) -> Path:
        if not re.fullmatch(r"[a-z0-9-]{1,60}", deal_id or ""):
            raise WorkspaceError("Unknown deal.")
        return self.root / "deals" / deal_id

    @staticmethod
    def _find(data: dict, deal_id: str) -> dict:
        for d in data["deals"]:
            if d["id"] == deal_id:
                return d
        raise WorkspaceError("Unknown deal. It may have been deleted.")

    # -- reading

    def deals(self) -> list[dict]:
        """Every deal, newest change first, each with its latest version's numbers under `latest`."""
        out = []
        for d in self._load()["deals"]:
            d = dict(d)
            d["latest"] = d["versions"][-1] if d.get("versions") else None
            d["stage_name"] = STAGE_NAMES.get(d.get("stage"), d.get("stage", ""))
            d.setdefault("lead", "")
            d.setdefault("comments", [])
            out.append(d)
        out.sort(key=lambda d: d.get("updated_at", ""), reverse=True)
        return out

    def get(self, deal_id: str) -> dict:
        for d in self.deals():
            if d["id"] == deal_id:
                return d
        raise WorkspaceError("Unknown deal. It may have been deleted.")

    def workbook(self, deal_id: str, version: int | None = None) -> tuple[bytes, str]:
        """The saved .xlsx for a version (latest if None) and a download name."""
        d = self.get(deal_id)
        vs = d.get("versions") or []
        v = vs[-1] if version is None else next((x for x in vs if x["n"] == version), None)
        if v is None:
            raise WorkspaceError("That version isn't saved.")
        if not re.fullmatch(r"v\d{1,6}\.xlsx", str(v.get("file", ""))):
            raise WorkspaceError("That version's file name in deals.json isn't one this tool wrote.")
        p = self._deal_dir(deal_id) / v["file"]
        if not p.exists():
            raise WorkspaceError(f"The workbook for version {v['n']} is missing from the workspace folder.")
        return p.read_bytes(), f"{d['name']} v{v['n']}.xlsx"

    # -- changing

    def save(self, data: bytes, filename: str = "underwriting.xlsx", name: str | None = None, stage: str | None = None,
             deal_id: str | None = None, recalc: bool = False, actor: dict | None = None) -> dict:
        """Save a finished workbook. A new deal, or (with deal_id) a new version of one. Returns the deal.

        The workbook must be one this tool made, with saved results (open and save it in Excel first), so the numbers
        we keep are the ones Excel shows. With recalc=True and LibreOffice installed, a file without results is
        recalculated first (the command line does this; the web app doesn't).
        """
        try:
            m = Model(data, filename)
        except NotRecalculated:
            fixed = recalculate(data) if recalc else None
            if fixed is None:
                raise
            data = fixed  # keep the recalculated file, so the saved copy matches the numbers we keep
            m = Model(data, filename)
        snap = snapshot(m)
        with locked(self.root):
            idx = self._load()
            now = _now()
            if deal_id:
                d = self._find(idx, deal_id)
                n = max((v["n"] for v in d["versions"]), default=0) + 1
                if name:
                    d["name"] = _clean_name(name) or d["name"]
                if stage:
                    d["stage"] = _check_stage(stage)
            else:
                stage = _check_stage(stage or "screening")
                shown = _clean_name(name) or _clean_name(snap.property_name) or "Untitled deal"
                taken = {x["id"] for x in idx["deals"]}
                deal_id = f"{_slug(shown)}-{secrets.token_hex(3)}"
                while deal_id in taken:
                    deal_id = f"{_slug(shown)}-{secrets.token_hex(3)}"
                d = {"id": deal_id, "name": shown, "stage": stage, "notes": "", "created_at": now, "versions": [],
                     "lead": (actor or {}).get("id") or "", "comments": [], "created_by": _who(actor)["who"]}
                idx["deals"].append(d)
                n = 1
            folder = self._deal_dir(deal_id)
            folder.mkdir(parents=True, exist_ok=True)
            fname = f"v{n}.xlsx"
            (folder / fname).write_bytes(data)
            d["versions"].append({"n": n, "file": fname, "saved_at": now, "source_name": os.path.basename(filename)[:200],
                                  "property_name": snap.property_name, "figs": snap.figs, "saved_by": _who(actor)["who"]})
            d["updated_at"] = now
            try:
                self._save(idx)
            except BaseException:
                (folder / fname).unlink(missing_ok=True)
                raise
            if n == 1:
                log_activity(self.root, actor, "deal_saved", f"saved a new deal at {STAGE_NAMES[d['stage']]}", d)
            else:
                log_activity(self.root, actor, "version_saved", f"saved version {n}", d)
        return self.get(deal_id)

    def update(self, deal_id: str, stage: str | None = None, name: str | None = None, notes: str | None = None,
               lead: str | None = None, actor: dict | None = None, lead_name: str | None = None) -> dict:
        """Change a deal's stage, name, notes or lead (a member id; "" = nobody). lead_name is the member's name, for
        the history line; the web app checks the id is on the team."""
        with locked(self.root):
            idx = self._load()
            d = self._find(idx, deal_id)
            changes = []
            if stage is not None:
                new = _check_stage(stage)
                if new != d.get("stage"):
                    changes.append(("stage", f"moved it from {STAGE_NAMES.get(d.get('stage'), d.get('stage'))} to {STAGE_NAMES[new]}"))
                d["stage"] = new
            if name is not None:
                n = _clean_name(name)
                if not n:
                    raise WorkspaceError("A deal needs a name.")
                if n != d["name"]:
                    changes.append(("renamed", f"renamed it from {d['name']} to {n}"))
                d["name"] = n
            if notes is not None:
                if notes[:MAX_NOTES] != d.get("notes", ""):
                    changes.append(("notes", "edited the notes"))
                d["notes"] = notes[:MAX_NOTES]
            if lead is not None:
                lead = lead.strip()
                if lead and not re.fullmatch(r"[a-f0-9]{8}", lead):
                    raise WorkspaceError("Unknown person.")
                if lead != d.get("lead", ""):
                    changes.append(("lead", f"made {lead_name or 'someone'} the lead" if lead else "cleared the lead"))
                d["lead"] = lead
            d["updated_at"] = _now()
            self._save(idx)
            for what, detail in changes:
                log_activity(self.root, actor, what, detail, d, notify=[lead] if what == "lead" and lead else None)
        return self.get(deal_id)

    def comment(self, deal_id: str, text: str, actor: dict | None = None, members: list[dict] | None = None) -> dict:
        """Add a comment to a deal. Returns the deal. With the team's members, @names in it alert those people
        (their inbox, and email when the server has it set up); the alerted ids are on the comment as `mentions`."""
        text = (text or "").strip()
        if not text:
            raise WorkspaceError("Write something first.")
        if len(text) > MAX_COMMENT:
            raise WorkspaceError(f"Keep a comment under {MAX_COMMENT:,} characters.")
        with locked(self.root):
            idx = self._load()
            d = self._find(idx, deal_id)
            cs = d.setdefault("comments", [])
            if len(cs) >= MAX_COMMENTS:
                raise WorkspaceError(f"This deal has {MAX_COMMENTS} comments, the most it can keep. Delete some first.")
            mentions = find_mentions(text, members or [])
            c = {"id": secrets.token_hex(4), "at": _now(), **_who(actor), "text": text, "mentions": mentions}
            cs.append(c)
            d["updated_at"] = c["at"]
            self._save(idx)
            short = text if len(text) <= 80 else text[:77] + "..."
            log_activity(self.root, actor, "comment", f"commented: {short}", d, notify=mentions, text=text)
        return self.get(deal_id)

    def delete_comment(self, deal_id: str, comment_id: str, actor: dict | None = None, any_comment: bool = True) -> dict:
        """Remove a comment. any_comment=False (editors and viewers on a team) = only your own."""
        with locked(self.root):
            idx = self._load()
            d = self._find(idx, deal_id)
            c = next((x for x in d.get("comments", []) if x["id"] == comment_id), None)
            if c is None:
                raise WorkspaceError("That comment is gone already.")
            if not any_comment and (not actor or c.get("who_id") != actor.get("id")):
                raise WorkspaceError("You can delete only your own comments.")
            d["comments"].remove(c)
            self._save(idx)
            log_activity(self.root, actor, "comment_deleted",
                         "deleted a comment" + (f" by {c['who']}" if c.get("who") and c.get("who_id") != (actor or {}).get("id") else ""), d)
        return self.get(deal_id)

    def delete(self, deal_id: str, actor: dict | None = None) -> None:
        """Remove the deal and every saved version of its workbook. Real delete: no trash, no undo."""
        with locked(self.root):
            idx = self._load()
            d = self._find(idx, deal_id)
            idx["deals"].remove(d)
            self._save(idx)
            folder = self._deal_dir(deal_id)
            if folder.exists():
                shutil.rmtree(folder)
            log_activity(self.root, actor, "deal_deleted", f"deleted the deal and its {len(d['versions'])} saved version(s)", d)

    def activity(self, deal_id: str | None = None, limit: int = 50) -> list[dict]:
        return read_activity(self.root, deal_id, limit)

    # -- roll-up and export

    def rollup(self) -> dict:
        """Counts by stage, and the active pipeline's total units and price: sums of each deal's saved Deal Summary
        lines. A deal with a blank line is counted in `*_blank`, never as zero."""
        ds = self.deals()
        by_stage = {k: 0 for k, _ in STAGES}
        units = price = 0.0
        units_blank = price_blank = 0
        active = 0
        for d in ds:
            by_stage[d["stage"]] = by_stage.get(d["stage"], 0) + 1
            if d["stage"] not in ACTIVE:
                continue
            active += 1
            figs = (d["latest"] or {}).get("figs", {})
            u, p = _num(figs.get("units")), _num(figs.get("price"))
            if u is None:
                units_blank += 1
            else:
                units += u
            if p is None:
                price_blank += 1
            else:
                price += p
        return {"by_stage": by_stage, "active": active, "units": units, "units_blank": units_blank,
                "price": price, "price_blank": price_blank, "total": len(ds)}

    def to_csv(self) -> str:
        """The pipeline as a CSV: one row per deal, each number next to the cell it came from."""
        out = io.StringIO()
        w = csv.writer(out)
        head = ["Deal", "Stage", "Version", "Saved", "Property name in file"]
        labels = {}
        for d in self.deals():
            for k in PIPELINE_FIGS:
                f = ((d["latest"] or {}).get("figs") or {}).get(k)
                if f and k not in labels:
                    labels[k] = f["label"]
        for k in PIPELINE_FIGS:
            lab = labels.get(k, k)
            head += [lab, f"{lab} (cell)"]
        w.writerow(head)
        for d in self.deals():
            v = d["latest"] or {}
            row = [d["name"], d["stage_name"], v.get("n", ""), v.get("saved_at", ""), v.get("property_name", "")]
            for k in PIPELINE_FIGS:
                f = (v.get("figs") or {}).get(k) or {}
                val = f.get("value")
                row += ["" if val is None else val, f.get("ref", "")]
            w.writerow(row)
        return out.getvalue()

    def compare(self, deal_ids: list[str]) -> dict:
        """Two to four deals side by side: one row per kept number, one column per deal (its latest version). Each cell
        is the saved figure with its cell, or None when that deal's workbook doesn't have the row."""
        ids = list(dict.fromkeys(i for i in deal_ids if i))
        if not 2 <= len(ids) <= MAX_COMPARE:
            raise WorkspaceError(f"Pick 2 to {MAX_COMPARE} deals to compare.")
        ds = [self.get(i) for i in ids]
        rows = []
        for k in KEPT_FIGS:
            cells = [((d["latest"] or {}).get("figs") or {}).get(k) for d in ds]
            label = next((c["label"] for c in cells if c), k)
            rows.append({"key": k, "label": label, "cells": cells})
        head = [{"id": d["id"], "name": d["name"], "stage_name": d["stage_name"], "version": (d["latest"] or {}).get("n")} for d in ds]
        return {"deals": head, "rows": rows}

    def compare_csv(self, deal_ids: list[str]) -> str:
        c = self.compare(deal_ids)
        out = io.StringIO()
        w = csv.writer(out)
        hdr = ["Line"]
        for d in c["deals"]:
            hdr += [f"{d['name']} (v{d['version']}, {d['stage_name']})", "Cell"]
        w.writerow(hdr)
        for r in c["rows"]:
            row = [r["label"]]
            for cell in r["cells"]:
                v = (cell or {}).get("value")
                row += ["" if v is None else v, (cell or {}).get("ref", "")]
            w.writerow(row)
        return out.getvalue()


def _num(f: dict | None) -> float | None:
    if not f:
        return None
    v = f.get("value")
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return None
    return float(v)


def money(v: float) -> str:
    return fmt_value(v, "#,##0", dollars=True)


# ---------------------------------------------------------------- command line


def main(argv: list[str] | None = None) -> int:
    """oyu-deals: save finished workbooks as deals and see the pipeline, in a workspace folder on this computer."""
    import argparse
    import sys

    p = argparse.ArgumentParser(prog="oyu-deals", description="Saved deals and pipeline (opt-in). Everything stays in "
                                "the workspace folder you name; without one, nothing is saved.")
    p.add_argument("--workspace", help=f"workspace folder (or set {ENV})")
    sub = p.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("add", help="save a finished workbook as a new deal, or a new version of one")
    a.add_argument("workbook")
    a.add_argument("--name")
    a.add_argument("--stage", help="default: screening for a new deal, unchanged for a new version", choices=[k for k, _ in STAGES])
    a.add_argument("--deal", help="deal id: save as a new version of this deal")
    sub.add_parser("list", help="show the pipeline")
    c = sub.add_parser("compare", help="2 to 4 deals side by side (latest versions), as a CSV")
    c.add_argument("deals", nargs="+")
    c.add_argument("--out", help="file to write (default: print it)")
    s = sub.add_parser("stage", help="move a deal to another stage")
    s.add_argument("deal")
    s.add_argument("stage", choices=[k for k, _ in STAGES])
    e = sub.add_parser("export", help="write the pipeline as a CSV")
    e.add_argument("out", nargs="?", help="file to write (default: print it)")
    g = sub.add_parser("get", help="write a deal's saved workbook to a file")
    g.add_argument("deal")
    g.add_argument("out")
    g.add_argument("--version", type=int)
    r = sub.add_parser("delete", help="delete a deal and every saved version (no undo)")
    r.add_argument("deal")
    r.add_argument("--yes", action="store_true", help="skip the question")
    args = p.parse_args(argv)

    root = Path(args.workspace).expanduser() if args.workspace else workspace_from_env()
    if root is None:
        print(f"No workspace. Name a folder with --workspace or {ENV}; without one, nothing is ever saved.", file=sys.stderr)
        return 2
    ws = Workspace(root)
    try:
        if args.cmd == "add":
            path = Path(args.workbook)
            d = ws.save(path.read_bytes(), path.name, name=args.name, stage=args.stage, deal_id=args.deal, recalc=True)
            v = d["latest"]
            print(f"Saved {d['name']} (id {d['id']}), version {v['n']}, stage {d['stage_name']}.")
            for k in PIPELINE_FIGS:
                f = v["figs"][k]
                print(f"  {f['label']}: {f['text']}" + (f"  [{f['ref']}]" if f["ref"] else ""))
        elif args.cmd == "list":
            ds = ws.deals()
            if not ds:
                print("No saved deals yet.")
            for d in ds:
                f = d["latest"]["figs"] if d["latest"] else {}
                show = lambda k, f=f: (f.get(k) or {}).get("text", DASH)
                print(f"{d['id']}  {d['name']}  [{d['stage_name']}]  v{d['latest']['n'] if d['latest'] else 0}  "
                      f"units {show('units')}  price {show('price')}  cap {show('cap_t12')}  levered IRR {show('irr_lev')}")
            ru = ws.rollup()
            if ds:
                print(f"Active: {ru['active']} deal(s), {ru['units']:,.0f} units, {money(ru['price'])} in price"
                      + (f" ({ru['price_blank']} with no price yet)" if ru["price_blank"] else ""))
        elif args.cmd == "compare":
            text = ws.compare_csv(args.deals)
            if args.out:
                Path(args.out).write_text(text, encoding="utf-8", newline="")
                print(f"Wrote {args.out}")
            else:
                sys.stdout.write(text)
        elif args.cmd == "stage":
            d = ws.update(args.deal, stage=args.stage)
            print(f"{d['name']} is now {d['stage_name']}.")
        elif args.cmd == "export":
            text = ws.to_csv()
            if args.out:
                Path(args.out).write_text(text, encoding="utf-8", newline="")
                print(f"Wrote {args.out}")
            else:
                sys.stdout.write(text)
        elif args.cmd == "get":
            data, _ = ws.workbook(args.deal, args.version)
            Path(args.out).write_bytes(data)
            print(f"Wrote {args.out}")
        elif args.cmd == "delete":
            d = ws.get(args.deal)
            if not args.yes:
                ans = input(f"Delete {d['name']} and all {len(d['versions'])} saved version(s)? This can't be undone. [y/N] ")
                if ans.strip().lower() not in ("y", "yes"):
                    print("Kept it.")
                    return 1
            ws.delete(args.deal)
            print(f"Deleted {d['name']}.")
    except (WorkspaceError, ValueError, OSError) as e:
        print(str(e), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
