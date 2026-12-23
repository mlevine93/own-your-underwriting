"""oyu-mcp: Own Your Underwriting as an MCP server, so Claude (Claude Code, Cowork, Claude Desktop) or ChatGPT can run
the tool for you. The AI picks the files and reads back what our rules produced; it never does the math.

Two ways to run it:
  oyu-mcp                  stdio, for Claude Code / Cowork / Claude Desktop. Tools take file paths on your computer.
  oyu-mcp --http           Streamable HTTP on 127.0.0.1:8765/mcp, for ChatGPT (developer mode / apps). Adds a tool that
                           takes files attached in ChatGPT (fetched into memory, never written to disk). Path tools only
                           read under --allow-dir folders, and workbooks go to --out-dir.

Every number in a result is the value our code computed, with `basis` saying which cells it came from. Error flags
(tie-out misses) are listed first. Nothing here is sent anywhere: the files are read where they are and the workbook is
written next to them (or to --out-dir). Needs the optional extra: pip install "own-your-underwriting[mcp]".
"""

from __future__ import annotations

import argparse
import itertools
import os
import sys
import urllib.request
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Annotated, Any

from pydantic import BaseModel, ConfigDict, Field  # pydantic comes with FastAPI, a core dependency

from .coa import CATEGORIES, CATEGORY_NAMES, DEFAULT_MAPPING, Mapping, load_mapping
from .pipeline import Report, process, to_workbook

INSTRUCTIONS = (
    "Own Your Underwriting turns a multifamily rent roll and T-12 (plus optional offering memo, A/R aging, tax bill, "
    "insurance quote and loan quote) into a live Excel underwriting model. Rules for using these tools:\n"
    "1. The math is never AI. Quote numbers exactly as a tool returned them (use `text`), each with its `basis` or "
    "cell. Don't add, round into new totals, estimate, or fill a blank. If a number isn't in a result, say it isn't there.\n"
    "2. If `errors` is not empty, show every error to the user before anything else. An error means a number didn't "
    "tie to the file's own total and shouldn't be trusted yet.\n"
    "3. Warnings need a human look: list them, don't explain them away.\n"
    "4. T-12 categories: read every line `review_flags` returns, suggest a category for each unmapped line "
    "and for any other line that looks misfiled, with a short reason, and say it's your suggestion. "
    "Only remap a line or change a unit status after the user agrees; then say what changed and show the new NOI "
    "from the tool's result.\n"
    "5. Purchase price, loan terms and other inputs are typed by the user in the workbook's yellow cells. Never "
    "suggest a value as if it came from the files."
)

MAX_DOWNLOAD = 50 * 1024 * 1024  # one attached file, ChatGPT mode
DOC_KINDS = (("tax_bill", "tax"), ("insurance_quote", "insurance"), ("loan_quote", "loan"))
UNIT_STATUSES = ("occupied", "vacant", "non_revenue")


@dataclass
class Deal:
    """One underwriting run, kept in this server's memory so the user can remap lines and rerun. Never written to disk."""

    files: dict[str, tuple[bytes, str]]  # role -> (bytes, file name); roles: rent_roll, t12, om, ar, tax_bill, ...
    out_dir: Path
    as_of: date | None = None
    base_mapping: Mapping = field(default_factory=lambda: DEFAULT_MAPPING)
    lines: dict[str, str] = field(default_factory=dict)  # T-12 line -> category, chosen in this conversation
    units: dict[str, str] = field(default_factory=dict)  # unit -> status, chosen in this conversation
    report: Report | None = None
    workbook: Path | None = None

    @property
    def mapping(self) -> Mapping:
        return self.base_mapping.with_lines(self.lines) if self.lines else self.base_mapping


class Connector:
    """The tool logic, with no MCP in it, so tests call it directly."""

    def __init__(self, allow_dirs: list[Path] | None = None, out_dir: Path | None = None):
        # allow_dirs None = any path (stdio: the user's own agent on their own computer). A list = only under those.
        self.allow_dirs = [d.expanduser().resolve() for d in allow_dirs] if allow_dirs is not None else None
        self.out_dir = out_dir.expanduser().resolve() if out_dir else None
        self.deals: dict[str, Deal] = {}
        self._ids = itertools.count(1)

    # ------------------------------------------------------------------ files

    def _path(self, p: str, what: str) -> Path:
        path = Path(p).expanduser()
        if not path.is_absolute():
            raise ValueError(f"{what}: give the full path to the file (got '{p}').")
        path = path.resolve()
        readable = self.allow_dirs + ([self.out_dir] if self.out_dir else []) if self.allow_dirs is not None else None
        if readable is not None and not any(path.is_relative_to(d) for d in readable):
            raise ValueError(f"{what}: this server only reads files under {', '.join(map(str, self.allow_dirs)) or 'no folder'} "
                             "(set with --allow-dir). Attach the file instead, or move it there.")
        if not path.is_file():
            raise ValueError(f"{what}: no file at {path}.")
        return path

    def _read(self, paths: dict[str, str | None]) -> tuple[dict[str, tuple[bytes, str]], Path | None]:
        files, first = {}, None
        for role, p in paths.items():
            if p:
                path = self._path(p, role.replace("_", " "))
                files[role] = (path.read_bytes(), path.name)
                first = first or path
        return files, first

    # ------------------------------------------------------------------ tools

    def underwrite_deal(self, rent_roll: str | None = None, t12: str | None = None, offering_memo: str | None = None,
                        ar_aging: str | None = None, tax_bill: str | None = None, insurance_quote: str | None = None,
                        loan_quote: str | None = None, mapping_csv: str | None = None, as_of: str | None = None,
                        out_dir: str | None = None) -> dict[str, Any]:
        files, first = self._read({"rent_roll": rent_roll, "t12": t12, "om": offering_memo, "ar": ar_aging,
                                   "tax_bill": tax_bill, "insurance_quote": insurance_quote, "loan_quote": loan_quote})
        if "rent_roll" not in files and "t12" not in files:
            raise ValueError("Give a rent roll, a T-12, or both. The other files are optional extras.")
        base = DEFAULT_MAPPING
        if mapping_csv:
            mp = self._path(mapping_csv, "mapping file")
            base = load_mapping(mp.read_bytes(), mp.name)
        if self.out_dir:
            dest = self.out_dir
        elif out_dir:
            dest = Path(out_dir).expanduser().resolve()
        else:
            dest = first.parent
        deal = Deal(files, dest, _as_of(as_of), base)
        return self._run(deal, new=True)

    def underwrite_bytes(self, files: dict[str, tuple[bytes, str]], as_of: str | None = None) -> dict[str, Any]:
        """Same as underwrite_deal, for files that arrived as bytes (ChatGPT attachments)."""
        if "rent_roll" not in files and "t12" not in files:
            raise ValueError("Attach a rent roll, a T-12, or both. The other files are optional extras.")
        dest = self.out_dir or Path.home() / "Own Your Underwriting"
        return self._run(Deal(files, dest, _as_of(as_of)), new=True)

    def review_flags(self, deal_id: str, include_info: bool = False) -> dict[str, Any]:
        deal = self._deal(deal_id)
        r = deal.report
        out = {"deal_id": deal_id, **_flag_lists(r, include_info)}
        if r.t12:
            flagged = {f.ref for f in r.flags if f.severity in ("error", "warning") and f.ref}
            # Every line, not just the unsure ones: a keyword rule that picked the wrong category never knew it was wrong.
            out["t12_lines"] = [
                {"label": it.label, "section": it.section or "", "category": it.category,
                 "category_name": CATEGORY_NAMES.get(it.category or "", "not mapped"), "why": it.reason,
                 "total": it.total, "text": _money(it.total), "cell": it.row_ref,
                 "needs_check": bool(it.category is None or it.category.startswith("unmapped") or it.row_ref in flagged
                                     or (it.total_ref and it.total_ref in flagged))}
                for it in r.t12.items]
        if r.rent_roll:
            out["units_to_check"] = [
                {"unit": u.unit, "status": u.status, "status_as_printed": u.raw_status, "cell": u.row_ref}
                for u in r.rent_roll.units if u.status == "unknown"]
        out["categories"] = [{"key": k, "name": n, "group": g} for k, n, g in CATEGORIES]
        return out

    def remap_lines(self, deal_id: str, lines: dict[str, str] | None = None, unit_status: dict[str, str] | None = None) -> dict[str, Any]:
        deal = self._deal(deal_id)
        if not lines and not unit_status:
            raise ValueError("Nothing to change: give lines (T-12 line -> category key) or unit_status (unit -> status).")
        known = {it.label for it in deal.report.t12.items} if deal.report.t12 else set()
        for label, cat in (lines or {}).items():
            if cat not in CATEGORY_NAMES:
                raise ValueError(f"'{cat}' isn't a category key. review_flags lists them.")
            if label not in known:
                raise ValueError(f"No T-12 line is labeled '{label}'. Use the label exactly as review_flags shows it.")
        units = {u.unit for u in deal.report.rent_roll.units} if deal.report.rent_roll else set()
        for unit, st in (unit_status or {}).items():
            if st not in UNIT_STATUSES:
                raise ValueError(f"Unit status must be one of {', '.join(UNIT_STATUSES)} (got '{st}').")
            if unit not in units:
                raise ValueError(f"No unit '{unit}' on the rent roll.")
        before = _metric_map(deal.report)
        deal.lines.update(lines or {})
        deal.units.update(unit_status or {})
        out = self._run(deal, new=False)
        after = _metric_map(deal.report)
        out["changed"] = [{"name": n, "before": before.get(n), "after": after.get(n),
                           "before_text": _fmt(n, before.get(n)), "after_text": _fmt(n, after.get(n))}
                          for n in after if n in before and before[n] != after[n] and _headline(n)]
        return out

    def save_mapping(self, deal_id: str, path: str | None = None) -> dict[str, Any]:
        deal = self._deal(deal_id)
        dest = Path(path).expanduser() if path else deal.out_dir / "my-mapping.csv"
        if self.out_dir and not dest.resolve().is_relative_to(self.out_dir):
            dest = self.out_dir / dest.name
        if dest.suffix.lower() != ".csv":
            raise ValueError("The mapping file should end in .csv.")
        dest = _free_name(dest.resolve())
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(deal.mapping.to_csv(), encoding="utf-8")
        return {"mapping_file": str(dest), "lines_you_chose": len(deal.lines),
                "how_to_reuse": "Pass it as mapping_csv on the next deal from the same manager or software."}

    def make_ic_memo(self, workbook: str | None = None, deal_id: str | None = None, memo: bool = True,
                     markdown: bool = True, deck: bool = True) -> dict[str, Any]:
        from .report import build_memo, deal_figs, load_model, to_docx, to_markdown

        if deal_id:
            path = self._deal(deal_id).workbook
        elif workbook:
            path = self._path(workbook, "workbook")
        else:
            raise ValueError("Give the workbook path (after you typed your inputs and saved it in Excel), or a deal_id.")
        m = load_model(path.read_bytes(), path.name)  # recalculates in LibreOffice when the file has no saved results
        built = build_memo(m)
        base = path.with_suffix("")
        out_base = (self.out_dir / base.name) if self.out_dir and not path.is_relative_to(self.out_dir) else base
        written = []
        if memo:
            written.append(_write(Path(f"{out_base} IC memo.docx"), to_docx(built)))
        if markdown:
            written.append(_write(Path(f"{out_base} IC memo.md"), to_markdown(built).encode("utf-8")))
        if deck:
            from .deck import to_pptx

            written.append(_write(Path(f"{out_base} IC deck.pptx"), to_pptx(m)))
        figs = deal_figs(m)
        return {
            "files_written": [str(w) for w in written],
            "headline_numbers": [{"label": f.label, "value": None if f.blank else f.value, "text": f.text, "cell": f.source}
                                 for f in figs.values() if f.ref],
            "blank_numbers": sum(1 for f in built.figs if f.blank),
            "note": "Blank numbers show as a dash: they need an input typed in the workbook (price, loan terms...). The "
                    "thesis, business plan and market sections are placeholders for the deal team; this tool doesn't write them.",
        }

    # ------------------------------------------------------------------ internals

    def _deal(self, deal_id: str) -> Deal:
        deal = self.deals.get(deal_id)
        if deal is None:
            raise ValueError(f"No deal '{deal_id}' in this session. Run underwrite_deal first (deals live only in memory).")
        return deal

    def _run(self, deal: Deal, new: bool) -> dict[str, Any]:
        f = deal.files
        report = process(
            rent_roll=f.get("rent_roll"), t12=f.get("t12"), as_of=deal.as_of, mapping=deal.mapping,
            unit_status=deal.units or None, om=f.get("om"), ar=f.get("ar"),
            docs=[(*f[role], kind) for role, kind in DOC_KINDS if role in f],
        )
        deal.report = report
        from .review import workbook_name

        if new or deal.workbook is None:
            deal.out_dir.mkdir(parents=True, exist_ok=True)
            deal.workbook = _free_name(deal.out_dir / workbook_name(report))
        deal.workbook.write_bytes(to_workbook(report))
        if new:
            deal_id = f"deal-{next(self._ids)}"
            self.deals[deal_id] = deal
        else:
            deal_id = next(k for k, v in self.deals.items() if v is deal)
        return _summary(deal_id, deal, report)


# ---------------------------------------------------------------------- result shapes


def _as_of(s: str | None) -> date | None:
    if not s:
        return None
    try:
        return date.fromisoformat(s)
    except ValueError:
        raise ValueError(f"as_of must be YYYY-MM-DD (got '{s}').") from None


def _is_pct(name: str) -> bool:
    n = name.lower()
    return "%" in name or "occupancy" in n or "ratio" in n or " vs " in n or name.endswith("(pts)")


def _fmt(name: str, v: Any) -> str:
    if v is None:
        return "-"
    if _is_pct(name):
        return f"{v:.1%}"
    if "per sq ft" in name.lower():
        return f"{v:,.2f}"
    return f"{v:,.0f}" if abs(v) >= 100 or float(v).is_integer() else f"{v:,.2f}"


def _money(v: Any) -> str:
    return "-" if v is None else f"{v:,.2f}"


HEADLINE = ("Total units", "Occupied units", "Physical occupancy", "Leased %", "Market rent, all units (monthly)",
            "In-place rent, occupied units (monthly)", "Loss-to-lease %", "Total income", "Total operating expenses", "NOI")


def _headline(name: str) -> bool:
    return name.startswith(HEADLINE)


def _metric_map(r: Report) -> dict[str, float | None]:
    return {m.name: m.value for _, m in r.metrics}


def _flag_lists(r: Report, include_info: bool = False) -> dict[str, Any]:
    as_dict = lambda f: {"severity": f.severity, "file": _source_name(f.source), "message": f.message, "cell": f.ref}
    out = {"errors": [as_dict(f) for f in r.flags if f.severity == "error"],
           "warnings": [as_dict(f) for f in r.flags if f.severity == "warning"]}
    if include_info:
        out["info"] = [as_dict(f) for f in r.flags if f.severity == "info"]
    return out


def _source_name(source: str) -> str:
    from .review import _file_name

    return _file_name(source)


def _summary(deal_id: str, deal: Deal, r: Report) -> dict[str, Any]:
    from .review import _property_name

    flags = _flag_lists(r)
    metrics = [{"section": s, "name": m.name, "value": m.value, "text": _fmt(m.name, m.value), "basis": m.basis}
               for s, m in r.metrics if m.value is not None]
    if getattr(r, "ar", None) is not None:
        metrics += [{"section": "A/R aging", "name": m.name, "value": m.value, "text": _fmt(m.name, m.value), "basis": m.basis}
                    for m in r.ar.metrics if m.value is not None]
    ties = [{"check": f"{_source_name(f.source)}: {f.message}", "cell": f.ref}
            for f in r.flags if f.severity == "info" and " ties to " in f.message]
    return {
        "deal_id": deal_id,
        "property": _property_name(r),
        "rent_roll_as_of": r.rent_roll.as_of.isoformat() if r.rent_roll and r.rent_roll.as_of else None,
        "statement_period": r.t12.period if r.t12 else None,
        "workbook": str(deal.workbook),
        "error_count": len(flags["errors"]),
        "warning_count": len(flags["warnings"]),
        "errors": flags["errors"],  # always first: a tie-out miss means a number can't be trusted yet
        "warnings": flags["warnings"],
        "tie_outs": ties,
        "headline": [m for m in metrics if _headline(m["name"])],
        "metrics": metrics,
        "reconciliation": [{"check": c.name, "result": c.result, "rent_roll": c.rent_roll, "t12": c.t12,
                            "difference": c.difference, "basis": c.basis} for c in r.checks],
        "files_read": [{"file": role, "name": name, "sha256": sha} for role, name, sha, _ in r.inputs],
        "lines_you_remapped": dict(deal.lines),
        "units_you_changed": dict(deal.units),
        "next": "Open the workbook and type your inputs (price, loan, growth) in the yellow cells, save, then "
                "make_ic_memo. Use review_flags to see every flag and the T-12 lines to check.",
    }


def _free_name(p: Path) -> Path:
    """Never overwrite: 'X.xlsx' -> 'X (2).xlsx' when X.xlsx is there (the user may have typed inputs into it)."""
    if not p.exists():
        return p
    for n in itertools.count(2):
        q = p.with_name(f"{p.stem} ({n}){p.suffix}")
        if not q.exists():
            return q
    raise AssertionError  # unreachable


def _write(p: Path, data: bytes) -> Path:
    p = _free_name(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(data)
    return p


# ---------------------------------------------------------------------- ChatGPT attachments


def fetch_attachment(f: dict, opener=urllib.request.urlopen) -> tuple[bytes, str]:
    """A ChatGPT file param ({download_url, file_id, mime_type?, file_name?}) read into memory. Never touches disk."""
    url = str(f.get("download_url") or "")
    if not url.startswith("https://"):
        raise ValueError("Attached files must come with an https download link.")
    name = os.path.basename(str(f.get("file_name") or "")) or str(f.get("file_id") or "file")
    with opener(urllib.request.Request(url, headers={"User-Agent": "oyu-mcp"}), timeout=60) as resp:
        data = resp.read(MAX_DOWNLOAD + 1)
    if len(data) > MAX_DOWNLOAD:
        raise ValueError(f"{name} is over {MAX_DOWNLOAD // (1024 * 1024)} MB.")
    if "." not in name:  # the readers go by extension
        ext = {"application/pdf": ".pdf", "text/csv": ".csv"}.get(str(f.get("mime_type") or ""), ".xlsx")
        name += ext
    return data, name


# ---------------------------------------------------------------------- the MCP server

# Tool argument types. Module level because `from __future__ import annotations` makes the SDK look names up here.
Path_ = Annotated[str | None, Field(description="Full path to the file on this computer")]


class OpenAIFile(BaseModel):
    """A file attached in ChatGPT, as its Apps SDK passes it to a tool listed in _meta["openai/fileParams"]."""

    model_config = ConfigDict(extra="forbid")
    download_url: str
    file_id: str
    mime_type: str | None = None
    file_name: str | None = None


File_ = OpenAIFile | None



def build_server(conn: Connector, chatgpt: bool = False):
    from mcp.server.mcpserver import MCPServer
    from mcp_types import ToolAnnotations

    from . import __version__

    import functools

    from mcp.server.mcpserver.exceptions import ToolError

    def plain(fn):
        """A ValueError / OSError is a message for the user (bad path, unknown line), not a crash."""
        @functools.wraps(fn)
        def run(*a, **k):
            try:
                return fn(*a, **k)
            except (ValueError, OSError) as e:
                raise ToolError(str(e)) from None
        return run

    server = MCPServer("own-your-underwriting", title="Own Your Underwriting", version=__version__, instructions=INSTRUCTIONS)
    writes = ToolAnnotations(readOnlyHint=False, destructiveHint=False, idempotentHint=False, openWorldHint=False)
    reads = ToolAnnotations(readOnlyHint=True, destructiveHint=False, idempotentHint=True, openWorldHint=False)

    @server.tool(title="Underwrite a deal", annotations=writes, description=(
        "Underwrite a multifamily deal from files on this computer: rent roll and/or T-12 (.xlsx, .csv, text or scanned "
        ".pdf), plus optional offering memo, A/R aging, tax bill, insurance quote and loan quote. Writes a live Excel "
        "model next to the files (never overwrites) and returns every number with the cells it came from. Errors "
        "come first: show them to the user before anything else. Quote numbers only as returned."))
    @plain
    def underwrite_deal(rent_roll: Path_ = None, t12: Path_ = None, offering_memo: Path_ = None, ar_aging: Path_ = None,
                        tax_bill: Path_ = None, insurance_quote: Path_ = None, loan_quote: Path_ = None,
                        mapping_csv: Annotated[str | None, Field(description="A mapping CSV saved earlier with save_mapping")] = None,
                        as_of: Annotated[str | None, Field(description="Rent roll date, YYYY-MM-DD. Default: the date printed on it")] = None,
                        out_dir: Annotated[str | None, Field(description="Folder for the workbook. Default: next to the files")] = None) -> dict[str, Any]:
        return conn.underwrite_deal(rent_roll, t12, offering_memo, ar_aging, tax_bill, insurance_quote, loan_quote,
                                    mapping_csv, as_of, out_dir)

    @server.tool(title="Review flags", annotations=reads, description=(
        "Every error and warning for a deal (with its cell), every T-12 line with the category the rules gave it "
        "(`needs_check` marks the ones they weren't sure about), rent roll units with a status it couldn't read, and "
        "the category keys remap_lines accepts. Suggest better categories to the user; don't change any until they agree."))
    @plain
    def review_flags(deal_id: str, include_info: Annotated[bool, Field(description="Also list info notes and tie-outs")] = False) -> dict[str, Any]:
        return conn.review_flags(deal_id, include_info)

    @server.tool(title="Remap T-12 lines", annotations=writes, description=(
        "Put T-12 lines in the category the user chose and/or set rent roll unit statuses, then rerun the deal and "
        "rewrite its workbook. Only on the user's say-so. Returns the new results and the headline numbers that changed."))
    @plain
    def remap_lines(deal_id: str,
                    lines: Annotated[dict[str, str] | None, Field(description="T-12 line label exactly as shown -> category key")] = None,
                    unit_status: Annotated[dict[str, str] | None, Field(description="Unit -> occupied, vacant or non_revenue")] = None) -> dict[str, Any]:
        return conn.remap_lines(deal_id, lines, unit_status)

    @server.tool(title="Save mapping", annotations=writes, description=(
        "Save the mapping in use for a deal (built-in rules plus the user's line choices) as a CSV, to reuse on the "
        "next deal from the same manager or software."))
    @plain
    def save_mapping(deal_id: str, path: Annotated[str | None, Field(description="Where to save the .csv. Default: next to the workbook")] = None) -> dict[str, Any]:
        return conn.save_mapping(deal_id, path)

    @server.tool(title="Make IC memo and deck", annotations=writes, description=(
        "Write an IC memo (Word and Markdown) and a deck (PowerPoint) from a finished workbook: every figure read from "
        "the workbook with its cell, blanks shown as a dash, thesis and market left for the deal team. Best after the "
        "user typed their inputs in Excel and saved."))
    @plain
    def make_ic_memo(workbook: Path_ = None, deal_id: Annotated[str | None, Field(description="Or a deal from this session (its workbook as written)")] = None,
                     memo: bool = True, markdown: bool = True, deck: bool = True) -> dict[str, Any]:
        return conn.make_ic_memo(workbook, deal_id, memo, markdown, deck)

    if chatgpt:
        roles = ["rent_roll", "t12", "offering_memo", "ar_aging", "tax_bill", "insurance_quote", "loan_quote"]

        @server.tool(title="Underwrite attached files", annotations=writes, meta={"openai/fileParams": roles}, description=(
            "Underwrite a deal from files attached in this chat: rent roll and/or T-12, plus optional offering memo, "
            "A/R aging, tax bill, insurance quote and loan quote. Files are read in memory and never saved; the "
            "workbook is written to the user's output folder. Errors come first. Quote numbers only as returned."))
        @plain
        def underwrite_attached(rent_roll: File_ = None, t12: File_ = None, offering_memo: File_ = None, ar_aging: File_ = None,
                                tax_bill: File_ = None, insurance_quote: File_ = None, loan_quote: File_ = None,
                                as_of: str | None = None) -> dict[str, Any]:
            given = dict(zip(roles, (rent_roll, t12, offering_memo, ar_aging, tax_bill, insurance_quote, loan_quote)))
            key = {"offering_memo": "om", "ar_aging": "ar"}
            files = {key.get(r, r): fetch_attachment(f.model_dump()) for r, f in given.items() if f is not None}
            return conn.underwrite_bytes(files, as_of)

    return server


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="oyu-mcp", description="Own Your Underwriting as an MCP server for Claude or ChatGPT. "
                                "The AI runs the tool; the math is never AI.")
    p.add_argument("--http", action="store_true", help="Serve Streamable HTTP (for ChatGPT) instead of stdio (Claude Code / Cowork / Desktop)")
    p.add_argument("--host", default="127.0.0.1", help="With --http: address to listen on (default 127.0.0.1, this computer only)")
    p.add_argument("--port", type=int, default=8765, help="With --http: port (default 8765)")
    p.add_argument("--allow-dir", type=Path, action="append", help="With --http: a folder the path tools may read (repeatable). "
                   "Default none: only attached files")
    p.add_argument("--public-host", action="append", default=[], help="With --http: a tunnel host name that may reach this "
                   "server (e.g. abc.ngrok.app), for testing ChatGPT with made-up files only. No sign-in: anyone with the address can "
                   "run the tools. See docs/CONNECTOR.md")
    p.add_argument("--out-dir", type=Path, help="Folder for workbooks, memos and mappings (default: next to the files; "
                   "with --http: ~/Own Your Underwriting)")
    a = p.parse_args(argv)
    try:
        import mcp  # noqa: F401
    except ImportError:
        print('oyu-mcp: install the MCP extra first: pip install "own-your-underwriting[mcp]"', file=sys.stderr)
        return 2
    if a.http:
        conn = Connector(allow_dirs=a.allow_dir or [], out_dir=a.out_dir or Path.home() / "Own Your Underwriting")
        server = build_server(conn, chatgpt=True)
        print(f"oyu-mcp: serving http://{a.host}:{a.port}/mcp (ChatGPT needs an https address that reaches it; see docs/CONNECTOR.md)",
              file=sys.stderr)
        from mcp.server.transport_security import TransportSecuritySettings

        local = ["127.0.0.1", "localhost", "[::1]"]
        security = TransportSecuritySettings(
            allowed_hosts=[f"{h}:*" for h in local] + [f"{h}:*" for h in a.public_host] + a.public_host,
            allowed_origins=[f"http://{h}:*" for h in local] + [f"https://{h}" for h in a.public_host])
        if a.public_host:
            print("oyu-mcp: WARNING: reachable through " + ", ".join(a.public_host) + " with no sign-in. Use made-up files only.",
                  file=sys.stderr)
        server.run("streamable-http", host=a.host, port=a.port, transport_security=security)
    else:
        build_server(Connector(out_dir=a.out_dir), chatgpt=False).run("stdio")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
