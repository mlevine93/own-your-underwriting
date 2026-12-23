"""One call: rent roll + T-12 in, standardized workbook out. Files are processed in memory and never saved."""

from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass, field
from datetime import date

from .coa import DEFAULT_MAPPING, Mapping
from .model import Flag, Metric
from .readers import read_grid, read_sheets
from .reconcile import Check, reconcile
from .rentroll import RentRoll, parse_rent_roll, pick_sheet
from .t12 import T12, parse_t12
from .thresholds import DEFAULTS, Thresholds, using


@dataclass
class Report:
    rent_roll: RentRoll | None
    t12: T12 | None
    flags: list[Flag]
    metrics: list[tuple[str, Metric]]  # (section, metric)
    checks: list[Check] = field(default_factory=list)  # rent roll vs T-12 reconciliation
    # (which file, file name, SHA-256, size in bytes): proves which exact files a workbook came from. The files are not kept.
    inputs: list[tuple[str, str, str, int]] = field(default_factory=list)
    thresholds: Thresholds = DEFAULTS  # the warning thresholds this report was checked against (oyu/thresholds.py)
    om: object | None = None  # an offering memo read by oyu/om.py (OfferingMemo), shown on the Broker vs Actual tab
    docs: list = field(default_factory=list)  # tax bills, insurance and loan quotes (oyu/intake.py), on the Quotes and Bills tab
    ar: object | None = None  # an A/R aging read by oyu/ar.py (Aging), shown on the A/R Aging tab
    labels: list | None = None  # words sorted by Claude (oyu/labels_ai.py), and what we did with each; None = not asked
    market: object | None = None  # public market data (oyu/market.py Market) and/or a firm's market file, on the Market tab

    @property
    def errors(self) -> list[Flag]:
        return [f for f in self.flags if f.severity == "error"]

    @property
    def flag_summary(self) -> str:
        """'0 errors, 1 warning': counts with the right singular or plural."""
        return count_words(len(self.errors), sum(f.severity == "warning" for f in self.flags))


def plural(n: int, word: str) -> str:
    """'1 warning', '2 warnings', '0 errors'."""
    return f"{n} {word}{'' if n == 1 else 's'}"


def count_words(errors: int, warnings: int) -> str:
    """'0 errors, 1 warning': flag counts with the right singular or plural."""
    return f"{plural(errors, 'error')}, {plural(warnings, 'warning')}"


def process(
    rent_roll: tuple[bytes, str] | None = None,
    t12: tuple[bytes, str] | None = None,
    as_of: date | None = None,
    mapping: Mapping | None = None,
    unit_status: dict[str, str] | None = None,
    thresholds: Thresholds | None = None,
    om: tuple[bytes, str] | None = None,
    om_ai: bool = False,
    ai_client=None,
    docs: list[tuple[bytes, str, str]] | None = None,
    docs_ai: bool = False,
    ar: tuple[bytes, str] | None = None,
    market=None,
    market_file: tuple[bytes, str] | None = None,
    labels_ai: bool = False,
    label_answers: list[dict] | None = None,
) -> Report:
    """labels_ai: let Claude sort the words in the files (oyu/labels_ai.py). label_answers: words already sorted for
    this deal, so they aren't asked again; they apply with labels_ai off too."""
    with using(thresholds) as th:
        if labels_ai or label_answers:
            report = _process_sorted(rent_roll, t12, as_of, mapping, unit_status, labels_ai, label_answers or [], ai_client)
        else:
            report = _process(rent_roll, t12, as_of, mapping, unit_status)
    report.thresholds = th
    with using(th):  # the OM / quote / A/R checks read thresholds too (e.g. om_tax_reassess_share)
        if om:
            _add_om(report, om, om_ai, ai_client)
        for d in docs or []:
            _add_doc(report, *d, ai=docs_ai, ai_client=ai_client)
        if ar:
            _add_ar(report, ar)
    if market is not None or market_file:
        _add_market(report, market, market_file)
    changed = [t.key for t, _, c in th.rows() if c]
    if changed:
        report.flags.append(Flag("info", "rent_roll" if rent_roll else "t12", f"Your thresholds file changed {len(changed)} warning threshold(s) from our defaults: "
                                 f"{', '.join(changed)}. The Sources tab lists every threshold in use."))
    return report


def _process(rent_roll, t12, as_of, mapping, unit_status) -> Report:
    report = process_grids(*_grids(rent_roll, t12, mapping), as_of, mapping, unit_status)
    report.inputs = _fingerprints(rent_roll, t12)
    return report


def _process_sorted(rent_roll, t12, as_of, mapping, unit_status, ask: bool, answers: list[dict], client) -> Report:
    """Our rules read the deal first. Claude sorts the words, then the same code runs again with its answers as a
    mapping, so every number is still computed and tied out by code."""
    from . import labels_ai as ai

    mapping = mapping or DEFAULT_MAPPING
    grids = _grids(rent_roll, t12, mapping)
    report = process_grids(*grids, as_of, mapping, unit_status)
    here = {ai._key(w): w for w in ai.collect(report, mapping, set(unit_status or {}))}
    answers = [a for a in answers if ai._key(a) in here]  # only words in these files that the mapping doesn't answer
    known, failed = {ai._key(a) for a in answers}, ""
    if ask:
        try:
            answers = answers + ai.sort_words([w for k, w in here.items() if k not in known], client)
        except ai.LabelsAiError as e:
            failed = str(e)
    if any(a["by"] != "rules" for a in answers):
        report = process_grids(*grids, as_of, ai.learn(mapping, answers, changes_only=True), unit_status)
    order = {"error": 0, "warning": 1, "info": 2}
    report.flags = sorted(report.flags + ai.flags(answers, failed), key=lambda f: order.get(f.severity, 3))
    report.labels = answers
    report.inputs = _fingerprints(rent_roll, t12)
    return report


def _grids(rent_roll, t12, mapping) -> tuple:
    if not rent_roll and not t12:
        raise ValueError("Upload a rent roll, a T-12, or both.")
    return (pick_sheet(read_sheets(*rent_roll), (mapping or DEFAULT_MAPPING).words["header"]) if rent_roll else None,
            read_grid(*t12) if t12 else None)


def _fingerprints(rent_roll, t12) -> list[tuple[str, str, str, int]]:
    return [(role, f[1], hashlib.sha256(f[0]).hexdigest(), len(f[0])) for role, f in (("Rent roll", rent_roll), ("T-12", t12)) if f]


def process_grids(rr_grid, t12_grid, as_of=None, mapping=None, unit_status=None, rr_name: tuple[str, str] | None = None,
                  t12_name: tuple[str, str] | None = None) -> Report:
    """The same as process(), on grids already read (oyu/portfolio.py passes one property's rows cut from a bigger file).
    rr_name / t12_name: the property name and its cell when the caller knows it better than the title rows (a
    'Property:' heading). Thresholds come from the caller's `using()` block. Report.inputs is left for the caller."""
    flags: list[Flag] = []
    rr = parse_rent_roll(rr_grid, as_of=as_of, unit_status=unit_status, mapping=mapping) if rr_grid is not None else None
    if rr is not None and rr_name:
        rr.property_name = rr_name
    units = len(rr.units) if rr else None
    tt = parse_t12(t12_grid, units=units, mapping=mapping) if t12_grid is not None else None
    if tt is not None and t12_name:
        tt.property_name = t12_name
    # What the PDF reader wasn't sure of (see oyu/pdf.py); empty for Excel and CSV.
    for source, grid in (("rent_roll", rr_grid), ("t12", t12_grid)):
        flags += [Flag(sev, source, msg, ref) for sev, msg, ref in getattr(grid, "notes", [])]
    metrics: list[tuple[str, Metric]] = []
    if rr:
        flags += rr.result.flags
        metrics += [("Rent roll", m) for m in rr.result.metrics]
    if tt:
        flags += tt.result.flags
        metrics += [("T-12", m) for m in tt.result.metrics]
    checks: list[Check] = []
    if rr and tt:
        checks, rec_flags = reconcile(rr, tt)
        flags += rec_flags
        for c in checks:
            if c.difference is not None:
                metrics.append(("Cross-check", Metric(c.name + (" (pts)" if c.is_pct else " (difference)"), c.difference, c.basis)))
    if rr and tt and rr.property_name and tt.property_name and _same_name(rr.property_name[0]) != _same_name(tt.property_name[0]):
        flags.append(Flag("warning", "t12", f"The rent roll says '{rr.property_name[0]}' ({rr.property_name[1]}) but the T-12 says '{tt.property_name[0]}'. Check both files are for the same property.", tt.property_name[1]))
    order = {"error": 0, "warning": 1, "info": 2}
    flags.sort(key=lambda f: order.get(f.severity, 3))
    return Report(rr, tt, flags, metrics, checks, [])


def _add_om(report: Report, om: tuple[bytes, str], om_ai: bool = False, ai_client=None) -> None:
    """Read the OM (rules, then the optional AI reader in oyu/om_ai.py) and compare it with the rent roll and T-12.
    Broker numbers never change ours."""
    from .om import compare_flags, read_om
    from .pdf import PdfError

    try:
        memo = read_om(*om)
    except PdfError:
        if not om_ai:
            raise
        memo = None  # scanned: only the AI can look at it, and nothing it reads can be checked
    if om_ai:
        from .om_ai import add_ai

        memo = add_ai(memo, om[0], om[1], ai_client)
    rr, tt = report.rent_roll, report.t12
    noi = None
    if tt and not tt.partial:
        noi = next((m.value for m in tt.result.metrics if m.name == "NOI (T-12)"), None)
    occ = next((m.value for m in rr.result.metrics if m.name == "Physical occupancy"), None) if rr else None
    report.om = memo
    order = {"error": 0, "warning": 1, "info": 2}
    t12_lines = {}
    if tt and not tt.partial:
        for cat in ("taxes", "insurance"):
            t12_lines[cat] = sum(it.total for it in tt.items if it.category == cat) or None
        t12_lines["income"] = next((m.value for m in tt.result.metrics if m.name == "Total income (T-12)"), None)
        t12_lines["expense"] = next((m.value for m in tt.result.metrics if m.name == "Total operating expenses (T-12)"), None)
    report.flags = sorted(report.flags + memo.flags + compare_flags(memo, noi, len(rr.units) if rr else None, occ, t12_lines),
                          key=lambda f: order.get(f.severity, 3))
    report.inputs.append(("Offering memo", om[1], hashlib.sha256(om[0]).hexdigest(), len(om[0])))


def _add_doc(report: Report, data: bytes, name: str, kind: str, ai: bool = False, ai_client=None) -> None:
    """Read a tax bill, insurance quote or loan quote (rules, then the optional AI reader in oyu/intake_ai.py). Values
    are shown next to the input they belong in, never typed into the model."""
    from .intake import KINDS, compare_flags, read_document

    if ai:
        from .intake_ai import read_with_ai

        doc = read_with_ai(data, name, kind, ai_client)
    else:
        doc = read_document(data, name, kind)
    tt = report.t12
    t12_line = {}
    if tt and not tt.partial:
        for cat in ("taxes", "insurance"):
            t12_line[cat] = sum(it.total for it in tt.items if it.category == cat) or None
    report.docs.append(doc)
    order = {"error": 0, "warning": 1, "info": 2}
    report.flags = sorted(report.flags + doc.flags + compare_flags(doc, t12_line.get("taxes"), t12_line.get("insurance")),
                          key=lambda f: order.get(f.severity, 3))
    report.inputs.append((KINDS[kind], name, hashlib.sha256(data).hexdigest(), len(data)))


def _add_ar(report: Report, ar: tuple[bytes, str]) -> None:
    """Read the A/R aging, check each current resident against the rent roll balance, and set past-resident balances
    next to the T-12's bad debt. Warnings only: nothing here changes a rent roll or T-12 number."""
    from .ar import bad_debt_note, compare_rent_roll, read_ar

    aging = read_ar(*ar)
    report.ar = aging
    extra = compare_rent_roll(aging, report.rent_roll) + bad_debt_note(aging, report.t12)
    order = {"error": 0, "warning": 1, "info": 2}
    report.flags = sorted(report.flags + aging.flags + extra, key=lambda f: order.get(f.severity, 3))
    report.inputs.append(("A/R aging", ar[1], hashlib.sha256(ar[0]).hexdigest(), len(ar[0])))


def _add_market(report: Report, market, market_file: tuple[bytes, str] | None) -> None:
    """Attach market data fetched beforehand (oyu/market.py fetch_market, which is the only step that goes online) and
    read the firm's own market export. Context only: nothing here changes a rent roll or T-12 number."""
    from .market import Market
    from .market_file import read_market_file

    mk = market if market is not None else Market()
    if market_file:
        mk.file = read_market_file(*market_file)
        mk.flags = mk.flags + mk.file.flags
        report.inputs.append(("Market file", market_file[1], hashlib.sha256(market_file[0]).hexdigest(), len(market_file[0])))
    report.market = mk
    order = {"error": 0, "warning": 1, "info": 2}
    report.flags = sorted(report.flags + mk.flags, key=lambda f: order.get(f.severity, 3))


def _same_name(name: str) -> str:
    """Property names compared loosely: case, punctuation and a trailing '(...)' note don't count."""
    return re.sub(r"[^a-z0-9]", "", re.sub(r"\(.*?\)\s*$", "", name.lower()))


# The workbook writer lives in workbook.py; imported here so `from oyu.pipeline import to_workbook` keeps working.
from .workbook import to_workbook  # noqa: E402,F401
