"""Read an offering memorandum (OM) or broker package PDF: headline facts and the broker's financial summary.

Rules only. The PDF's own text is read with positions (oyu/pdf.py), then:
  - a fact is taken only from a line that STARTS with a known label ("Asking Price", "Units", "Year Built",
    "Occupancy", "Cap Rate"...), never from a sentence in the narrative;
  - a financial line ("Effective Gross Income", "Total Operating Expenses", "Net Operating Income"...) takes its
    numbers by column, matched to the header printed above it on the same page ("T-12", "Year 1 Pro Forma").
Every value keeps its page and line ("om.pdf p2 L7") and the words it came from.

Broker numbers stay the broker's: they're shown next to your own files on the "Broker vs Actual" tab and never
replace a number from the rent roll or T-12, and never fill an input for you.

Flag, never guess: two different values for the same fact are both shown in a warning and the fact is left blank;
a broker table whose income less expenses doesn't equal its NOI gets a warning; a scanned OM is refused.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from .model import Flag
from .pdf import PdfError, _lines, _page_chars, _Seg
from .readers import parse_number

# ---------------------------------------------------------------- what we look for

# key: (label pattern anchored at the start of a line, kind). Order matters: more specific first.
FACTS: list[tuple[str, str, str, str]] = [
    ("price_per_unit", "Price per unit", r"(asking\s+|offering\s+)?price\s*(per|/)\s*(unit|door)\b", "money"),
    ("price_per_sf", "Price per sq ft", r"(asking\s+|offering\s+)?price\s*(per|/)\s*(sq\.?\s*ft|square\s+f(oo|ee)t|sf|psf)\b", "money"),
    ("price", "Asking price", r"(asking|offering|list(ing)?|purchase|sale|guidance)\s+price\b|price\s+guidance\b|pricing\b", "money"),
    ("cap_pro_forma", "Pro forma cap rate", r"(pro[\s-]?forma|year\s*1|stabilized|projected)\s+cap(italization)?\s+rate\b", "pct"),
    ("cap_in_place", "In-place cap rate", r"((in[\s-]?place|current|actual|t-?12|trailing|going[\s-]?in)\s+)?cap(italization)?\s+rate\b", "pct"),
    # "Units Renovated to Date 62" or "Units Remaining 154" is a different fact: a word right after "Units" means it isn't the unit count.
    ("units", "Units", r"(total\s+|number\s+of\s+|no\.?\s+of\s+)?(apartment\s+|residential\s+)?units\b(?!\s+[a-z])|unit\s+count\b", "count"),
    ("year_built", "Year built", r"year\s+built\b|built\b|construct(ed|ion)\s+(year|date)?\b", "year"),
    ("occupancy", "Occupancy", r"(current\s+|physical\s+|economic\s+)?occupancy\b|(percent|%)\s+occupied\b|occupied\b", "pct"),
    ("rentable_sf", "Rentable sq ft", r"(net\s+|total\s+)?rentable\s+(area|square\s+f(oo|ee)t|sq\.?\s*ft|sf)\b|(total\s+)?(net\s+)?rentable\s+sf\b", "count"),
]

# Broker financial summary lines -> our keys. Label must be the whole first piece of text on the line.
LINES: list[tuple[str, str, str]] = [
    ("gpr", "Gross potential rent", r"(gross\s+)?(potential|scheduled)\s+(rent(al)?\s*(income|revenue)?|income)|gpr|market\s+rent"),
    ("vacancy", "Vacancy and credit loss", r"(less[:\s]+)?(physical\s+|economic\s+)?vacancy(\s*(&|and)\s*(credit|collection)\s+loss)?(\s+loss)?"),
    ("other_income", "Other income", r"(total\s+)?other\s+income"),
    ("income", "Total income", r"effective\s+gross\s+(income|revenue)|egi|total\s+(income|revenue)s?|total\s+operating\s+income"),
    ("taxes", "Real estate taxes", r"(real\s+estate|property|ad\s+valorem)\s+tax(es)?|taxes"),
    ("insurance", "Insurance", r"(property\s+)?insurance"),
    ("expense", "Total operating expenses", r"total\s+(operating\s+)?expenses|total\s+opex|operating\s+expenses\s+total"),
    ("noi", "Net operating income", r"net\s+operating\s+income|noi"),
]

# A column header that means "what actually happened" (compared to your T-12) vs a projection.
ACTUAL_HEADER = re.compile(r"t-?\s?12|ttm|trailing|actual|historical|in[\s-]?place|as\s+reported|current", re.I)
PROJECTED_HEADER = re.compile(r"pro[\s-]?forma|year\s*\d|yr\s*\d|projected|budget|stabilized|underwrit", re.I)

_NUM = re.compile(r"\(?-?\$?\s?\d[\d,]*(\.\d+)?\s?%?\)?")


@dataclass
class OmFact:
    key: str
    label: str
    value: float
    ref: str  # "om.pdf p2 L7"
    quote: str  # the whole printed line


@dataclass
class OmLine:
    key: str
    label: str  # our name for it
    printed: str  # the label as the OM prints it
    values: dict[str, tuple[float, str]] = field(default_factory=dict)  # column header -> (value, ref)


@dataclass
class OfferingMemo:
    name: str
    pages: int
    facts: dict[str, OmFact] = field(default_factory=dict)
    columns: list[str] = field(default_factory=list)  # broker table column headers, in print order
    lines: dict[str, OmLine] = field(default_factory=dict)
    flags: list[Flag] = field(default_factory=list)

    def actual_column(self) -> str | None:
        """The broker column that reports history (T-12, actual), if there is exactly one."""
        cols = [c for c in self.columns if ACTUAL_HEADER.search(c) and not PROJECTED_HEADER.search(c)]
        return cols[0] if len(cols) == 1 else None


def _value(text: str, kind: str) -> float | None:
    """The one value of the right kind in `text`, or None when there is none or more than one different one."""
    found: list[float] = []
    for m in _NUM.finditer(text):
        tok = m.group(0).strip()
        v = parse_number(tok.replace(" ", ""))
        if v is None:
            continue
        if kind == "pct":
            if not tok.rstrip(")").endswith("%"):
                continue
        elif kind == "money":
            if tok.endswith("%") or abs(v) < 1000:
                continue
        elif kind == "year":
            if not (tok.isdigit() and 1800 <= v <= 2100):
                continue
        elif kind == "count":
            if tok.endswith("%") or "$" in tok or v <= 0 or (v != int(v)):
                continue
        found.append(v)
    distinct = sorted(set(found))
    return distinct[0] if len(distinct) == 1 else None


def _is_number(s: str) -> bool:
    t = s.strip()
    return bool(t) and parse_number(t.replace(" ", "")) is not None


def _label_match(pattern: str, text: str) -> re.Match | None:
    return re.match(rf"\s*({pattern})\s*(:|-|–|—|\s|$)", text, re.I)


def read_om(data: bytes, name: str) -> OfferingMemo:
    pages = _page_chars(data)
    if not pages or not any(chars for _, chars, _ in pages):
        raise PdfError(f"{name} has no text in it (it looks scanned). The rules-only OM reader needs a text PDF.")
    om = OfferingMemo(name, len(pages))
    seen: dict[str, list[OmFact]] = {}
    line_hits: dict[str, list[tuple[OmLine, str]]] = {}
    for p, (height, chars, _) in enumerate(pages, start=1):
        lines = _lines(p, height, chars)
        header: list[_Seg] | None = None
        for ln in lines:
            text = ln.text.strip()
            if not text:
                continue
            ref = f"{name} p{p} L{ln.number}"
            segs = ln.segs
            nums = [s for s in segs[1:] if _is_number(s.text)]
            # A header row for a financial table: 2+ pieces of text, none of them numbers, right of a label column.
            if len(segs) >= 2 and not any(_is_number(s.text) for s in segs) and all(len(s.text) <= 40 for s in segs) \
                    and any(ACTUAL_HEADER.search(s.text) or PROJECTED_HEADER.search(s.text) for s in segs):
                # Every header piece is kept for lining numbers up, so a number under "Per Unit" or "% of EGI" lands there
                # (and is skipped) instead of under the nearest T-12 or pro forma column.
                header = [s for s in segs if s.text.strip()]
                continue
            # Financial line: first piece is a known label, the rest are numbers lined up under the header.
            first = segs[0].text.strip().rstrip(":")
            fin = next(((k, lab) for k, lab, pat in LINES if re.fullmatch(rf"({pat})", first, re.I)), None)
            if fin and nums and header:
                ol = OmLine(fin[0], fin[1], first)
                for s in nums:
                    col = _nearest(s, header)
                    v = parse_number(s.text.strip().replace(" ", ""))
                    if col is None or v is None or not (ACTUAL_HEADER.search(col.text) or PROJECTED_HEADER.search(col.text)):
                        continue  # a per-unit, per-sq-ft or % column: not a T-12 or pro forma number
                    name_ = col.text.strip()
                    if name_ in ol.values and abs(ol.values[name_][0] - v) > 0.5:
                        om.flags.append(Flag("warning", "om", f"Two numbers on '{first}' sit under the {name_} column ({ol.values[name_][0]:,.0f} "
                                             f"and {v:,.0f}) at {ref}. The first is used; check the PDF.", ref))
                        continue
                    ol.values.setdefault(name_, (v, ref))
                if ol.values:
                    line_hits.setdefault(fin[0], []).append((ol, ref))
                    for c in ol.values:
                        if c not in om.columns:
                            om.columns.append(c)
                continue
            # Headline fact: the line starts with a known label.
            for key, label, pat, kind in FACTS:
                m = _label_match(pat, text)
                if not m:
                    continue
                v = _value(text[m.end():], kind)
                if v is not None:
                    seen.setdefault(key, []).append(OmFact(key, label, v, ref, text))
                break
    for key, hits in seen.items():
        vals = sorted({round(h.value, 6) for h in hits})
        if len(vals) == 1:
            om.facts[key] = hits[0]
        else:
            listed = "; ".join(f"{_show(h.value, key)} at {h.ref}" for h in hits)
            om.flags.append(Flag("warning", "om", f"The OM gives different values for {hits[0].label.lower()}: {listed}. "
                                 "Left blank on the Broker vs Actual tab; check which one is right.", hits[0].ref))
    for key, hits in line_hits.items():
        first, ref = hits[0]
        for other, oref in hits[1:]:
            for c, (v, _) in other.values.items():
                if c in first.values and abs(first.values[c][0] - v) > 1:
                    om.flags.append(Flag("warning", "om", f"The OM prints {first.label.lower()} ({c}) twice with different numbers: "
                                         f"{first.values[c][0]:,.0f} at {first.values[c][1]} and {v:,.0f} at {oref}. The first is used.", oref))
        om.lines[key] = first
    _foot(om)
    found = len(om.facts) + sum(len(ol.values) for ol in om.lines.values())
    if found:
        om.flags.append(Flag("info", "om", f"Read {len(om.facts)} fact(s) and {sum(len(ol.values) for ol in om.lines.values())} financial "
                             f"number(s) from {name} ({om.pages} pages). Broker numbers are shown as printed; nothing in your model was changed.",
                             ""))
    else:
        om.flags.append(Flag("warning", "om", f"Found no labeled facts or financial summary in {name}. The rules-only reader needs "
                             "lines like 'Asking Price  $10,000,000' or a table with T-12 / Pro Forma columns.", ""))
    return om


def _nearest(seg: _Seg, header: list[_Seg]) -> _Seg | None:
    """The header piece this number sits under: most overlap, else the closest right edge (numbers are right-aligned)."""
    best, best_ov = None, 0.0
    for h in header:
        ov = min(seg.x1, h.x1) - max(seg.x0, h.x0)
        if ov > best_ov:
            best, best_ov = h, ov
    if best is not None:
        return best
    return min(header, key=lambda h: abs(h.x1 - seg.x1)) if header else None


def _foot(om: OfferingMemo) -> None:
    """Broker's own math: total income less total expenses should be NOI in every column that has all three."""
    inc, exp, noi = om.lines.get("income"), om.lines.get("expense"), om.lines.get("noi")
    if not (inc and exp and noi):
        return
    for c in om.columns:
        if c in inc.values and c in exp.values and c in noi.values:
            i, e, n = inc.values[c][0], abs(exp.values[c][0]), noi.values[c][0]
            if abs(i - e - n) > 1:
                om.flags.append(Flag("warning", "om", f"The OM's {c} column doesn't foot: total income {i:,.0f} less expenses {e:,.0f} is "
                                     f"{i - e:,.0f}, but it prints NOI {n:,.0f}.", noi.values[c][1]))


def _show(v: float, key: str) -> str:
    if key.startswith("cap") or key == "occupancy":
        return f"{v:.2%}"
    if key in ("units", "year_built", "rentable_sf"):
        return f"{v:,.0f}"
    return f"${v:,.0f}"


PF_LINE_NAMES = {"taxes": "taxes", "insurance": "insurance", "expense": "total operating expenses"}


def compare_flags(om: OfferingMemo, noi_t12: float | None, units: int | None, occupancy: float | None,
                  t12_lines: dict[str, float] | None = None) -> list[Flag]:
    """Where the broker's numbers differ from your own files. Warnings, never changes.

    t12_lines: your T-12's taxes / insurance / total operating expenses (positive). A broker projection below what the
    property actually spent, or taxes that barely move although the OM prices a sale, is the usual place an OM is rosy."""
    out: list[Flag] = []
    from .thresholds import current

    reassess = current()["om_tax_reassess_share"]
    for col in om.columns:
        if not PROJECTED_HEADER.search(col) or ACTUAL_HEADER.search(col):
            continue
        for key, name in PF_LINE_NAMES.items():
            line, mine = om.lines.get(key), (t12_lines or {}).get(key)
            if not line or col not in line.values or not mine:
                continue
            b, ref = abs(line.values[col][0]), line.values[col][1]
            if b < mine - 1:
                out.append(Flag("warning", "om", f"The OM's {col} {name} ({b:,.0f}) is below your T-12 ({mine:,.0f}; {b - mine:+,.0f}, "
                                f"{(b - mine) / mine:+.1%}). Ask what it's based on before using it.", ref))
            elif key == "taxes" and reassess is not None and "price" in om.facts and b < mine * (1 + reassess):
                out.append(Flag("warning", "om", f"The OM's {col} taxes ({b:,.0f}) are {(b - mine) / mine:+.1%} over your T-12 ({mine:,.0f}), "
                                f"but the OM prices a sale ({om.facts['price'].value:,.0f}). A sale often resets the assessed value: "
                                "check reassessed taxes on Quick Underwrite rows 14-15.", ref))
    col = om.actual_column()
    noi = om.lines.get("noi")
    if col and noi and col in noi.values and noi_t12 is not None:
        b = noi.values[col][0]
        if abs(b - noi_t12) > 1:
            out.append(Flag("warning", "om", f"The OM's {col} NOI is {b:,.0f}; the T-12 you uploaded shows {noi_t12:,.0f} "
                            f"({b - noi_t12:+,.0f}, {((b - noi_t12) / noi_t12) if noi_t12 else 0:+.1%}). Ask the broker what's adjusted.",
                            noi.values[col][1]))
        # Split the NOI gap: is the broker's history higher on income, lower on expenses, or both?
        for key, name, mine in (("income", "total income", (t12_lines or {}).get("income")),
                                ("expense", "total operating expenses", (t12_lines or {}).get("expense"))):
            line = om.lines.get(key)
            if line and col in line.values and mine and abs(abs(line.values[col][0]) - mine) > 1:
                b = abs(line.values[col][0])
                out.append(Flag("warning", "om", f"The OM's {col} {name} is {b:,.0f}; your T-12 shows {mine:,.0f} ({b - mine:+,.0f}).",
                                line.values[col][1]))
    f = om.facts.get("units")
    if f and units is not None and int(f.value) != units:
        out.append(Flag("warning", "om", f"The OM says {f.value:,.0f} units; the rent roll lists {units}.", f.ref))
    f = om.facts.get("occupancy")
    if f and occupancy is not None and abs(f.value - occupancy) > 0.005:
        out.append(Flag("warning", "om", f"The OM says {f.value:.1%} occupancy; the rent roll shows {occupancy:.1%} physical occupancy.", f.ref))
    return out
