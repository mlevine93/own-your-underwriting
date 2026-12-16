"""Read the documents that come in during diligence: a property tax bill, an insurance quote, a loan quote or term sheet.

Rules only, text PDFs only (same reader as offering memos: oyu/pdf.py). A value is taken only from a line that STARTS
with a known label ("Total Tax Due", "Annual Premium", "Interest Rate", "Amortization"), never from a sentence.
Every value keeps its page and line ("tax-bill.pdf p1 L9") and the line it came from.

Nothing here types into your model. The "Quotes and Bills" tab (oyu/intake_tab.py) shows each value next to the input
cell it belongs in and whether what you typed matches, so you decide. Flag, never guess: two different values for the
same thing are both listed in a warning and left blank; a floating rate line ("SOFR + 2.75%") is never read as a fixed
rate; a term given in months is shown in years with the months it came from.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from .model import Flag
from .om import _label_match, _value
from .pdf import PdfError, _lines, _page_chars
from .readers import parse_number

KINDS = {"tax": "Property tax bill", "insurance": "Insurance quote", "loan": "Loan quote"}

# kind -> [(key, label, label pattern anchored at line start, value kind)]. More specific patterns first.
FIELDS: dict[str, list[tuple[str, str, str, str]]] = {
    "tax": [
        ("tax_year", "Tax year", r"tax\s+year|(fiscal|levy)\s+year", "year"),
        ("parcel", "Parcel / account", r"parcel(\s+(id|number|no\.?))?|apn|(tax\s+)?account(\s+(number|no\.?))?|folio(\s+number)?", "text"),
        ("assessed_value", "Assessed (taxable) value", r"(total\s+)?(assessed|taxable)\s+value", "money"),
        ("market_value", "Market value (county)", r"(total\s+)?(just|market|appraised|fair\s+market)\s+value", "money"),
        ("millage", "Millage (tax $ per $1,000)", r"(total\s+)?millage(\s+rate)?|mill\s+rate|tax\s+rate\s+(per|/)\s*\$?\s*1,?000", "mills"),
        ("tax_rate_pct", "Tax rate (% of assessed value)", r"(total\s+)?tax\s+rate", "pct"),
        ("total_tax", "Total tax", r"total\s+(taxes|tax)(\s+(due|levied|amount|bill))?|total\s+amount\s+(due|levied)|gross\s+tax(es)?|annual\s+tax(es)?", "money"),
    ],
    "insurance": [
        ("policy_period", "Policy period", r"policy\s+(period|term)|term\s+of\s+coverage", "text"),
        ("premium", "Annual premium", r"(total\s+)?(annual\s+)?premium(\s+total)?|total\s+(annual\s+)?cost", "money"),
        ("tiv", "Total insured value", r"total\s+insured\s+values?|tiv|(blanket\s+)?building\s+(limit|coverage)", "money"),
        ("wind_deductible", "Wind / named storm deductible", r"(named\s+storm|wind(storm)?|wind\s*/\s*hail|hail)(\s*/\s*hail)?\s+deductible", "money_or_pct"),
        ("deductible", "Deductible (all other perils)", r"(aop\s+|all\s+other\s+perils\s+)?(property\s+)?deductible", "money"),
    ],
    "loan": [
        ("loan_amount", "Loan amount", r"(maximum\s+|max\.?\s+|initial\s+)?loan\s+(amount|proceeds)|proceeds", "money"),
        ("spread", "Floating rate spread", r"spread|margin", "pct_or_bps"),
        ("index", "Rate index", r"index", "text"),
        ("rate", "Interest rate (fixed)", r"(fixed\s+)?(interest|note|coupon)\s+rate|rate", "rate"),
        ("io_years", "Interest-only period", r"interest[\s-]+only(\s+period)?|i/?o(\s+period)?", "years"),
        ("amort_years", "Amortization", r"amortization(\s+(period|schedule))?", "years"),
        ("term_years", "Loan term", r"(loan\s+)?term|maturity", "years"),
        ("max_ltv", "Max loan-to-value", r"(max(imum)?\.?\s+)?(ltv|loan[\s-]+to[\s-]+value)", "pct"),
        ("min_dscr", "Min DSCR", r"(min(imum)?\.?\s+)?(dscr|debt\s+service\s+coverage(\s+ratio)?)", "ratio"),
        ("min_debt_yield", "Min debt yield", r"(min(imum)?\.?\s+)?debt\s+yield", "pct"),
        ("fee", "Origination fee", r"(origination|lender|loan|placement)\s+fee", "pct"),
    ],
}

_FLOATING = re.compile(r"\b(sofr|libor|treasury|ust|prime|index|bps|basis\s+points|\+)", re.IGNORECASE)
_YEARS = re.compile(r"(\d+(?:\.\d+)?)\s*(years?|yrs?|months?|mos?)\b", re.IGNORECASE)


@dataclass
class DocFact:
    key: str
    label: str
    value: float | str
    ref: str  # "loan.pdf p1 L7"
    quote: str  # the printed line
    note: str = ""  # how a printed value was converted, e.g. "120 months / 12"


@dataclass
class Document:
    kind: str  # "tax" | "insurance" | "loan"
    name: str
    pages: int
    facts: dict[str, DocFact] = field(default_factory=dict)
    flags: list[Flag] = field(default_factory=list)

    @property
    def title(self) -> str:
        return KINDS[self.kind]


def _years(text: str) -> tuple[float, str] | None:
    hits = {(float(m.group(1)), m.group(2).lower()) for m in _YEARS.finditer(text)}
    if len(hits) != 1:
        return None
    n, unit = hits.pop()
    if unit.startswith("mo"):
        return n / 12, f"{n:g} months / 12"
    return n, ""


def _read(text: str, kind: str) -> tuple[float | str, str] | None:
    """(value, note) for the text after the label, or None when there's no single clear value of that kind."""
    t = text.strip(" :-–—\t")
    if kind == "text":
        return (t, "") if t else None
    if kind == "years":
        return _years(t)
    if kind == "mills":
        nums = [parse_number(m.group(0)) for m in re.finditer(r"\d+(?:\.\d+)?", t)]
        nums = [n for n in nums if n is not None and 0 < n < 200]
        return (nums[0], "") if len(set(nums)) == 1 and "%" not in t else None
    if kind == "ratio":
        nums = {parse_number(m.group(1)) for m in re.finditer(r"(\d+(?:\.\d+)?)\s*x?\b", t)}
        nums = {n for n in nums if n is not None and 0.5 <= n <= 5}
        return (nums.pop(), "") if len(nums) == 1 else None
    if kind == "rate":
        if _FLOATING.search(t):
            return None  # "SOFR + 2.75%" is a spread over an index, not a fixed rate
        v = _value(t, "pct")
        return (v, "") if v is not None else None
    if kind == "pct_or_bps":
        m = re.search(r"(\d+(?:\.\d+)?)\s*(bps|basis\s+points)\b", t, re.IGNORECASE)
        if m:
            return float(m.group(1)) / 10000, f"{m.group(1)} bps / 10,000"
        v = _value(t, "pct")
        return (v, "") if v is not None else None
    if kind == "money_or_pct":
        v = _value(t, "pct")
        if v is not None:
            return v, "% of insured value"
        v = _value(t, "money")
        return (v, "") if v is not None else None
    v = _value(t, kind)
    return (v, "") if v is not None else None


def read_document(data: bytes, name: str, kind: str) -> Document:
    if kind not in KINDS:
        raise ValueError(f"Unknown document type {kind!r}; use one of {', '.join(KINDS)}.")
    pages = _page_chars(data)
    if not pages or not any(chars for _, chars, _ in pages):
        raise PdfError(f"{name} has no text in it (it looks scanned). This reader needs a text PDF.")
    doc = Document(kind, name, len(pages))
    seen: dict[str, list[DocFact]] = {}
    for p, (height, chars, _) in enumerate(pages, start=1):
        for ln in _lines(p, height, chars):
            text = ln.text.strip()
            if not text:
                continue
            for key, label, pat, vkind in FIELDS[kind]:
                m = _label_match(pat, text)
                if not m:
                    continue
                got = _read(text[m.end():], vkind)
                if got is not None:
                    v = round(got[0], 10) if isinstance(got[0], float) else got[0]  # 6.15% is 0.0615, not 0.06150000000000001
                    seen.setdefault(key, []).append(DocFact(key, label, v, f"{name} p{p} L{ln.number}", text, got[1]))
                elif key == "rate" and _FLOATING.search(text):
                    doc.flags.append(Flag("info", "docs", f"{name}: the rate is floating (\"{text}\"), so no fixed rate was read. "
                                          "The spread, if printed on its own line, is shown instead.", f"{name} p{p} L{ln.number}"))
                break
    for key, hits in seen.items():
        vals = {round(h.value, 6) if isinstance(h.value, float) else h.value for h in hits}
        if len(vals) == 1:
            doc.facts[key] = hits[0]
        else:
            listed = "; ".join(f"{show(h)} at {h.ref}" for h in hits)
            doc.flags.append(Flag("warning", "docs", f"{name} gives different values for {hits[0].label.lower()}: {listed}. "
                                  "Left blank; check which one is right.", hits[0].ref))
    if doc.facts:
        doc.flags.append(Flag("info", "docs", f"Read {len(doc.facts)} value(s) from {name} ({doc.title.lower()}). Shown on the Quotes and "
                              "Bills tab next to the input each belongs in; nothing was typed into your model.", ""))
    else:
        doc.flags.append(Flag("warning", "docs", f"Found nothing to read in {name} as a {doc.title.lower()}. This reader needs lines "
                              "that start with a label, like 'Total Tax Due  $116,912.40' or 'Interest Rate  6.15%'.", ""))
    return doc


def show(f: DocFact) -> str:
    v = f.value
    if isinstance(v, str):
        return v
    if f.key in ("millage",):
        return f"{v:,.4f}"
    if f.key in ("min_dscr",):
        return f"{v:.2f}x"
    if f.key.endswith("years"):
        return f"{v:g} years"
    if f.key in ("tax_year",):
        return f"{v:.0f}"
    if f.key in ("tax_rate_pct", "rate", "spread", "max_ltv", "min_debt_yield", "fee") or f.note == "% of insured value":
        return f"{v:.3%}"
    return f"${v:,.2f}" if v != int(v) else f"${v:,.0f}"


def compare_flags(doc: Document, t12_taxes: float | None, t12_insurance: float | None) -> list[Flag]:
    """How a bill or quote compares with the T-12. Info only: a new owner's taxes and insurance are expected to differ."""
    out = []
    if doc.kind == "tax" and "total_tax" in doc.facts and t12_taxes:
        f = doc.facts["total_tax"]
        out.append(Flag("info", "docs", f"The tax bill's total ({show(f)}) is {f.value - t12_taxes:+,.0f} vs the T-12 real estate taxes "
                        f"({t12_taxes:,.0f}). It's the current owner's bill; taxes after a sale may be reassessed (Quick Underwrite rows 14-15).",
                        f.ref))
    if doc.kind == "insurance" and "premium" in doc.facts and t12_insurance:
        f = doc.facts["premium"]
        out.append(Flag("info", "docs", f"The insurance quote's premium ({show(f)}) is {f.value - t12_insurance:+,.0f} vs the T-12 "
                        f"insurance ({t12_insurance:,.0f}).", f.ref))
    return out
