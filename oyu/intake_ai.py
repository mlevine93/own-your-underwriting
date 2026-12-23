"""Optional AI reader for tax bills, insurance quotes and loan quotes: Claude reads the PDF, code checks every answer.

Same rules as the offering memo AI reader (oyu/om_ai.py), which this reuses:
  - Self-host only, with your own Anthropic API key (or `ant auth login`). Off unless you ask (`oyu --docs-ai`).
  - Claude must give, for every value, the page and the exact words printed there. Code checks that the words are
    on that page's own text layer and that the value is one of the numbers in them. Anything that fails is not used;
    it becomes a warning naming the page to look at.
  - The rules reader (oyu/intake.py) runs first and wins. Claude only fills what the rules left blank; where the two
    disagree, the rules value stays and you get a warning.
  - The same conversions as the rules reader, and only these: "24 months" is 2 years, "275 bps" is 2.75%, "6.15%" is
    0.0615. A floating rate ("SOFR + 2.75%") is never taken as a fixed rate. Nothing is typed into your model: values
    land on the Quotes and Bills tab next to the input they belong in.
  - A scanned PDF has no text layer, so nothing Claude reads from it can be checked: every value becomes a warning
    with its page and quote, and none is used.

Where the file goes: the whole PDF is sent to Anthropic's API under your own API account and its terms.
"""

from __future__ import annotations

from .intake import _FLOATING, FIELDS, KINDS, DocFact, Document, read_document, show
from .model import Flag
from .om_ai import _ai_ref, _short, ask_claude, check, page_texts
from .pdf import PdfError

PCT_KINDS = {"pct", "rate", "pct_or_bps", "money_or_pct"}


def numeric_fields(kind: str) -> list[tuple[str, str, str]]:
    """(key, label, value kind) for the values Claude may read; free-text fields stay with the rules reader."""
    return [(k, lab, vk) for k, lab, _, vk in FIELDS[kind] if vk != "text"]


def schema(kind: str) -> dict:
    return {
        "type": "object",
        "properties": {"facts": {"type": "array", "items": {
            "type": "object",
            "properties": {
                "key": {"type": "string", "enum": [k for k, _, _ in numeric_fields(kind)]},
                "value": {"type": "number"},
                "page": {"type": "integer"},
                "quote": {"type": "string"},
            },
            "required": ["key", "value", "page", "quote"],
            "additionalProperties": False,
        }}},
        "required": ["facts"],
        "additionalProperties": False,
    }


def prompt(kind: str) -> str:
    keys = "; ".join(f"{k}: {lab.lower()}" for k, lab, _ in numeric_fields(kind))
    return f"""This PDF is a {KINDS[kind].lower()} for a multifamily property. Pull out values that are printed in it.
A program will check every answer against the page, so copy, don't compute.

Values (key: meaning): {keys}.

Rules:
- Only values printed in the document. Never calculate, add up, annualize or infer one. If it isn't printed, leave it out.
- page: the 1-based page number of the PDF page where the value is printed.
- quote: the shortest run of text copied exactly from that page that contains both what the value is and the number
  itself, for example "Total Tax Due $116,914.97" or "a fixed rate of 6.150%".
- value: the number as printed, with only these conversions: percentages as decimals (6.15% -> 0.0615), basis points
  as decimals (275 bps -> 0.0275), periods in years (24 months -> 2).
- A floating rate (an index such as SOFR plus a spread) is not a fixed interest rate: give the spread, never a rate.
- If the document prints two different values for the same thing, give both; the program will flag the conflict."""


def _check(item: dict, pages: list[str], vkind: str, key: str) -> tuple[str | None, str]:
    """(why it fails or None, conversion note). The value has to be in the quote as printed or by one stated conversion."""
    quote = str(item.get("quote", ""))
    if key == "rate" and _FLOATING.search(quote):
        return "the quote is a floating rate, not a fixed one", ""
    q = quote.lower()
    if vkind == "years" and "month" in q and "year" not in q:  # "24 months" must come back as 2, never as 24 years
        v = item.get("value")
        if isinstance(v, (int, float)) and check({**item, "value": v * 12}, pages) is None:
            return None, f"{v * 12:g} months / 12"
        why = check(item, pages)
        if why is None or "isn't one of the numbers" in why:
            why = "the quote is in months, and the value isn't those months in years"
        return why, ""
    pct = vkind in PCT_KINDS and not (vkind == "money_or_pct" and abs(item.get("value") or 0) >= 1)
    why = check(item, pages, pct=pct)
    if why is None or "isn't one of the numbers" not in why or not isinstance(item.get("value"), (int, float)):
        note = "% of insured value" if why is None and vkind == "money_or_pct" and pct else ""
        return why, note
    v = float(item["value"])
    if vkind == "pct_or_bps" and ("bps" in q or "basis point" in q) and check({**item, "value": round(v * 10000, 6)}, pages) is None:
        return None, f"{v * 10000:g} bps / 10,000"
    return why, ""


def read_with_ai(data: bytes, name: str, kind: str, client=None) -> Document:
    """Rules first (oyu/intake.py), then Claude for the blanks. A scanned PDF goes straight to Claude, unchecked."""
    try:
        doc = read_document(data, name, kind)
    except PdfError:
        doc = None
    pages = page_texts(data)  # a damaged or password PDF raises PdfError with a plain message
    if doc is None:
        doc = Document(kind, name, len(pages))
    answer, model = ask_claude(data, client, schema(kind), prompt(kind))
    fields = {k: (lab, vk) for k, lab, vk in numeric_fields(kind)}
    unchecked: list[Flag] = []
    seen: dict[str, list[DocFact]] = {}
    for it in answer.get("facts", []) or []:
        key = it.get("key")
        if key not in fields:
            continue
        label, vkind = fields[key]
        why, note = _check(it, pages, vkind, key)
        p = it.get("page")
        if why:
            unchecked.append(Flag("warning", "docs", f"AI read {label.lower()} = {_fmt(it.get('value'), key)} in {name} on page {p} "
                                  f"(\"{_short(it.get('quote'))}\"), but {why}. Not used; check page {p}.", f"{name} p{p}"))
            continue
        v = round(float(it["value"]), 10)
        seen.setdefault(key, []).append(DocFact(key, label, v, _ai_ref(name, p, it["quote"]), " ".join(str(it["quote"]).split()), note))
    used = 0
    for key, hits in seen.items():
        vals = sorted({round(h.value, 6) for h in hits})
        rules = doc.facts.get(key)
        if rules is not None:
            if isinstance(rules.value, (float, int)) and any(abs(v - rules.value) > 1e-6 for v in vals):
                doc.flags.append(Flag("warning", "docs", f"AI read {hits[0].label.lower()} in {name} as {', '.join(show(h) for h in hits)}; "
                                      f"the rules reader found {show(rules)} at {rules.ref}. The rules value is used; check which is right.",
                                      rules.ref))
            continue
        if len(vals) > 1:
            listed = "; ".join(f"{show(h)} at {h.ref}" for h in hits)
            doc.flags.append(Flag("warning", "docs", f"{name} gives different values for {hits[0].label.lower()} (AI): {listed}. "
                                  "Left blank; check which one is right.", hits[0].ref))
            continue
        doc.facts[key] = hits[0]
        used += 1
    if used:  # the rules reader's "found nothing" no longer holds
        doc.flags = [f for f in doc.flags if not f.message.startswith("Found nothing to read in")]
    doc.flags.extend(unchecked)
    doc.flags.append(Flag("info", "docs", f"AI reader ({model}) added {used} value(s) from {name} that the rules reader left blank; "
                          f"{len(unchecked)} more couldn't be checked against the page and weren't used. The PDF was sent to "
                          "Anthropic's API under your own API account.", ""))
    return doc


def _fmt(v, key: str) -> str:
    if not isinstance(v, (int, float)):
        return str(v)
    return show(DocFact(key, "", float(v), "", ""))

