"""Optional AI reader for offering memos: Claude reads the PDF, code checks every answer against the page.

Self-host only, with your own Anthropic API key (or `ant auth login`). Off unless you ask for it (`oyu --om-ai`).

How it stays honest:
  - Claude must return, for every value, the page it's on and the exact words printed there.
  - Code then checks both: the quote has to appear on that page of the PDF's own text layer (spaces, case and
    dash styles ignored), and the value has to be exactly one of the numbers in the quote. A value that fails
    either check is not used; it becomes a warning that tells you which page to look at.
  - A number from the broker's table also has to sit under the column heading Claude named, by its position on the
    page, so a Year 1 number can't come in as T-12.
  - The rules reader (oyu/om.py) runs first and wins. Claude only fills facts and broker lines the rules left
    blank. Where Claude and the rules disagree, the rules value stays and you get a warning.
  - Claude never does math here and never fills an input in your model. Its numbers are the broker's numbers,
    shown on the Broker vs Actual tab like the rest of the OM.
  - A scanned OM has no text layer, so nothing Claude reads from it can be checked: every value becomes a warning
    with its page and quote, and none is used.

Where the file goes: the whole PDF is sent to Anthropic's API under your own API account and its terms.
Nothing is sent unless you turn this on.
"""

from __future__ import annotations

import base64
import json
import math
import re
import unicodedata

from .model import Flag
from .om import _NUM, FACTS, LINES, OfferingMemo, OmFact, OmLine, _nearest, _show
from .pdf import _Line, _lines, _page_chars, _Seg
from .readers import parse_number

MODEL = "claude-opus-5-5"
FACT_KEYS = [k for k, _, _, _ in FACTS]
LINE_KEYS = [k for k, _, _ in LINES]
FACT_LABEL = {k: lab for k, lab, _, _ in FACTS}
LINE_LABEL = {k: lab for k, lab, _ in LINES}
PCT_KEYS = {k for k, _, _, kind in FACTS if kind == "pct"}

SCHEMA = {
    "type": "object",
    "properties": {
        "facts": {"type": "array", "items": {
            "type": "object",
            "properties": {
                "key": {"type": "string", "enum": FACT_KEYS},
                "value": {"type": "number"},
                "page": {"type": "integer"},
                "quote": {"type": "string"},
            },
            "required": ["key", "value", "page", "quote"],
            "additionalProperties": False,
        }},
        "lines": {"type": "array", "items": {
            "type": "object",
            "properties": {
                "key": {"type": "string", "enum": LINE_KEYS},
                "column": {"type": "string"},
                "value": {"type": "number"},
                "page": {"type": "integer"},
                "quote": {"type": "string"},
            },
            "required": ["key", "column", "value", "page", "quote"],
            "additionalProperties": False,
        }},
    },
    "required": ["facts", "lines"],
    "additionalProperties": False,
}

PROMPT = """This PDF is an offering memorandum or broker package for a multifamily property. Pull out values that are
printed in it. A program will check every answer against the page, so copy, don't compute.

Facts (key: meaning): """ + "; ".join(f"{k}: {FACT_LABEL[k].lower()}" for k in FACT_KEYS) + """.
Broker financial summary lines (key: meaning): """ + "; ".join(f"{k}: {LINE_LABEL[k].lower()}" for k in LINE_KEYS) + """.

Rules:
- Only values printed in the document. Never calculate, round, annualize or infer one. If a value isn't printed, leave it out.
- page: the 1-based page number of the PDF page where the value is printed.
- quote: the shortest run of text copied exactly from that page that contains both what the value is and the number
  itself, for example "Asking Price $10,250,000" or "Year Built 1998". For a table cell, quote the row label and the
  number as printed in that row, for example "Net Operating Income 497,916".
- value: the number as printed. Percentages as decimals (4.86% -> 0.0486). Negative numbers in parentheses are negative.
- For lines, column is the table column header the number sits under, copied as printed (for example "T-12" or
  "Year 1 Pro Forma"). Give one entry per column.
- If the document prints two different values for the same fact, give both; the program will flag the conflict."""


class OmAiError(ValueError):
    """The AI reader couldn't run (no key, network, refusal). Plain words for the user."""


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKC", s).lower()
    s = re.sub(r"[‐-―−]", "-", s)
    s = re.sub(r"[‘’‚‛]", "'", s)
    s = re.sub(r"[“”„‟]", '"', s)
    return re.sub(r"\s+", "", s)


def page_lines(data: bytes) -> list[list[_Line]]:
    """Each page's printed lines with their positions. An empty list for a scanned page."""
    return [_lines(p, height, chars) for p, (height, chars, _) in enumerate(_page_chars(data), start=1)]


def _page_text(lines: list[_Line]) -> str:
    return "".join(_norm(s.text) for ln in lines for s in ln.segs)


def page_texts(data: bytes) -> list[str]:
    """Each page's text layer, normalized for matching. Empty strings for a scanned page."""
    return [_page_text(lines) for lines in page_lines(data)]


def _numbers(quote: str) -> list[float]:
    vals = []
    for m in _NUM.finditer(quote):
        v = parse_number(m.group(0).strip().replace(" ", ""))
        if v is not None:
            vals.append(v)
    return vals


def _same(a: float, b: float) -> bool:
    """The same number, allowing only for how a computer stores decimals. 1.25 and 1.5 are different numbers."""
    return math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-9)


def check(item: dict, pages: list[str], pct: bool = False) -> str | None:
    """None when the page and quote check out; otherwise why not, in plain words."""
    page, quote, value = item.get("page"), str(item.get("quote", "")), item.get("value")
    if not isinstance(page, int) or not 1 <= page <= len(pages):
        return f"page {page} isn't in the PDF"
    if not pages[page - 1]:
        return f"page {page} has no text layer (scanned), so the quote can't be checked"
    q = _norm(quote)
    if not q or q not in pages[page - 1]:
        return f"the quote wasn't found on page {page}"
    if not isinstance(value, (int, float)):
        return "no number given"
    nums = _numbers(quote)
    want = [value] + ([value * 100] if pct else [])  # "4.86%" parses to 0.0486; "4.86" alone to 4.86
    if not any(_same(n, w) for n in nums for w in want):
        return f"{value:,} isn't one of the numbers in the quote"
    return None


def check_column(item: dict, lines: list[_Line]) -> str | None:
    """None when the number sits under the heading Claude named; otherwise why not, in plain words.

    `lines` is the page. The number is found inside the quote, then the closest heading row above it that prints the
    column name decides: the number has to line up with that heading better than with any other on the row."""
    col, quote, value = str(item["column"]).strip(), _norm(str(item["quote"])), float(item["value"])
    text = _page_text(lines)
    spans: list[tuple[int, int]] = []
    at = text.find(quote)
    while at >= 0:
        spans.append((at, at + len(quote)))
        at = text.find(quote, at + 1)
    under = ""
    pos = 0
    for i, ln in enumerate(lines):
        for seg in ln.segs:
            start, pos = pos, pos + len(_norm(seg.text))
            if not any(start < b and pos > a for a, b in spans):
                continue
            for num in _number_segs(seg, value):
                heads = _heading_row(lines[:i], col, num)
                if heads is None:
                    continue
                near = _nearest(num, heads)
                if _norm(col) in _norm(near.text):
                    return None
                under = near.text.strip()
    if under:
        return f'it lines up under "{under}", not "{col}"'
    return f'its position under the "{col}" heading couldn\'t be confirmed'


def _number_segs(seg: _Seg, value: float) -> list[_Seg]:
    """Where `value` is printed inside a piece of text (a label and its number can be one piece)."""
    out = []
    width = (seg.x1 - seg.x0) / max(len(seg.text), 1)
    for m in _NUM.finditer(seg.text):
        v = parse_number(m.group(0).strip().replace(" ", ""))
        if v is not None and _same(v, value):
            out.append(_Seg(m.group(0), seg.x0 + width * m.start(), seg.x0 + width * m.end()))
    return out


def _heading_row(above: list[_Line], col: str, num: _Seg) -> list[_Seg] | None:
    """The closest row above that is a row of headings and prints `col`. Skipped: sentences, rows holding amounts
    ("Vacancy (T-12)  50,000"), and a title on its own that isn't right over the number."""
    want = _norm(col)
    for ln in reversed(above):
        segs = [s for s in ln.segs if s.text.strip()]
        if not any(want in _norm(s.text) for s in segs) or any(len(s.text) > 40 for s in segs):
            continue
        amounts = [v for s in segs if (v := parse_number(s.text.strip().replace(" ", ""))) is not None]
        if any(not 1900 <= v <= 2100 for v in amounts):  # a year can be a heading
            continue
        if len(segs) == 1 and (_norm(segs[0].text) != want or min(segs[0].x1, num.x1) <= max(segs[0].x0, num.x0)):
            continue
        return segs
    return None


def ask_claude(data: bytes, client=None, schema: dict | None = None, prompt: str | None = None) -> tuple[dict, str]:
    """One request: the PDF plus the prompt; JSON back in the schema (the OM's unless another is given), and the model
    that answered, which isn't always MODEL: the API can hand a declined request to a backup."""
    if client is None:
        try:
            import anthropic
        except ImportError as e:
            raise OmAiError("The AI reader needs the anthropic package: pip install \"own-your-underwriting[ai]\".") from e
        client = anthropic.Anthropic()
    try:
        resp = client.beta.messages.create(
            model=MODEL,
            max_tokens=16000,
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
            output_config={"format": {"type": "json_schema", "schema": schema or SCHEMA}},
            messages=[{"role": "user", "content": [
                {"type": "document", "source": {"type": "base64", "media_type": "application/pdf",
                                                "data": base64.standard_b64encode(data).decode("ascii")}},
                {"type": "text", "text": prompt or PROMPT},
            ]}],
        )
    except Exception as e:  # the SDK's typed errors, named for the user without a traceback
        name = type(e).__name__
        if isinstance(e, TypeError) and "authentication" in str(e).lower():
            # The SDK raises a bare TypeError, before sending anything, when no key or login is set up.
            raise OmAiError("The AI reader has no API key, so nothing was sent. Set ANTHROPIC_API_KEY "
                            "(or run `ant auth login`) and try again.") from e
        hint = {"AuthenticationError": "Set ANTHROPIC_API_KEY (or run `ant auth login`) and try again.",
                "PermissionDeniedError": "Your API key isn't allowed to use this model.",
                "RateLimitError": "The API is rate limiting this key; try again in a minute.",
                "APIConnectionError": "Couldn't reach the Anthropic API from this computer."}.get(name, "")
        raise OmAiError(f"The AI reader couldn't run ({name}). {hint}".strip()) from e
    if resp.stop_reason == "refusal":
        raise OmAiError("Claude declined to read this file, so nothing was added.")
    if resp.stop_reason == "max_tokens":
        raise OmAiError("Claude's answer was cut off, so nothing was added. Try a shorter PDF (just the summary pages).")
    text = next((b.text for b in resp.content if getattr(b, "type", "") == "text"), "")
    try:
        out = json.loads(text)
    except json.JSONDecodeError as e:
        raise OmAiError("Claude's answer wasn't readable, so nothing was added.") from e
    if not isinstance(out, dict):
        raise OmAiError("Claude's answer wasn't readable, so nothing was added.")
    return out, resp.model


def add_ai(om: OfferingMemo | None, data: bytes, name: str, client=None) -> OfferingMemo:
    """Run the AI reader and merge what checks out into `om` (the rules result). Returns the memo."""
    lines = page_lines(data)  # a damaged or password PDF raises PdfError with a plain message
    pages = [_page_text(ls) for ls in lines]
    if om is None:  # scanned: the rules reader refused it
        om = OfferingMemo(name, len(pages))
    answer, model = ask_claude(data, client)
    used = 0
    unchecked: list[Flag] = []
    seen: dict[str, list[tuple[float, str, str]]] = {}
    for it in answer.get("facts", []) or []:
        key = it.get("key")
        if key not in FACT_LABEL:
            continue
        why = check(it, pages, pct=key in PCT_KEYS)
        p = it.get("page")
        if why:
            unchecked.append(Flag("warning", "om", f"AI read {FACT_LABEL[key].lower()} = {_fmt(it.get('value'), key)} on page {p} "
                                  f"(\"{_short(it.get('quote'))}\"), but {why}. Not used; check page {p}.", f"{name} p{p}"))
            continue
        seen.setdefault(key, []).append((float(it["value"]), _ai_ref(name, p, it["quote"]), str(it["quote"])))
    for key, hits in seen.items():
        vals = sorted({round(v, 6) for v, _, _ in hits})
        rules = om.facts.get(key)
        if rules is not None:
            if any(abs(v - rules.value) > 1e-6 for v in vals):
                om.flags.append(Flag("warning", "om", f"AI read {FACT_LABEL[key].lower()} as "
                                     f"{', '.join(_fmt(v, key) for v in vals)}; the rules reader found {_fmt(rules.value, key)} at "
                                     f"{rules.ref}. The rules value is used; check which is right.", rules.ref))
            continue
        if len(vals) > 1:
            listed = "; ".join(f"{_fmt(v, key)} at {ref}" for v, ref, _ in hits)
            om.flags.append(Flag("warning", "om", f"The OM gives different values for {FACT_LABEL[key].lower()} (AI): {listed}. "
                                 "Left blank; check which one is right.", hits[0][1]))
            continue
        v, ref, quote = hits[0]
        om.facts[key] = OmFact(key, FACT_LABEL[key], v, ref, quote)
        used += 1
    for it in answer.get("lines", []) or []:
        key, col = it.get("key"), str(it.get("column", "")).strip()
        if key not in LINE_LABEL or not col:
            continue
        why = check(it, pages)
        p = it.get("page")
        if not why and _norm(col) not in pages[p - 1]:
            why = f"the column \"{col}\" isn't printed on page {p}"
        why = why or check_column(it, lines[p - 1])
        if why:
            unchecked.append(Flag("warning", "om", f"AI read {LINE_LABEL[key].lower()} ({col}) = {_fmt(it.get('value'), key)} on page {p} "
                                  f"(\"{_short(it.get('quote'))}\"), but {why}. Not used; check page {p}.", f"{name} p{p}"))
            continue
        ol = om.lines.get(key)
        if ol is not None and col in ol.values:
            if abs(ol.values[col][0] - float(it["value"])) > 1:
                om.flags.append(Flag("warning", "om", f"AI read {LINE_LABEL[key].lower()} ({col}) as {float(it['value']):,.0f}; the rules reader "
                                     f"found {ol.values[col][0]:,.0f} at {ol.values[col][1]}. The rules value is used.", ol.values[col][1]))
            continue
        if ol is None:
            ol = om.lines[key] = OmLine(key, LINE_LABEL[key], LINE_LABEL[key])
        ol.values[col] = (float(it["value"]), _ai_ref(name, p, it["quote"]))
        if col not in om.columns:
            om.columns.append(col)
        used += 1
    om.flags.extend(unchecked)
    _foot_ai(om)
    om.flags.append(Flag("info", "om", f"AI reader ({model}) added {used} value(s) from {name} that the rules reader left blank; "
                         f"{len(unchecked)} more couldn't be checked against the page and weren't used. The PDF was sent to "
                         "Anthropic's API under your own API account.", ""))
    return om


def _foot_ai(om: OfferingMemo) -> None:
    """The broker's own math (income less expenses = NOI), for columns where the AI supplied one of the three numbers.
    Columns the rules reader read in full were already checked by om._foot."""
    inc, exp, noi = om.lines.get("income"), om.lines.get("expense"), om.lines.get("noi")
    if not (inc and exp and noi):
        return
    for c in om.columns:
        cells = [ln.values.get(c) for ln in (inc, exp, noi)]
        if None in cells or not any("AI read" in ref for _, ref in cells):
            continue
        i, e, n = cells[0][0], abs(cells[1][0]), cells[2][0]
        if abs(i - e - n) > 1:
            om.flags.append(Flag("warning", "om", f"The OM's {c} column doesn't foot: total income {i:,.0f} less expenses {e:,.0f} is "
                                 f"{i - e:,.0f}, but it prints NOI {n:,.0f}.", cells[2][1]))


def _ai_ref(name: str, page: int, quote) -> str:
    """Where an AI value came from, with the words it quoted, so a reader can find it in seconds."""
    return f"{name} p{page}, AI read, quote checked: \"{_short(quote, 60)}\""


def _fmt(v, key: str) -> str:
    if not isinstance(v, (int, float)):
        return str(v)
    return _show(float(v), key) if key in FACT_LABEL else f"{v:,.0f}"


def _short(q, n: int = 80) -> str:
    q = " ".join(str(q or "").split())
    return q if len(q) <= n else q[: n - 1] + "…"
