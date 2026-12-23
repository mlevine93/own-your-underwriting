"""Optional: Claude sorts the words in a rent roll and T-12. Our rules back it up and code still does all the math.

Self-host only, with your own Claude API key (or `ant auth login`). Off unless you ask for it (`oyu --labels-ai`, or
the tick box on the web page).

What gets sent, and where: only the words, to Anthropic's API under your own API account. T-12 line names with the
section they sit in, unit status words, charge codes and column headers, each once. No dollar amounts, unit numbers,
resident names, dates, file names or files.

Who decides:
  - Your mapping file wins. A word it already answers is never sent.
  - Claude sure: its answer is used. Where our rules read the word another way, or didn't know it, there's a warning
    that names the word and both answers.
  - Claude not sure: if our rules gave the same answer, that stands. If not, our rules' result stays and you're asked.
  - Claude can't change NOI on its own. An answer that would move a line between income and expenses, set it aside as
    one-time or take it below NOI is always your call. A line our rules put below NOI isn't sent at all.
  - If the request fails, the deal runs on our rules alone, with a warning.

The answers become rows in your mapping file ("Download my mapping file", or `--export-mapping`), so the next deal
with the same word doesn't ask again.
"""

from __future__ import annotations

import json
import re
from concurrent.futures import ThreadPoolExecutor

from .coa import CATEGORIES, CATEGORY_GROUP, CATEGORY_NAMES, DEFAULT_MAPPING, WORD_TYPES, Mapping, normalize_label
from .model import Flag
from .rentroll import charge_kind

MODEL = "claude-opus-5-6"
MAX_TOKENS = 16000
SENT = ("Only the words are sent: T-12 line names with their section, unit status words, charge codes and column headers. "
        "No dollar amounts, unit numbers, resident names or files. They go to Anthropic's API under your own API key.")

KINDS = {"t12": "T-12 line", "status": "unit status", "charge": "charge code", "header": "column header"}
CHOICES: dict[str, dict[str, str]] = {
    "t12": {k: n for k, n, _ in CATEGORIES if not k.startswith("unmapped")},
    "status": {"occupied": "someone lives there now", "vacant": "empty, a normal rentable unit", "non_revenue": "model, office, employee or down unit"},
    "charge": {"rent": "apartment rent, including rent a housing program pays", "concession": "a discount off rent",
               "other": "any other monthly charge"},
    "header": {
        "unit": "unit number", "building": "building number", "floorplan": "floorplan or unit type", "sqft": "square feet",
        "market_rent": "market or asking rent", "rent": "in-place rent the resident pays", "status": "occupancy status", "tenant": "resident name",
        "lease_start": "lease start", "lease_end": "lease end", "move_in": "move-in date", "balance": "balance owed",
        "concession": "monthly concession", "beds": "bedroom count", "baths": "bathroom count", "prior_rent": "rent on the lease before this one",
        "lease_type": "new lease or renewal", "finish": "renovated or classic interior", "charge_code": "lease charge code, one charge per row",
        "charge_amount": "lease charge amount, one charge per row", "subsidy": "affordable or subsidy program", "none": "none of these",
    },
}
ASK = {
    "t12": "These are line names from the operating statements of apartment properties, each with the section it sits in. Sort each into one category.",
    "status": "These are values from the unit status column of apartment rent rolls. Say what each means for the unit today.",
    "charge": "These are charge codes from apartment rent rolls that list each lease charge. Say what each charge is.",
    "header": "These are column headers from apartment rent rolls, grouped by the rent roll they came from. Say what each column holds.",
}


class LabelsAiError(ValueError):
    """Claude couldn't sort the words. Plain words for the user."""


def question(items: list[tuple[int, str, str]], kind: str) -> str:
    """The whole prompt for one kind of word: (number, word, section or group). Nothing else is sent."""
    lines = [ASK[kind], "", "Choices:"]
    lines += [f"- {k}: {d}" for k, d in CHOICES[kind].items()]
    lines += ["", "Answer every label by its number. Set sure to false when the words alone don't settle it; a person will then be asked.", "", "Labels:"]
    lines += [f"{n}. {word}" + (f"  [{group}]" if group else "") for n, word, group in items]
    return "\n".join(lines)


def schema(kind: str) -> dict:
    item = {"type": "object", "additionalProperties": False, "required": ["number", "answer", "sure"],
            "properties": {"number": {"type": "integer"}, "answer": {"type": "string", "enum": list(CHOICES[kind])}, "sure": {"type": "boolean"}}}
    return {"type": "object", "additionalProperties": False, "required": ["answers"], "properties": {"answers": {"type": "array", "items": item}}}


def request(prompt: str, kind: str, client):
    """One request to Claude for one kind of word."""
    return client.beta.messages.create(
        model=MODEL, max_tokens=MAX_TOKENS, betas=["server-side-fallback-2026-07-01"], fallbacks="default",
        output_config={"effort": "medium", "format": {"type": "json_schema", "schema": schema(kind)}},
        messages=[{"role": "user", "content": prompt}],
    )


def make_client(api_key: str | None = None):
    try:
        import anthropic
    except ImportError as e:
        raise LabelsAiError("it needs the anthropic package: pip install \"own-your-underwriting[ai]\"") from e
    return anthropic.Anthropic(api_key=api_key) if api_key else anthropic.Anthropic()


def installed() -> bool:
    import importlib.util

    return importlib.util.find_spec("anthropic") is not None


def _ask(kind: str, items: list[dict], client) -> None:
    """Fill in Claude's answer, sure or not, and the model that gave it. A word it skipped stays unanswered (you're asked)."""
    try:
        resp = request(question([(n, it["label"], it["section"]) for n, it in enumerate(items)], kind), kind, client)
    except Exception as e:  # the SDK's typed errors, named for the user without a traceback (and never with the key)
        name = type(e).__name__
        if name == "AuthenticationError" or isinstance(e, TypeError) and "authentication" in str(e).lower():
            raise LabelsAiError("there's no working API key on this computer") from e
        raise LabelsAiError({"PermissionDeniedError": "your API key isn't allowed to use this model",
                             "RateLimitError": "the API is rate limiting this key; try again in a minute",
                             "APIConnectionError": "this computer couldn't reach Anthropic's API"}.get(name, name)) from e
    if resp.stop_reason != "end_turn":
        raise LabelsAiError({"refusal": "Claude declined", "max_tokens": "Claude's answer was cut off"}.get(resp.stop_reason, f"Claude stopped early ({resp.stop_reason})"))
    try:
        got = json.loads(next(b.text for b in resp.content if b.type == "text"))["answers"]
        for a in got:
            n = a["number"]
            if 0 <= n < len(items) and a["answer"] in CHOICES[kind] and items[n]["guess"] is None:
                items[n].update(guess=a["answer"], sure=a["sure"] is True, model=resp.model)
    except (StopIteration, KeyError, TypeError, ValueError) as e:
        raise LabelsAiError("Claude's answer wasn't readable") from e


# ---------------------------------------------------------------- which words, and what our rules said

def _is_word(text: str) -> bool:
    return bool(re.search(r"[a-z]", text, re.I)) and len(text) <= 80 and bool(normalize_label(text))


def collect(report, mapping: Mapping, hand_set: set[str] = frozenset()) -> list[dict]:
    """Every word in the deal the mapping file doesn't answer, once each, with our rules' answer (None = they didn't
    know it) and the first cell it's in. hand_set: units whose status was picked on the review screen."""
    out: dict[tuple[str, str, str], dict] = {}

    def add(kind: str, label: str, section: str, rule: str | None, ref: str) -> None:
        if _is_word(label):
            it = out.setdefault((kind, section, normalize_label(label)),
                                {"kind": kind, "label": label.strip(), "section": section, "rule": rule, "ref": ref, "guess": None, "sure": False, "model": ""})
            it["count"] = it.get("count", 0) + 1

    for it in report.t12.items if report.t12 else []:
        n = normalize_label(it.label)
        if it.category == "below_line" or n in mapping.lines or (it.section, n) in mapping.section_lines or it.account.strip() in mapping.accounts:
            continue
        rule = mapping.classify(it.label, it.section, it.account)[0]
        if rule != DEFAULT_MAPPING.classify(it.label, it.section, it.account)[0]:
            continue  # a keyword in the user's own file decided this line
        add("t12", it.label, it.section or "", None if rule is None or rule.startswith("unmapped") else rule, it.row_ref)
    rr = report.rent_roll
    if rr:
        for u in rr.units:
            if u.raw_status and u.unit not in hand_set and normalize_label(u.raw_status) not in mapping.words["status"]:
                add("status", u.raw_status, "", None if u.status == "unknown" else u.status, u.row_ref)
            for code, _amount, ref in u.charges:
                if normalize_label(code) not in mapping.words["charge"]:
                    add("charge", code, "", charge_kind(code), ref)
        names = [normalize_label(t) for t, _, _ in rr.headers]
        for text, ref, fld in rr.headers:
            n = normalize_label(text)
            if n not in mapping.words["header"] and names.count(n) == 1:
                add("header", text, "", fld or "none", ref)
    return list(out.values())


def sort_words(items: list[dict], client=None) -> list[dict]:
    """Ask Claude about each word, then settle each one: "answer" is what we use; "ask" means a person should pick."""
    if items:
        client = client if client is not None else make_client()
        kinds = [k for k in KINDS if any(it["kind"] == k for it in items)]
        with ThreadPoolExecutor(len(kinds)) as pool:
            list(pool.map(lambda k: _ask(k, [it for it in items if it["kind"] == k], client), kinds))
    claimed: dict[str, list[dict]] = {}
    for it in items:
        rule, guess = it["rule"], it["guess"]
        same = guess is not None and guess == ("rent" if rule == "subsidy" else rule)
        # Claude may move a line within income or within expenses. Anything that would change NOI is your call.
        moves_noi = it["kind"] == "t12" and it["section"] in ("income", "expense") and guess is not None and CATEGORY_GROUP[guess] != it["section"]
        it["ask"] = not (same or it["sure"] and not moves_noi)
        it["by"] = "rules" if same or it["ask"] else "claude"
        it["answer"] = rule if it["by"] == "rules" else guess
        if it["kind"] == "header" and it["answer"] != "none" and not it["ask"]:
            claimed.setdefault(it["answer"], []).append(it)
    for same_field in claimed.values():  # two columns can't both be the rent: our rules' column stays, a person decides
        if len(same_field) > 1:
            for it in same_field:
                if it["by"] == "claude":
                    it.update(ask=True, by="rules", answer=it["rule"])
    return items


# ---------------------------------------------------------------- answers in, mapping out

def read_answers(raw) -> list[dict]:
    """Answers the browser sends back, so nothing is asked twice in one deal. Only known kinds and choices get in."""
    out = []
    if not isinstance(raw, list):
        raise ValueError("The sorted words didn't come through. Press Review again.")
    for r in raw:
        if not isinstance(r, dict) or r.get("kind") not in KINDS or not isinstance(r.get("label"), str) or not _is_word(r["label"]):
            raise ValueError("The sorted words didn't come through. Press Review again.")
        kind = r["kind"]
        allowed = set(CHOICES[kind]) | ({"subsidy"} if kind == "charge" else set())
        it = {k: r.get(k) for k in ("rule", "guess", "answer")}
        if any(v is not None and v not in allowed for v in it.values()) or r.get("section") not in ("", "income", "expense", "below_line") \
                or r.get("by") not in ("claude", "rules", "you"):
            raise ValueError("The sorted words didn't come through. Press Review again.")
        out.append(it | {"kind": kind, "label": r["label"], "section": r["section"], "by": r["by"], "ask": r.get("ask") is not False or it["answer"] is None,
                         "sure": r.get("sure") is True, "model": str(r.get("model") or "")[:60], "ref": str(r.get("ref") or "")[:80],
                         "count": r["count"] if isinstance(r.get("count"), int) else 1})
    return out


def _key(it: dict) -> tuple[str, str, str]:
    return it["kind"], it["section"], normalize_label(it["label"])


def learn(mapping: Mapping, answers: list[dict], changes_only: bool = False) -> Mapping:
    """The mapping plus every settled answer. changes_only: just the ones our rules didn't already give.
    What the mapping already says wins."""
    m = mapping.copy()
    taken = {it["answer"] for it in answers if it["kind"] == "header" and it["by"] != "rules" and not it["ask"]} - {"none"}
    for it in answers:
        if it["ask"] or it["by"] == "rules" and (changes_only or it["kind"] == "header" and it["answer"] in taken):
            continue
        n = normalize_label(it["label"])
        if it["kind"] != "t12":
            m.words[it["kind"]].setdefault(n, it["answer"])
        elif it["section"] in ("income", "expense"):
            if n not in m.lines and (it["section"], n) not in m.section_lines:
                m.section_lines[it["section"], n] = it["answer"]
                m.reasons[it["section"], n] = "you picked it" if it["by"] == "you" else f"sorted by Claude ({it['model']})"
        else:
            m.lines.setdefault(n, it["answer"])
    return m


def name(kind: str, answer: str | None) -> str:
    """An answer in plain words."""
    if answer is None:
        return "no answer"
    if kind == "t12":
        return CATEGORY_NAMES[answer]
    if kind == "header":
        return "not used" if answer == "none" else CHOICES["header"][answer]
    return {"non_revenue": "non-revenue", "other": "other charge", "subsidy": "rent paid by a housing program"}.get(answer, answer)


def flags(answers: list[dict], failed: str = "") -> list[Flag]:
    """What Claude changed, what it wasn't sure of, and what was sent."""
    if failed:
        return [Flag("warning", "t12", f"Claude didn't sort the words in this deal: {failed}. Everything here is from our rules alone.")]
    out = []
    for it in answers:
        if it["by"] != "claude":
            continue
        src = "t12" if it["kind"] == "t12" else "rent_roll"
        rule = "didn't know it" if it["rule"] is None else f"said {name(it['kind'], it['rule'])}"
        rows = f" ({it['count']} unit{'' if it['count'] == 1 else 's'})" if it["kind"] == "status" else ""
        out.append(Flag("warning", src, f"Claude read the {KINDS[it['kind']]} '{it['label']}'{rows} as {name(it['kind'], it['answer'])}; our rules {rule}. "
                        "Claude's answer is used. Check it.", it["ref"]))
    unsure = [it for it in answers if it["ask"]]
    if unsure:
        shown = "; ".join(f"{KINDS[it['kind']]} '{it['label']}' (its guess: {name(it['kind'], it['guess'])})" for it in unsure[:12])
        out.append(Flag("warning", "t12" if unsure[0]["kind"] == "t12" else "rent_roll",
                        f"{len(unsure)} word(s) need you: Claude wasn't sure, or its answer would change NOI. Our rules' reading stays until you pick: {shown}{f'; and {len(unsure) - 12} more' if len(unsure) > 12 else ''}. "
                        "Pick on the review screen or in a mapping file (oyu --export-mapping)."))
    models = sorted({it["model"] for it in answers if it["model"]})
    if models:
        yours = sum(it["by"] == "you" for it in answers)
        out.append(Flag("info", "t12" if any(it["kind"] == "t12" for it in answers) else "rent_roll",
                        f"Claude ({', '.join(models)}) sorted {len(answers)} word(s) from these files: {sum(it['by'] == 'claude' for it in answers)} changed what our rules said, "
                        f"{len(unsure)} still need you{f', {yours} you picked' if yours else ''}. {SENT} Code did every number."))
    return out
