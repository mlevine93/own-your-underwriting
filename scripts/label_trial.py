"""Trial: does Claude sort T-12 lines and rent roll labels better than our keyword rules?

    python scripts/label_trial.py                     score the rules (free, nothing leaves this computer)
    python scripts/label_trial.py --ai --out result.json   also ask Claude, 3 times, and score it the same way
    python scripts/label_trial.py --answers file.json      score answers you already have
    python scripts/label_trial.py --questions              print exactly what Claude is asked

--ai needs `pip install "own-your-underwriting[ai]"` and a Claude API key (ANTHROPIC_API_KEY or `ant auth login`).
Only the label words and their section are sent: no dollars, no names, no real deal files. It stops before a request
that could take the total past --max-dollars.

The labels are in tests/fixtures/labels/labels.csv. "accepted" lists every answer that counts as right. Claude wrote
that answer key, so a gap between an AI answer and the key can be the key's mistake: --out lists every one to check.
"""

from __future__ import annotations

import argparse
import csv
import json
import sys
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from oyu import labels_ai  # noqa: E402
from oyu.coa import classify  # noqa: E402
from oyu.labels_ai import CHOICES, MAX_TOKENS, request  # noqa: E402
from oyu.readers import Cell  # noqa: E402
from oyu.rentroll import (  # noqa: E402
    _match_columns,
    _status,
    charge_kind,
)

LABELS = ROOT / "tests" / "fixtures" / "labels" / "labels.csv"
PRICE_IN, PRICE_OUT = 4.00, 20.00  # dollars per million tokens, Claude API price list, Dec 2026
KINDS = {"t12": "T-12 lines", "status": "Unit statuses", "charge": "Charge codes", "header": "Column headers"}


def load() -> list[dict]:
    with LABELS.open(newline="") as f:
        rows = list(csv.DictReader(f))
    for r in rows:
        r["accepted"] = r["accepted"].split()
    return rows


def rules(rows: list[dict]) -> list[str | None]:
    """What our code answers today. None = it doesn't recognize the label and you get asked."""
    groups: dict[str, list[str]] = {}
    for r in rows:
        if r["kind"] == "header":
            groups.setdefault(r["group"], []).append(r["label"])
    found = {g: {h[i]: f for f, i in _match_columns([Cell(x, f"A{n}") for n, x in enumerate(h)]).items()} for g, h in groups.items()}
    out: list[str | None] = []
    for r in rows:
        if r["kind"] == "t12":
            k = classify(r["label"], r["group"])[0]
            out.append(None if k is None or k.startswith("unmapped") else k)
        elif r["kind"] == "status":
            s = _status(r["label"])
            out.append(None if s == "unknown" else s)
        elif r["kind"] == "charge":
            k = charge_kind(r["label"])
            out.append("rent" if k == "subsidy" else k)
        else:
            f = found[r["group"]].get(r["label"])
            f = "none" if f == "charge_amount" else f  # a total-charges column isn't one of the trial's choices
            out.append(f or ("none" if "none" in r["accepted"] else None))
    return out


def grade(row: dict, answer: str | None) -> str:
    return "asks you" if answer is None else "right" if answer in row["accepted"] else "wrong"


def question(rows: list[dict], kind: str) -> str:
    """The prompt the app uses for one kind of label. The answer key and the rules' answers are never in it."""
    return labels_ai.question([(i, r["label"], r["group"]) for i, r in enumerate(rows) if r["kind"] == kind], kind)


def read_answers(rows: list[dict], items: list[dict]) -> list[str | None]:
    """Claude's answers in label order. Unsure = asks you. A missing, repeated or made-up answer stops the trial."""
    got: dict[int, str | None] = {}
    for it in items:
        n = it["number"]
        if n in got or not 0 <= n < len(rows) or it["answer"] not in CHOICES[rows[n]["kind"]]:
            raise SystemExit(f"Bad answer from Claude, nothing scored: {it}")
        got[n] = it["answer"] if it["sure"] else None
    if len(got) != len(rows):
        raise SystemExit(f"Claude answered {len(got)} of {len(rows)} labels, so nothing was scored.")
    return [got[i] for i in range(len(rows))]


def ask_claude(rows: list[dict], client, budget: dict) -> list[dict]:
    items: list[dict] = []
    for kind in KINDS:
        prompt = question(rows, kind)
        worst = (len(prompt) * PRICE_IN + MAX_TOKENS * PRICE_OUT) / 1e6  # at most one token per character
        if budget["spent"] + worst > budget["max"]:
            raise SystemExit(f"Stopped at ${budget['spent']:.2f}: the next request could pass the ${budget['max']:.2f} limit.")
        resp = request(prompt, kind, client)
        budget["spent"] += (resp.usage.input_tokens * PRICE_IN + resp.usage.output_tokens * PRICE_OUT) / 1e6
        budget["models"].add(resp.model)
        if resp.stop_reason != "end_turn":
            raise SystemExit(f"Claude stopped early ({resp.stop_reason}), so nothing was scored. Spent ${budget['spent']:.2f}.")
        items += json.loads(next(b.text for b in resp.content if b.type == "text"))["answers"]
    return items


def table(rows: list[dict], columns: dict[str, list[str | None]]) -> str:
    out = []
    for kind, name in KINDS.items():
        idx = [i for i, r in enumerate(rows) if r["kind"] == kind]
        out.append(f"\n{name} ({len(idx)})")
        for who, answers in columns.items():
            c = Counter(grade(rows[i], answers[i]) for i in idx)
            out.append(f"  {who:10} right {c['right']:3}   asks you {c['asks you']:3}   wrong {c['wrong']:3}")
    return "\n".join(out)


def to_check(rows: list[dict], ours: list[str | None], runs: list[list[str | None]]) -> list[dict]:
    """Every label a person should rule on: Claude missed the key, or its runs didn't agree."""
    return [{"kind": r["kind"], "group": r["group"], "label": r["label"], "key": r["accepted"], "rules": ours[i], "claude": [a[i] for a in runs]}
            for i, r in enumerate(rows) if any(grade(r, a[i]) == "wrong" for a in runs) or len({a[i] for a in runs}) > 1]


def main(argv: list[str] | None = None, client=None) -> int:
    p = argparse.ArgumentParser(description="Score our label rules, and optionally Claude, on the same labels.")
    p.add_argument("--ai", action="store_true", help="ask Claude too (uses your API key and costs money)")
    p.add_argument("--runs", type=int, default=3, help="how many times to ask, to see if answers change (default 3)")
    p.add_argument("--max-dollars", type=float, default=5.0, help="stop before a request that could pass this (default 5)")
    p.add_argument("--answers", type=Path, action="append", default=[], help="score saved answers: a JSON list of {number, answer, sure}")
    p.add_argument("--questions", action="store_true", help="print what Claude is asked and stop")
    p.add_argument("--out", type=Path, help="save every answer and the labels to check as JSON")
    a = p.parse_args(argv)
    rows = load()
    if a.questions:
        print("\n\n".join(question(rows, k) for k in KINDS))
        return 0
    ours = rules(rows)
    runs = [read_answers(rows, json.loads(f.read_text())) for f in a.answers]
    budget = {"spent": 0.0, "max": a.max_dollars, "models": set()}
    if a.ai:
        if client is None:
            import anthropic

            client = anthropic.Anthropic()
        for _ in range(a.runs):
            runs.append(read_answers(rows, ask_claude(rows, client, budget)))
    print(table(rows, {"Rules": ours} | {f"Claude {n}": r for n, r in enumerate(runs, 1)}))
    check = to_check(rows, ours, runs)
    if runs:
        print(f"\n{len(check)} label(s) to check by hand: Claude differs from the answer key, or changed its mind between runs.")
    if a.ai:
        print(f"Model: {', '.join(sorted(budget['models']))}. Cost: ${budget['spent']:.2f}.")
    if a.out:
        a.out.write_text(json.dumps({"models": sorted(budget["models"]), "dollars": round(budget["spent"], 4), "to_check": check,
                                     "rules": ours, "claude": runs}, indent=1))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
