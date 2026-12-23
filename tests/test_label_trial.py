"""scripts/label_trial.py: the rules-vs-Claude label trial. No network: a fake client gives made-up answers, so these
tests say the scoring works, not how good Claude is."""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from types import SimpleNamespace as NS

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import label_trial as t  # noqa: E402

ROWS = t.load()


class FakeClient:
    """Answers from the key, except where `change` says otherwise: {label: (answer, sure)}."""

    def __init__(self, change=None, stop="end_turn", drop=0, out_tokens=1000):
        self.change, self.stop, self.drop, self.out, self.calls = change or {}, stop, drop, out_tokens, []
        self.beta = NS(messages=NS(create=self._create))

    def _create(self, **kw):
        self.calls.append(kw)
        items = []
        for n in map(int, re.findall(r"^(\d+)\. ", kw["messages"][0]["content"], re.M)):
            answer, sure = self.change.get(ROWS[n]["label"], (ROWS[n]["accepted"][0], True))
            items.append({"number": n, "answer": answer, "sure": sure})
        text = json.dumps({"answers": items[self.drop:]})
        return NS(stop_reason=self.stop, model="fake-model", usage=NS(input_tokens=1000, output_tokens=self.out),
                  content=[NS(type="thinking"), NS(type="text", text=text)])


def test_every_accepted_answer_is_one_of_the_choices():
    assert len(ROWS) > 250 and {r["kind"] for r in ROWS} == set(t.KINDS)
    for r in ROWS:
        assert r["accepted"] and set(r["accepted"]) <= set(t.CHOICES[r["kind"]]), r


def test_the_question_never_shows_the_key_or_our_answers():
    for kind in t.KINDS:
        q = t.question(ROWS, kind)
        for i, r in enumerate(ROWS):
            line = f"{i}. {r['label']}" + (f"  [{r['group']}]" if r["group"] else "")
            assert (line in q.splitlines()) == (r["kind"] == kind)
        assert "Fairfax" not in q and "HUD handbook" not in q


def test_scores_unsure_as_asking_and_lists_what_to_check(tmp_path, capsys):
    out = tmp_path / "r.json"
    fake = FakeClient({"Exterminating": ("utilities", True), "Software": ("general_admin", False)})
    assert t.main(["--ai", "--runs", "2", "--out", str(out)], client=fake) == 0
    text = capsys.readouterr().out
    assert "Claude 1   right 171   asks you   1   wrong   1" in text
    assert len(fake.calls) == 2 * len(t.KINDS)
    saved = json.loads(out.read_text())
    assert [c["label"] for c in saved["to_check"]] == ["Exterminating"] and saved["models"] == ["fake-model"]
    assert saved["dollars"] == pytest.approx(8 * (1000 * 4 + 1000 * 20) / 1e6)


def test_a_missing_answer_or_an_early_stop_scores_nothing():
    with pytest.raises(SystemExit, match="nothing was scored"):
        t.main(["--ai", "--runs", "1"], client=FakeClient(drop=1))
    with pytest.raises(SystemExit, match="refusal"):
        t.main(["--ai", "--runs", "1"], client=FakeClient(stop="refusal"))


def test_it_stops_before_passing_the_dollar_limit():
    fake = FakeClient(out_tokens=16000)  # 32 cents a request
    with pytest.raises(SystemExit, match="could pass the \\$1.00 limit"):
        t.main(["--ai", "--max-dollars", "1"], client=fake)
    assert 1 <= len(fake.calls) <= 3 and len(fake.calls) * 0.324 <= 1.0
