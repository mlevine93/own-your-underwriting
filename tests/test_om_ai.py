"""The optional AI reader for offering memos (oyu/om_ai.py). No network: a fake client stands in for Claude.

What's tested is the part that keeps the AI honest: a value is used only when its quote is printed on the page it
names and the value is one of the numbers in that quote. Expected values come from scripts/make_om_samples.py
(tests/fixtures/om/expected.json), not from running the reader.
"""

from __future__ import annotations

import json
from pathlib import Path
from types import SimpleNamespace

import pytest

from oyu.om import read_om
from oyu.om_ai import SCHEMA, OmAiError, add_ai, check, page_texts
from oyu.pdf import PdfError
from oyu.pipeline import process

FIX = Path(__file__).parent / "fixtures" / "om"
EXP = json.loads((FIX / "expected.json").read_text())
NARR = (FIX / "narrative.pdf").read_bytes()
LARK = (FIX / "larkspur-flats-om.pdf").read_bytes()
SAMPLES = Path(__file__).parent.parent / "samples"


class FakeClient:
    """Answers like the API would: one text block holding JSON. Records what it was sent."""

    def __init__(self, answer: dict | str, stop_reason: str = "end_turn"):
        self.answer, self.stop_reason, self.calls = answer, stop_reason, []
        self.beta = SimpleNamespace(messages=SimpleNamespace(create=self._create))

    def _create(self, **kw):
        self.calls.append(kw)
        text = self.answer if isinstance(self.answer, str) else json.dumps(self.answer)
        return SimpleNamespace(stop_reason=self.stop_reason, content=[SimpleNamespace(type="text", text=text)])


def fact(key, value, page, quote):
    return {"key": key, "value": value, "page": page, "quote": quote}


GOOD = [  # quotes copied from the narrative page as printed (scripts/make_om_samples.py NARRATIVE_TEXT)
    fact("units", 48, 2, "this 48-unit community"),
    fact("year_built", 1998, 2, "built in 1998"),
    fact("occupancy", 0.917, 2, "currently 91.7% occupied"),
    fact("price", 10250000, 2, "offered at $10,250,000"),
]


def test_verified_facts_fill_the_blanks():
    want = EXP["narrative.pdf"]["facts"]
    client = FakeClient({"facts": GOOD, "lines": []})
    om = add_ai(None, NARR, "narrative.pdf", client)
    assert {k: f.value for k, f in om.facts.items()} == pytest.approx(want)
    assert om.facts["year_built"].ref == 'narrative.pdf p2, AI read, quote checked: "built in 1998"'
    assert not [f for f in om.flags if f.severity == "warning"]
    info = [f.message for f in om.flags if f.severity == "info"][-1]
    assert "added 4 value(s)" in info and "sent to Anthropic's API" in info
    # What went out: the PDF itself, the prompt, and the JSON schema.
    sent = client.calls[0]
    assert sent["output_config"]["format"]["schema"] == SCHEMA
    doc = sent["messages"][0]["content"][0]
    assert doc["type"] == "document" and doc["source"]["media_type"] == "application/pdf"


def test_made_up_quote_wrong_page_or_wrong_number_is_not_used():
    bad = [
        fact("units", 52, 2, "this 52-unit community"),  # quote not printed
        fact("year_built", 1998, 1, "built in 1998"),  # right words, wrong page
        fact("price", 10500000, 2, "offered at $10,250,000"),  # number not in the quote
        fact("occupancy", 0.917, 9, "currently 91.7% occupied"),  # no such page
    ]
    om = add_ai(None, NARR, "narrative.pdf", FakeClient({"facts": bad, "lines": []}))
    assert om.facts == {}
    warns = [f.message for f in om.flags if f.severity == "warning"]
    assert len(warns) == 4 and all("Not used" in w for w in warns)
    assert any("quote wasn't found on page 2" in w for w in warns)
    assert any("quote wasn't found on page 1" in w for w in warns)
    assert any("isn't one of the numbers in the quote" in w for w in warns)
    assert any("page 9 isn't in the PDF" in w for w in warns)


def test_rules_win_and_a_disagreement_is_flagged():
    exp = EXP["larkspur-flats-om.pdf"]
    om = read_om(LARK, "om.pdf")
    # The AI misreads the price (a real quote, but the number is from another line) and offers a column the rules
    # already read; the rules values stay.
    answer = {"facts": [fact("price", 213542, 2, "Price per Unit $213,542")],
              "lines": [{"key": "noi", "column": "T-12 (as reported)", "value": 497916, "page": 3,
                         "quote": "Net Operating Income 497,916"}]}
    om = add_ai(om, LARK, "om.pdf", FakeClient(answer))
    assert om.facts["price"].value == exp["facts"]["price"]
    assert om.lines["noi"].values["T-12 (as reported)"][0] == exp["lines"]["noi"]["T-12 (as reported)"]
    assert any("rules value is used" in f.message and "asking price" in f.message for f in om.flags)


def test_broker_line_needs_its_column_on_the_page():
    answer = {"facts": [], "lines": [
        {"key": "noi", "column": "Year 2 Pro Forma", "value": 497916, "page": 3, "quote": "Net Operating Income 497,916"}]}
    om = add_ai(None, LARK, "om.pdf", FakeClient(answer))
    assert "noi" not in om.lines
    assert any("column \"Year 2 Pro Forma\" isn't printed on page 3" in f.message for f in om.flags)


def test_two_different_values_from_the_ai_are_left_blank():
    answer = {"facts": [GOOD[3], fact("price", 48, 2, "this 48-unit community")], "lines": []}
    om = add_ai(None, NARR, "narrative.pdf", FakeClient(answer))
    assert "price" not in om.facts
    assert any("different values for asking price" in f.message for f in om.flags)


def test_check_rules():
    pages = page_texts(NARR)
    assert pages[0] and pages[1]
    assert check(fact("occupancy", 0.917, 2, "91.7%   OCCUPIED"), pages, pct=True) is None  # spacing and case ignored
    assert check(fact("occupancy", 91.7, 2, "91.7% occupied"), pages, pct=True)  # 91.7 is not 91.7%
    assert check(fact("units", 48, 2, ""), pages)


def test_refusal_cut_off_and_junk_raise_plain_errors():
    for client, words in ((FakeClient({}, "refusal"), "declined"), (FakeClient({}, "max_tokens"), "cut off"),
                          (FakeClient("not json"), "wasn't readable")):
        with pytest.raises(OmAiError, match=words):
            add_ai(None, NARR, "narrative.pdf", client)


class NoKeyClient:
    """What the real SDK does with no API key or login: a bare TypeError before any request is sent."""

    def __init__(self):
        self.beta = SimpleNamespace(messages=SimpleNamespace(create=self._create))

    def _create(self, **kw):
        raise TypeError('"Could not resolve authentication method. Expected one of api_key, auth_token, or credentials to be set."')


def test_no_api_key_says_so_plainly():
    # Found running the Windows app with --om-ai and no key: it used to say only "couldn't run (TypeError)".
    with pytest.raises(OmAiError, match="no API key, so nothing was sent.*ANTHROPIC_API_KEY"):
        add_ai(None, NARR, "narrative.pdf", NoKeyClient())


def test_pipeline_cli_flag_and_scanned_pdf():
    rr = ((SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx")
    # Without the AI, a narrative OM gives a "found nothing" warning; with it, the four facts arrive and get compared.
    rep = process(rent_roll=rr, om=(NARR, "narrative.pdf"), om_ai=True, ai_client=FakeClient({"facts": GOOD, "lines": []}))
    assert rep.om.facts["units"].value == 48
    assert any(f.source == "om" and "AI reader" in f.message for f in rep.flags)
    # A scanned OM: the rules reader refuses it, and without --om-ai so does the pipeline.
    scan = (Path(__file__).parent / "fixtures" / "pdf" / "image-only.pdf").read_bytes()
    with pytest.raises(PdfError):
        process(rent_roll=rr, om=(scan, "scan.pdf"))
    rep = process(rent_roll=rr, om=(scan, "scan.pdf"), om_ai=True,
                  ai_client=FakeClient({"facts": [fact("units", 48, 1, "48 units")], "lines": []}))
    assert rep.om.facts == {}
    assert any("no text layer" in f.message for f in rep.flags)
