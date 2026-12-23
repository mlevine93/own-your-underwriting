"""The optional AI reader for offering memos (oyu/om_ai.py). No network: a fake client stands in for Claude.

What's tested is the part that keeps the AI honest: a value is used only when its quote is printed on the page it
names and the value is one of the numbers in that quote. Expected values come from scripts/make_om_samples.py
(tests/fixtures/om/expected.json), not from running the reader.
"""

from __future__ import annotations

import io
import json
from pathlib import Path
from types import SimpleNamespace

import pytest

from oyu.om import read_om
from oyu.om_ai import MODEL, SCHEMA, OmAiError, add_ai, check, page_lines, page_texts
from oyu.pdf import PdfError
from oyu.pipeline import process

FIX = Path(__file__).parent / "fixtures" / "om"
EXP = json.loads((FIX / "expected.json").read_text())
NARR = (FIX / "narrative.pdf").read_bytes()
LARK = (FIX / "larkspur-flats-om.pdf").read_bytes()
SAMPLES = Path(__file__).parent.parent / "samples"


class FakeClient:
    """Answers like the API would: one text block holding JSON. Records what it was sent."""

    def __init__(self, answer: dict | str, stop_reason: str = "end_turn", model: str = MODEL):
        self.answer, self.stop_reason, self.model, self.calls = answer, stop_reason, model, []
        self.beta = SimpleNamespace(messages=SimpleNamespace(create=self._create))

    def _create(self, **kw):
        self.calls.append(kw)
        text = self.answer if isinstance(self.answer, str) else json.dumps(self.answer)
        return SimpleNamespace(model=self.model, stop_reason=self.stop_reason, content=[SimpleNamespace(type="text", text=text)])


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


def test_the_note_names_the_model_that_answered():
    # The API can hand a declined request to a backup model; its reply's `model` says which one answered.
    om = add_ai(None, NARR, "narrative.pdf", FakeClient({"facts": GOOD, "lines": []}, model="backup-model"))
    assert "AI reader (backup-model) added" in om.flags[-1].message and MODEL not in om.flags[-1].message
    om = add_ai(None, NARR, "narrative.pdf", FakeClient({"facts": GOOD, "lines": []}))
    assert f"AI reader ({MODEL}) added" in om.flags[-1].message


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


def text_pdf(*rows) -> bytes:
    """A one-page PDF: each row is a sentence, or a list of (x, text) pieces."""
    from reportlab.pdfgen.canvas import Canvas

    buf = io.BytesIO()
    c = Canvas(buf)
    for i, row in enumerate(rows):
        for x, text in ([(60, row)] if isinstance(row, str) else row):
            c.drawString(x, 740 - 22 * i, text)
    c.save()
    return buf.getvalue()


@pytest.mark.parametrize("printed,right,wrong", [
    ("coverage of 1.25x", 1.25, (1.5, 1.0, 1.2, 1.251)),
    ("a 7.5 year term", 7.5, (7, 8, 7.4)),
    ("millage of 18.45", 18.45, (18, 18.9, 18.5)),
    ("price of $10,250,000", 10250000, (10250000.4, 10250001)),
])
def test_the_number_must_match_exactly(printed, right, wrong):
    # A 1.50x answer for a printed 1.25x used to pass: anything within 0.5 was accepted.
    pages = page_texts(text_pdf(printed))
    assert check(fact("x", right, 1, printed), pages) is None
    for v in wrong:
        assert "isn't one of the numbers" in check(fact("x", v, 1, printed), pages), v
    assert check(fact("x", 0.0615, 1, "6.15"), page_texts(text_pdf("rate 6.15")), pct=True) is None  # percent sign not printed
    assert check(fact("x", 0.0640, 1, "6.15"), page_texts(text_pdf("rate 6.15")), pct=True)


HEAD = [(60, "Financial Summary"), (300, "T-12"), (420, "Year 1 Pro Forma")]
NOI_ROW = [(60, "Net Oper. Inc."), (300, "1,800,000"), (420, "2,400,000")]
NOI_QUOTE = "Net Oper. Inc. 1,800,000 2,400,000"


def noi(column, value, quote=NOI_QUOTE):
    return {"key": "noi", "column": column, "value": value, "page": 1, "quote": quote}


def ai_lines(data, *lines):
    return add_ai(None, data, "om.pdf", FakeClient({"facts": [], "lines": list(lines)}))


def test_broker_numbers_have_to_sit_under_the_column_named():
    data = text_pdf(HEAD, NOI_ROW)
    om = ai_lines(data, noi("T-12", 1800000), noi("Year 1 Pro Forma", 2400000))
    assert {c: v for c, (v, _) in om.lines["noi"].values.items()} == {"T-12": 1800000, "Year 1 Pro Forma": 2400000}
    # Swapped: both numbers are printed on the line and both headings on the page, but not over each other.
    om = ai_lines(data, noi("T-12", 2400000), noi("Year 1 Pro Forma", 1800000))
    assert om.lines == {}
    warns = [f.message for f in om.flags if f.severity == "warning"]
    assert any('lines up under "Year 1 Pro Forma", not "T-12"' in w and "Not used" in w for w in warns)
    assert any('lines up under "T-12", not "Year 1 Pro Forma"' in w for w in warns)


def test_the_closest_heading_row_decides():
    # Two tables on one page with the columns the other way round, a title and a row label that also say "T-12".
    data = text_pdf("T-12 Summary", HEAD, [(60, "Vacancy (T-12)"), (300, "50,000"), (420, "40,000")],
                    [(60, "Per plan"), (300, "Year 1 Pro Forma"), (420, "T-12")], [(60, "Taxes (T-12)"), (300, "9,000"), (420, "8,000")], NOI_ROW)
    om = ai_lines(data, noi("T-12", 2400000), noi("Year 1 Pro Forma", 1800000))
    assert {c: v for c, (v, _) in om.lines["noi"].values.items()} == {"T-12": 2400000, "Year 1 Pro Forma": 1800000}
    assert ai_lines(data, noi("T-12", 1800000)).lines == {}


def test_a_per_unit_number_is_not_the_t12_number():
    data = text_pdf([(300, "T-12"), (420, "Per Unit")], [(60, "Net Oper. Inc."), (300, "1,800,000"), (420, "8,333")])
    om = ai_lines(data, noi("T-12", 8333, "Net Oper. Inc. 1,800,000 8,333"))
    assert om.lines == {} and any('lines up under "Per Unit"' in f.message for f in om.flags)


def test_a_heading_that_is_only_in_a_sentence_does_not_count():
    data = text_pdf("Figures below are T-12 unless a different period is noted in the text.", NOI_ROW)
    om = ai_lines(data, noi("T-12", 1800000))
    assert om.lines == {} and any("couldn't be confirmed" in f.message for f in om.flags)


def test_every_line_of_the_sample_memo_passes_in_its_own_column():
    # Expected values from scripts/make_om_samples.py. Each number is accepted in its column and refused in the other.
    from oyu.om_ai import check_column
    from oyu.om import LINES

    page = page_lines(LARK)[2]
    t12, y1 = "T-12 (as reported)", "Year 1 Pro Forma"
    rows = {k: next(ln.text for ln in page if any(s.text.replace(",", "").strip("()-$") == str(abs(int(v[t12]))) for s in ln.segs))
            for k, v in EXP["larkspur-flats-om.pdf"]["lines"].items()}
    assert len(rows) >= 6 and set(rows) <= {k for k, _, _ in LINES}
    for key, quote in rows.items():
        want = EXP["larkspur-flats-om.pdf"]["lines"][key]
        for col, other in ((t12, y1), (y1, t12)):
            item = {"key": key, "column": col, "value": want[col], "page": 3, "quote": quote}
            assert check_column(item, page) is None, (key, col)
            assert "lines up under" in check_column({**item, "column": other}, page), (key, col)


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
