"""The optional AI reader for tax bills, insurance quotes and loan quotes (oyu/intake_ai.py). No network: the fake
client from tests/test_om_ai.py stands in for Claude.

What's tested is what keeps it honest: a value is used only when its quote is on the page it names and the value is
in the quote (as printed, or by one stated conversion: months to years, bps or % to a decimal). Expected values come
from scripts/make_intake_samples.py (tests/fixtures/intake/expected.json), not from running the reader.
"""

from __future__ import annotations

import base64
import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.intake_ai import _check, read_with_ai, schema
from oyu.intake_tab import DOC_SHEET
from oyu.om_ai import page_texts
from oyu.pipeline import process, to_workbook

try:
    from test_om_ai import FakeClient, fact
except ImportError:  # pragma: no cover
    from tests.test_om_ai import FakeClient, fact

FIX = Path(__file__).parent / "fixtures" / "intake"
EXP = json.loads((FIX / "expected.json").read_text())
LETTER = (FIX / "narrative-loan-quote.pdf").read_bytes()
SCAN = (Path(__file__).parent / "fixtures" / "pdf" / "image-only.pdf").read_bytes()
SAMPLES = Path(__file__).parent.parent / "samples"

GOOD = [  # quotes copied from scripts/make_intake_samples.py NARRATIVE_TEXT, page 1
    fact("loan_amount", 6500000, 1, "a first mortgage loan of $6,500,000"),
    fact("rate", 0.0615, 1, "a fixed rate of 6.150%"),
    fact("term_years", 10, 1, "its full 10 year term"),
    fact("io_years", 2, 1, "interest only for the first 24 months"),
    fact("amort_years", 30, 1, "amortize on a 30 year schedule"),
]


def test_checked_values_fill_the_blanks():
    client = FakeClient({"facts": GOOD})
    doc = read_with_ai(LETTER, "letter.pdf", "loan", client)
    assert {k: f.value for k, f in doc.facts.items()} == pytest.approx(EXP["narrative-loan-quote.pdf"])
    assert doc.facts["io_years"].note == "24 months / 12"
    assert doc.facts["rate"].ref == 'letter.pdf p1, AI read, quote checked: "a fixed rate of 6.150%"'
    assert not [f for f in doc.flags if f.severity == "warning"]  # the rules reader's "found nothing" is gone
    assert "added 5 value(s)" in doc.flags[-1].message and "your own API account" in doc.flags[-1].message


def test_the_note_names_the_model_that_answered():
    doc = read_with_ai(LETTER, "letter.pdf", "loan", FakeClient({"facts": GOOD}, model="backup-model"))
    assert "AI reader (backup-model) added" in doc.flags[-1].message


def test_one_request_with_the_pdf_and_a_numbers_only_schema():
    client = FakeClient({"facts": []})
    read_with_ai(LETTER, "letter.pdf", "loan", client)
    (call,) = client.calls
    assert call["model"] == "claude-opus-5-5" and call["fallbacks"] == "default"
    doc_block, text = call["messages"][0]["content"]
    assert base64.standard_b64decode(doc_block["source"]["data"]) == LETTER
    assert "loan quote" in text["text"] and "never a rate" in text["text"]
    keys = call["output_config"]["format"]["schema"]["properties"]["facts"]["items"]["properties"]["key"]["enum"]
    assert "loan_amount" in keys and "index" not in keys  # free text stays with the rules reader
    assert "parcel" not in schema("tax")["properties"]["facts"]["items"]["properties"]["key"]["enum"]


@pytest.mark.parametrize("bad,why", [
    (fact("loan_amount", 6500000, 2, "a first mortgage loan of $6,500,000"), "isn't in the PDF"),
    (fact("loan_amount", 6500000, 1, "a loan of $6,500,000"), "wasn't found on page 1"),
    (fact("loan_amount", 6600000, 1, "a first mortgage loan of $6,500,000"), "isn't one of the numbers"),
    (fact("io_years", 24, 1, "interest only for the first 24 months"), "in months"),  # 24 months is never 24 years
    (fact("io_years", 2, 2, "interest only for the first 24 months"), "isn't in the PDF"),
])
def test_unchecked_values_are_warnings_not_numbers(bad, why):
    doc = read_with_ai(LETTER, "letter.pdf", "loan", FakeClient({"facts": [bad]}))
    assert doc.facts == {}
    msg = next(f.message for f in doc.flags if f.severity == "warning" and f.message.startswith("AI read"))
    assert why in msg and "Not used" in msg


def test_a_coverage_ratio_close_to_the_printed_one_is_not_used():
    # Found in the Dec 23 rules vs. AI audit: 1.50x was accepted for a printed 1.25x and marked "quote checked".
    from test_om_ai import text_pdf

    q = "The loan requires a debt coverage ratio of no less than 1.25x at closing."
    doc = read_with_ai(text_pdf("Term sheet", q), "loan.pdf", "loan", FakeClient({"facts": [fact("min_dscr", 1.5, 1, q)]}))
    assert "min_dscr" not in doc.facts and any("Not used" in f.message for f in doc.flags)
    doc = read_with_ai(text_pdf("Term sheet", q), "loan.pdf", "loan", FakeClient({"facts": [fact("min_dscr", 1.25, 1, q)]}))
    assert doc.facts["min_dscr"].value == 1.25


def test_a_floating_rate_is_never_a_fixed_rate():
    data = (FIX / "larkspur-floating-term-sheet.pdf").read_bytes()
    doc = read_with_ai(data, "ts.pdf", "loan", FakeClient({"facts": [fact("rate", 0.0275, 1, "SOFR + 2.75%")]}))
    assert "rate" not in doc.facts
    assert any("floating rate, not a fixed one" in f.message for f in doc.flags)
    assert doc.facts["spread"].value == pytest.approx(EXP["larkspur-floating-term-sheet.pdf"]["spread"])  # rules read it


def test_bps_and_months_conversions_are_checked():
    pages = page_texts((FIX / "larkspur-floating-term-sheet.pdf").read_bytes())
    assert _check(fact("spread", 0.0275, 1, "Spread 275 bps"), pages, "pct_or_bps", "spread") == (None, "275 bps / 10,000")
    assert _check(fact("term_years", 3, 1, "Loan Term 36 months"), pages, "years", "term_years") == (None, "36 months / 12")
    assert _check(fact("term_years", 4, 1, "Loan Term 36 months"), pages, "years", "term_years")[0]


def test_rules_win_and_disagreements_are_flagged():
    data = (FIX / "larkspur-tax-bill.pdf").read_bytes()
    answer = {"facts": [fact("total_tax", 5417500, 1, "Assessed Value $5,417,500")]}  # on the page, but the wrong line
    doc = read_with_ai(data, "tax.pdf", "tax", FakeClient(answer))
    assert doc.facts["total_tax"].value == EXP["larkspur-tax-bill.pdf"]["total_tax"]
    assert any("The rules value is used" in f.message for f in doc.flags if f.severity == "warning")


def test_two_ai_values_for_one_thing_are_left_blank():
    answer = {"facts": [fact("amort_years", 30, 1, "amortize on a 30 year schedule"), fact("amort_years", 10, 1, "its full 10 year term")]}
    doc = read_with_ai(LETTER, "letter.pdf", "loan", FakeClient(answer))
    assert "amort_years" not in doc.facts
    assert any("different values for amortization (AI)" in f.message for f in doc.flags)


def test_scanned_pdf_gives_warnings_only():
    doc = read_with_ai(SCAN, "scan.pdf", "insurance", FakeClient({"facts": [fact("premium", 41250, 1, "Annual Premium $41,250")]}))
    assert doc.facts == {}
    assert any("no text layer (scanned)" in f.message for f in doc.flags)


def test_pipeline_and_tab():
    s = SAMPLES
    rep = process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "rr.xlsx"),
                  t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "t12.xlsx"),
                  docs=[(LETTER, "letter.pdf", "loan")], docs_ai=True, ai_client=FakeClient({"facts": GOOD}))
    ws = load_workbook(io.BytesIO(to_workbook(rep)))[DOC_SHEET]
    rows = {ws.cell(row=r, column=1).value: r for r in range(ws.max_row, 0, -1)}
    r = rows["Loan amount"]
    assert ws.cell(row=r, column=2).value == EXP["narrative-loan-quote.pdf"]["loan_amount"]
    assert "AI read, quote checked" in str(ws.cell(row=r, column=3).value)
    qu = load_workbook(io.BytesIO(to_workbook(rep)))["Quick Underwrite"]
    assert qu["B7"].value in (None, "")  # never typed in


def test_cli_needs_a_document(capsys):
    from oyu.cli import main

    with pytest.raises(SystemExit):
        main([str(SAMPLES / "larkspur-flats-t12.xlsx"), "--docs-ai"])
    assert "--docs-ai reads the files" in capsys.readouterr().err
