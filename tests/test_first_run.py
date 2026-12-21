"""First-run polish (Dec 16): walking the self-host app with the Wrenfield package like a first-time analyst.

Expected values come from the sample files themselves (the title cell they print, samples/wrenfield-commons/expected.json),
not from running the parser."""

from __future__ import annotations

import io
import json
import re
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import load_workbook

from oyu.pipeline import process
from oyu.review import review_payload
from oyu.web import DEALS_PAGE, app, render_page

ROOT = Path(__file__).resolve().parents[1]
WREN = ROOT / "samples" / "wrenfield-commons"
EXP = json.loads((WREN / "expected.json").read_text())
EDGE = ROOT / "tests" / "fixtures" / "edge"


def wren(name: str) -> tuple[bytes, str]:
    p = WREN / f"wrenfield-commons-{name}"
    return p.read_bytes(), p.name


def _printed_name() -> str:
    # The name exactly as the rent roll prints it in A1 (the generator adds the property code after the name).
    return load_workbook(WREN / "wrenfield-commons-rent-roll.xlsx").active["A1"].value


def _payload():
    return review_payload(process(rent_roll=wren("rent-roll.xlsx"), t12=wren("t12.xlsx"), ar=wren("ar-aging.xlsx")))


def test_review_names_the_property_from_the_file():
    # Printed as "Wrenfield Commons (wrnfld)": the Yardi property code is left off what we show (Dec 17 QA fix).
    name = _printed_name()
    assert name.startswith(EXP["property"]) and name != EXP["property"]
    assert _payload()["property"] == EXP["property"]


def test_ar_tie_outs_are_labeled_ar_not_t12():
    checks = _payload()["checks"]
    ar = [c for c in checks if "'Grand Total'" in c["name"] or "'Total Current'" in c["name"] or "'Total Past'" in c["name"]]
    assert len(ar) == 3
    assert all(c["name"].startswith("A/R aging: ") for c in ar), [c["name"] for c in ar]
    assert not any(c["name"].startswith("T-12: 'Total") for c in checks)


def test_highlighted_t12_line_says_why():
    # The Feb 2026 tax true-up (ANSWER_KEY: a $12,400 credit in Feb) highlights Real Estate Taxes; the line must say so.
    lines = {l["label"]: l for l in _payload()["lines"]}
    taxes = lines["Real Estate Taxes"]
    assert taxes["needs_review"] and taxes["category"] == "taxes"
    assert "Feb 2026" in taxes["flag"] and "12,400" in taxes["flag"]
    assert lines["Insurance Claim Proceeds"]["flag"]  # unmapped one-off
    assert all(l["flag"] is None for l in lines.values() if not l["needs_review"])


def test_workbook_download_is_named_for_the_property():
    c = TestClient(app)
    data, name = wren("rent-roll.xlsx")
    r = c.post("/process", files={"rent_roll": (name, data)})
    assert r.status_code == 200
    assert f'filename="{EXP["property"]} underwriting.xlsx"' in r.headers["content-disposition"]
    # A file with no title rows prints no name: the generic name, never a made-up one.
    csv = EDGE / "juniper-future-residents.csv"
    r = c.post("/process", files={"rent_roll": (csv.name, csv.read_bytes())})
    assert r.status_code == 200 and 'filename="underwriting.xlsx"' in r.headers["content-disposition"]
    assert "Rent Roll (clean)" in load_workbook(io.BytesIO(r.content)).sheetnames


def test_page_groups_the_uploads_and_says_what_next():
    page = render_page(deals=True)
    core, package, options = page.index("1. The rent roll and T-12"), page.index("2. The rest of the deal package"), page.index("<details class=\"more\"><summary>Options")
    assert core < page.index('name="rent_roll"') < page.index('name="t12"') < package < page.index('name="om"') < page.index('name="ar"') < options
    assert options < page.index('name="as_of"') < page.index('name="mapping"') < page.index('name="thresholds"')
    assert "What to do next" in page and "Quick Underwrite" in page and 'href="/deals"' in page
    assert "github.com" not in page  # the repo is private: a link there is a dead end
    assert "scanned report is read page by page" in page
    assert not re.search(r"(?<!\$)\{[a-z_0-9]+\}", page)


def test_hosted_page_keeps_its_shape():
    page = render_page(scrub=False, scans=False)  # what oyu/hosted/app.py renders
    assert "2. The rest of the deal package" not in page and "1. The rent roll" not in page
    assert "The rent roll and T-12" in page and 'name="as_of"' in page
    assert "Make an IC memo and deck" not in page and "scanned report" not in page
    assert not re.search(r"(?<!\$)\{[a-z_0-9]+\}", page)  # no placeholder left on the page


def test_deals_rollup_says_no_price_instead_of_zero():
    assert "no price typed yet" in DEALS_PAGE
