"""oyu/browser.py: the entry point the "try it in your browser" page (site/try/) runs under Pyodide.

Expected values come from samples/expected.json (the sample data), not from running the parser.
The same checks run inside real Pyodide in site/tests/try.test.js."""

import json
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook
from io import BytesIO

from oyu.browser import run

ROOT = Path(__file__).resolve().parents[1]
EXPECTED = json.loads((ROOT / "samples" / "expected.json").read_text())


def _file(rel):
    p = ROOT / rel
    return p.read_bytes(), p.name


def _metric(d, name):
    return next(s["value"] for s in d["summary"] if s["name"] == name)


def test_sample_numbers_and_workbook():
    j, xlsx = run(_file("samples/larkspur-flats-rent-roll.xlsx"), _file("samples/larkspur-flats-t12.xlsx"))
    d = json.loads(j)
    assert d["property"] == "Larkspur Flats (sample data)"
    assert d["summary"][0]["text"] == EXPECTED["as_of"]
    assert _metric(d, "Total units") == EXPECTED["rent_roll"]["total_units"]
    assert _metric(d, "Market rent, all units (monthly)") == EXPECTED["rent_roll"]["market_rent_monthly"]
    assert abs(_metric(d, "NOI (T-12)") - EXPECTED["t12"]["noi"]) < 0.005
    assert abs(_metric(d, "Total income (T-12)") - EXPECTED["t12"]["total_income"]) < 0.005
    assert len(d["lines"]) == EXPECTED["t12"]["line_items"]
    wb = load_workbook(BytesIO(xlsx))
    assert "Sources" in wb.sheetnames


def test_user_errors_come_back_as_json_not_exceptions():
    j, xlsx = run(None, None)
    assert "Upload a rent roll" in json.loads(j)["error"] and xlsx is None
    j, xlsx = run(_file("samples/larkspur-flats-rent-roll.xlsx"), None, as_of="not-a-date")
    assert json.loads(j)["error"] and xlsx is None
    j, xlsx = run(_file("tests/fixtures/pdf/image-only.pdf"), None)
    assert "no text" in json.loads(j)["error"].lower() and xlsx is None


def test_unit_status_override_like_the_review_screen():
    rr = _file("samples/larkspur-flats-rent-roll.xlsx")
    d = json.loads(run(rr, None)[0])
    vacant = next(u for u in d["units"] if u["status"] == "vacant")
    d2 = json.loads(run(rr, None, overrides=json.dumps({"__units__": {vacant["unit"]: "occupied"}}))[0])
    assert next(u for u in d2["units"] if u["unit"] == vacant["unit"])["status"] == "occupied"


def test_browser_path_needs_no_web_framework():
    """The page ships without FastAPI/uvicorn; importing the browser entry point must not need them."""
    code = ("import sys\n"
            "for m in ('fastapi', 'starlette', 'uvicorn', 'multipart', 'webbrowser'): sys.modules[m] = None\n"
            "import oyu.browser, oyu.pdf\n")
    subprocess.run([sys.executable, "-c", code], check=True, cwd=ROOT)


def test_web_app_still_serves_the_same_review():
    from oyu import web
    from oyu.review import review_payload
    assert web.review_payload is review_payload


def test_browser_scrub_scrambles_in_the_tab():
    # The /try/ "Scramble a file" card: shape-only scrub, bytes in, JSON + bytes out, the hidden factor never returned.
    import io
    import json as _json

    from openpyxl import load_workbook

    from oyu.browser import scrub
    from oyu.pipeline import process

    data = (ROOT / "samples/larkspur-flats-rent-roll.xlsx").read_bytes()
    info, out = scrub((data, "larkspur-flats-rent-roll.xlsx"))
    d = _json.loads(info)
    assert d["numbers_ok"] is True and d["name"] == "larkspur-flats-rent-roll (scrubbed).xlsx"
    assert "factor" not in {k for k in d} and not any(ch.isdigit() for n in d["notes"] if "factor" in n for ch in n.split("factor", 1)[1])
    after = process(rent_roll=(out, "rr.xlsx")).rent_roll.result
    # samples/expected.json: 48 units, 43 occupied, market rent 85,600 a month. Counts stay; dollars move off 85,600.
    assert after.metric("Total units") == 48 and after.metric("Occupied units") == 43
    assert after.metric("Market rent, all units (monthly)") != 85600
    ws = load_workbook(io.BytesIO(out)).active
    assert any(c.value == "U001" for row in ws.iter_rows() for c in row)


def test_browser_scrub_refuses_a_pdf_plainly():
    import json as _json

    from oyu.browser import scrub

    info, out = scrub((b"%PDF-1.4", "rr.pdf"))
    assert out is None and "export the report to Excel or CSV" in _json.loads(info)["error"]
