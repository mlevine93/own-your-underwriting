"""Saved deals and the pipeline (oyu/deals.py, web /deals and /api/deals*, `oyu-deals`).

Private mode (no workspace) must stay exactly as before: nothing saved, deal routes answer 404, page unchanged.
Expected numbers come from samples/expected.json and the inputs typed in tests/test_report.py, never from running
the code. Every saved number must equal the saved value of the cell it names.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from oyu import deals as D
from oyu.deals import Workspace, WorkspaceError
from oyu.report import NotRecalculated

try:
    from test_report import LOAN, PRICE, filled_book, larkspur_book
    from test_workbook import needs_lo
except ImportError:  # pragma: no cover
    from tests.test_report import LOAN, PRICE, filled_book, larkspur_book
    from tests.test_workbook import needs_lo

ROOT = Path(__file__).parent.parent
EXPECTED = json.loads((ROOT / "samples" / "expected.json").read_text())
RR, T12 = EXPECTED["rent_roll"], EXPECTED["t12"]
NOI = T12["total_income"] - T12["total_expenses"]
SAMPLES = ROOT / "samples"
H = {"X-OYU-Deals": "1"}


@pytest.fixture(scope="module")
def fresh() -> bytes:
    """The workbook straight from the sample files, with saved results, nothing typed in."""
    return larkspur_book()


@pytest.fixture(scope="module")
def priced() -> bytes | None:
    """The sample workbook with a price and loan typed and recalculated in LibreOffice (None without it)."""
    from oyu.report import recalculate

    return recalculate(filled_book())


def _cell(data: bytes, ref: str):
    sheet, c = ref.split("!")
    return load_workbook(io.BytesIO(data), data_only=True)[sheet][c].value


# ---------- the workspace ----------

def test_save_new_deal_keeps_numbers_with_their_cells(tmp_path, fresh):
    ws = Workspace(tmp_path)
    d = ws.save(fresh, "underwriting.xlsx")
    assert d["stage"] == "screening" and d["stage_name"] == "Screening"
    assert d["name"] == "Larkspur Flats (sample data)"  # the property name printed in the sample files
    v = d["latest"]
    assert v["n"] == 1 and v["source_name"] == "underwriting.xlsx"
    f = v["figs"]
    assert f["units"]["value"] == RR["total_units"] and f["units"]["ref"].startswith("Deal Summary!B")
    assert f["occupancy"]["value"] == pytest.approx(RR["occupied"] / RR["total_units"])
    assert f["noi_uw"]["value"] == pytest.approx(NOI)
    # Nothing typed yet: price and returns are blank, never 0.
    for k in ("price", "price_unit", "cap_t12", "irr_lev", "em", "dscr"):
        assert f[k]["value"] in (None, ""), k
        assert f[k]["text"] == "—", k
    # Every kept number is the saved value of the cell it names, in the file we stored.
    saved, _ = ws.workbook(d["id"])
    assert saved == fresh
    for k, g in f.items():
        if g["ref"]:
            assert g["value"] == _cell(saved, g["ref"]), k
    # On disk: the index and one workbook, nothing else (no rent roll, no T-12).
    files = sorted(p.relative_to(tmp_path).as_posix() for p in tmp_path.rglob("*") if p.is_file())
    assert files == ["deals.json", f"deals/{d['id']}/v1.xlsx"]


def test_versions_stage_notes_and_real_delete(tmp_path, fresh):
    ws = Workspace(tmp_path)
    d = ws.save(fresh, "a.xlsx", name="  Larkspur   test ", stage="underwriting")
    assert d["name"] == "Larkspur test" and d["stage"] == "underwriting"
    d2 = ws.save(fresh, "b.xlsx", deal_id=d["id"])
    assert d2["id"] == d["id"] and [v["n"] for v in d2["versions"]] == [1, 2]
    assert d2["stage"] == "underwriting"  # a new version keeps the stage unless one is picked
    assert ws.workbook(d["id"], 1)[1] == "Larkspur test v1.xlsx"
    assert ws.update(d["id"], stage="loi", notes="Call broker")["stage_name"] == "LOI sent"
    assert ws.get(d["id"])["notes"] == "Call broker"
    with pytest.raises(WorkspaceError, match="Pick a stage"):
        ws.update(d["id"], stage="won")
    with pytest.raises(WorkspaceError, match="needs a name"):
        ws.update(d["id"], name="   ")
    ws.delete(d["id"])
    assert ws.deals() == []
    assert not (tmp_path / "deals" / d["id"]).exists()
    with pytest.raises(WorkspaceError, match="Unknown deal"):
        ws.get(d["id"])


def test_refuses_what_it_cant_read(tmp_path):
    ws = Workspace(tmp_path)
    with pytest.raises(ValueError, match="isn't a readable .xlsx"):
        ws.save(b"not a zip", "x.xlsx")
    with pytest.raises(NotRecalculated):  # formulas with no saved results: we won't keep blanks for numbers
        ws.save(larkspur_book(cached_values=False), "x.xlsx")
    assert not (tmp_path / "deals.json").exists()
    with pytest.raises(WorkspaceError, match="Unknown deal"):
        ws.workbook("../../etc")


def test_rollup_counts_blanks_instead_of_zeros(tmp_path, fresh):
    ws = Workspace(tmp_path)
    a = ws.save(fresh, "a.xlsx", name="A")
    ws.save(fresh, "b.xlsx", name="B", stage="passed")
    r = ws.rollup()
    assert r["total"] == 2 and r["active"] == 1
    assert r["by_stage"]["screening"] == 1 and r["by_stage"]["passed"] == 1
    assert r["units"] == RR["total_units"] and r["units_blank"] == 0
    assert r["price"] == 0 and r["price_blank"] == 1  # no price typed: counted as blank, not as $0
    ws.update(a["id"], stage="closed")
    assert ws.rollup()["active"] == 0


@needs_lo
def test_priced_deal_and_rollup(tmp_path, fresh, priced):
    assert priced is not None
    ws = Workspace(tmp_path)
    d = ws.save(priced, "filled.xlsx", stage="underwriting")
    f = d["latest"]["figs"]
    assert f["price"]["value"] == PRICE and f["price"]["text"] == "$10,000,000"
    assert f["price_unit"]["value"] == pytest.approx(PRICE / RR["total_units"])
    assert f["cap_t12"]["value"] == pytest.approx(NOI / PRICE)
    assert f["loan"]["value"] == LOAN and f["ltv"]["value"] == pytest.approx(LOAN / PRICE)
    for k, g in f.items():
        if g["ref"]:
            assert g["value"] == _cell(priced, g["ref"]), k
    ws.save(fresh, "fresh.xlsx")
    r = ws.rollup()
    assert r["active"] == 2 and r["units"] == 2 * RR["total_units"]
    assert r["price"] == PRICE and r["price_blank"] == 1
    rows = ws.to_csv().splitlines()
    assert rows[0].startswith("Deal,Stage,Version,Saved,Property name in file,Units,Units (cell)")
    assert any(",10000000,Deal Summary!B" in row for row in rows[1:])


@needs_lo
def test_recalc_keeps_the_recalculated_file(tmp_path):
    ws = Workspace(tmp_path)
    d = ws.save(filled_book(), "filled.xlsx", recalc=True)
    saved, _ = ws.workbook(d["id"])
    f = d["latest"]["figs"]
    assert f["price"]["value"] == PRICE
    assert _cell(saved, f["cap_t12"]["ref"]) == pytest.approx(NOI / PRICE)


def test_damaged_index_is_never_overwritten(tmp_path, fresh):
    (tmp_path / "deals.json").write_text("{oops")
    with pytest.raises(WorkspaceError, match="can't be read"):
        Workspace(tmp_path).save(fresh, "a.xlsx")
    assert (tmp_path / "deals.json").read_text() == "{oops"


def test_tampered_version_file_name_is_refused(tmp_path, fresh):
    ws = Workspace(tmp_path)
    d = ws.save(fresh, "a.xlsx")
    idx = json.loads((tmp_path / "deals.json").read_text())
    idx["deals"][0]["versions"][0]["file"] = "../../deals.json"
    (tmp_path / "deals.json").write_text(json.dumps(idx))
    with pytest.raises(WorkspaceError, match="isn't one this tool wrote"):
        ws.workbook(d["id"])


# ---------- command line ----------

def test_cli(tmp_path, fresh, capsys, monkeypatch):
    monkeypatch.delenv(D.ENV, raising=False)
    assert D.main(["list"]) == 2  # no workspace: refuses, saves nothing
    book = tmp_path / "underwriting.xlsx"
    book.write_bytes(fresh)
    w = str(tmp_path / "ws")
    assert D.main(["--workspace", w, "add", str(book)]) == 0
    out = capsys.readouterr().out
    assert "Saved Larkspur Flats (sample data)" in out and f"Units: {RR['total_units']}" in out
    deal = Workspace(w).deals()[0]["id"]
    assert D.main(["--workspace", w, "stage", deal, "contract"]) == 0
    assert "Under contract" in capsys.readouterr().out
    assert D.main(["--workspace", w, "list"]) == 0
    assert "[Under contract]" in capsys.readouterr().out
    assert D.main(["--workspace", w, "get", deal, str(tmp_path / "copy.xlsx")]) == 0
    assert (tmp_path / "copy.xlsx").read_bytes() == fresh
    assert D.main(["--workspace", w, "delete", deal, "--yes"]) == 0
    assert Workspace(w).deals() == []


# ---------- web ----------

def _files():
    return {"rent_roll": ("larkspur-flats-rent-roll.xlsx", (SAMPLES / "larkspur-flats-rent-roll.xlsx").read_bytes()),
            "t12": ("larkspur-flats-t12.xlsx", (SAMPLES / "larkspur-flats-t12.xlsx").read_bytes())}


def test_private_mode_is_unchanged(monkeypatch, tmp_path):
    monkeypatch.delenv(D.ENV, raising=False)
    from oyu import web

    c = TestClient(web.app)
    page = c.get("/").text
    assert "Save to my deals" not in page and "/deals" not in page and "Saved deals are on" not in page
    for url in ("/deals", "/api/deals", "/api/deals.csv"):
        r = c.get(url)
        assert r.status_code == 404 and "Saved deals are off" in r.json()["detail"], url
    assert c.post("/api/deals/from-files", files=_files(), headers=H).status_code == 404
    # The hosted app shares this page and never shows deals.
    assert "Save to my deals" not in web.render_page(topbar="<div>acct</div>", scrub=False)


def test_web_save_from_files_then_pipeline(monkeypatch, tmp_path, fresh):
    monkeypatch.setenv(D.ENV, str(tmp_path))
    from oyu import web

    c = TestClient(web.app)
    page = c.get("/").text
    assert "Save to my deals" in page and 'href="/deals"' in page
    assert "Your deals" in c.get("/deals").text

    # Changing anything needs the app's header (a form on another site can't send it).
    assert c.post("/api/deals/from-files", files=_files()).status_code == 403
    assert not (tmp_path / "deals.json").exists()

    r = c.post("/api/deals/from-files", files=_files(), headers=H)
    assert r.status_code == 200, r.text
    d = r.json()
    assert d["name"] == "Larkspur Flats (sample data)" and d["stage"] == "screening"
    assert d["latest"]["figs"]["units"]["value"] == RR["total_units"]
    # Only the workbook was kept, not the uploads.
    files = sorted(p.name for p in tmp_path.rglob("*") if p.is_file())
    assert files == ["deals.json", "v1.xlsx"]

    j = c.get("/api/deals").json()
    assert [x["id"] for x in j["deals"]] == [d["id"]]
    assert j["rollup"]["units"] == RR["total_units"] and j["rollup"]["price_blank"] == 1
    assert [s["key"] for s in j["stages"]] == [k for k, _ in D.STAGES]

    assert c.post(f"/api/deals/{d['id']}", data={"stage": "loi"}, headers=H).json()["stage_name"] == "LOI sent"
    assert c.post(f"/api/deals/{d['id']}", data={"stage": "nope"}, headers=H).status_code == 422

    up = c.post("/api/deals", files={"model": ("mine.xlsx", fresh)}, data={"deal_id": d["id"]}, headers=H).json()
    assert [v["n"] for v in up["versions"]] == [1, 2] and up["stage"] == "loi"
    assert c.post("/api/deals", files={"model": ("x.csv", b"a,b")}, headers=H).status_code == 422

    wb = c.get(f"/api/deals/{d['id']}/workbook?v=2")
    assert wb.status_code == 200 and wb.content == fresh
    assert 'filename="Larkspur Flats (sample data) v2.xlsx"' in wb.headers["content-disposition"]
    csv_text = c.get("/api/deals.csv").text
    assert csv_text.splitlines()[1].startswith("Larkspur Flats (sample data),LOI sent,2,")

    assert c.post(f"/api/deals/{d['id']}/delete").status_code == 403
    assert c.post(f"/api/deals/{d['id']}/delete", headers=H).status_code == 200
    assert c.get("/api/deals").json()["deals"] == []
    assert not (tmp_path / "deals" / d["id"]).exists()
