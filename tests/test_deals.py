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
    # activity.jsonl is the history (who did what, no numbers); .oyu.lock is an empty lock file (teams, oyu/wslock.py).
    assert files == [".oyu.lock", "activity.jsonl", "deals.json", f"deals/{d['id']}/v1.xlsx"]
    assert (tmp_path / ".oyu.lock").read_bytes() == b""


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
    assert files == [".oyu.lock", "activity.jsonl", "deals.json", "v1.xlsx"]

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


# ---------- compare side by side ----------

@needs_lo
def test_compare_two_deals(tmp_path, fresh, priced):
    ws = Workspace(tmp_path)
    a = ws.save(fresh, "fresh.xlsx", name="A")
    b = ws.save(priced, "filled.xlsx", name="B", stage="underwriting")
    c = ws.compare([a["id"], b["id"]])
    assert [d["name"] for d in c["deals"]] == ["A", "B"]
    assert [r["key"] for r in c["rows"]] == D.KEPT_FIGS
    row = {r["key"]: r for r in c["rows"]}
    assert [x["value"] for x in row["units"]["cells"]] == [RR["total_units"], RR["total_units"]]
    assert row["price"]["cells"][0]["value"] in (None, "") and row["price"]["cells"][1]["value"] == PRICE
    assert row["cap_t12"]["cells"][1]["value"] == pytest.approx(NOI / PRICE)
    for r in c["rows"]:  # every number is the saved value of the cell it names, in that deal's workbook
        for d, f in zip((a, b), r["cells"]):
            if f and f["ref"]:
                assert f["value"] == _cell(ws.workbook(d["id"])[0], f["ref"]), (d["name"], r["key"])
    lines = ws.compare_csv([a["id"], b["id"]]).splitlines()
    import csv as _csv

    assert next(_csv.reader([lines[0]])) == ["Line", "A (v1, Screening)", "Cell", "B (v1, Underwriting)", "Cell"]
    price_line = next(x for x in lines if x.startswith("Purchase price,"))
    assert ",10000000,Deal Summary!B" in price_line


def test_compare_needs_two_to_four(tmp_path, fresh):
    ws = Workspace(tmp_path)
    ids = [ws.save(fresh, "a.xlsx", name=f"D{i}")["id"] for i in range(5)]
    with pytest.raises(WorkspaceError, match="Pick 2 to 4"):
        ws.compare(ids[:1])
    with pytest.raises(WorkspaceError, match="Pick 2 to 4"):
        ws.compare(ids)
    with pytest.raises(WorkspaceError, match="Pick 2 to 4"):
        ws.compare([ids[0], ids[0]])  # the same deal twice is one deal
    assert len(ws.compare(ids[:4])["deals"]) == 4


def test_web_compare(monkeypatch, tmp_path, fresh):
    monkeypatch.setenv(D.ENV, str(tmp_path))
    from oyu import web

    c = TestClient(web.app)
    ws = Workspace(tmp_path)
    a, b = ws.save(fresh, "a.xlsx", name="A")["id"], ws.save(fresh, "b.xlsx", name="B")["id"]
    j = c.get(f"/api/deals/compare?ids={a}&ids={b}").json()
    assert [d["name"] for d in j["deals"]] == ["A", "B"]
    assert c.get(f"/api/deals/compare?ids={a}").status_code == 422
    csv_r = c.get(f"/api/deals/compare.csv?ids={a}&ids={b}")
    assert csv_r.status_code == 200 and csv_r.text.startswith("Line,")
    assert "Compare selected" in c.get("/deals").text


# ---------- turning it on from the desktop app ----------

def test_switch_only_in_the_desktop_app(monkeypatch, tmp_path):
    monkeypatch.delenv(D.ENV, raising=False)
    monkeypatch.delenv(D.DESKTOP_ENV, raising=False)
    monkeypatch.setenv(D.SETTINGS_ENV, str(tmp_path / "settings.json"))
    from oyu import web

    c = TestClient(web.app)
    assert c.get("/deals").status_code == 404  # self-host server: no switch, same as before
    assert c.post("/api/workspace", data={"folder": str(tmp_path / "ws")}, headers=H).status_code == 404
    assert not (tmp_path / "ws").exists() and not (tmp_path / "settings.json").exists()
    assert "Save deals on this computer" not in c.get("/").text


def test_desktop_turn_on_and_off(monkeypatch, tmp_path, fresh):
    monkeypatch.delenv(D.ENV, raising=False)
    monkeypatch.setenv(D.DESKTOP_ENV, "1")
    monkeypatch.setenv(D.SETTINGS_ENV, str(tmp_path / "cfg" / "settings.json"))
    from oyu import web

    c = TestClient(web.app)
    page = c.get("/").text
    assert 'href="/deals">Save deals on this computer' in page and "Save to my deals" not in page
    setup = c.get("/deals")
    assert setup.status_code == 200 and "Turn on saved deals" in setup.text
    assert c.get("/api/deals").status_code == 404

    folder = tmp_path / "My Deals"
    assert c.post("/api/workspace", data={"folder": str(folder)}).status_code == 403  # needs the app's header
    assert not folder.exists()
    assert c.post("/api/workspace", data={"folder": "relative/path"}, headers=H).status_code == 422
    (tmp_path / "afile").write_text("x")
    assert "is a file" in c.post("/api/workspace", data={"folder": str(tmp_path / "afile")}, headers=H).json()["detail"]

    r = c.post("/api/workspace", data={"folder": str(folder)}, headers=H)
    assert r.status_code == 200 and r.json()["folder"] == str(folder.resolve())
    assert folder.is_dir() and list(folder.iterdir()) == []  # nothing saved until a deal is
    assert D.saved_workspace() == folder.resolve()
    assert "Save to my deals" in c.get("/").text and c.get("/api/deals").json()["desktop"] is True
    d = Workspace(folder).save(fresh, "a.xlsx")

    assert c.post("/api/workspace/off", headers=H).json() == {"off": True}
    assert D.saved_workspace() is None and D.workspace_from_env() is None
    assert (folder / "deals.json").exists() and Workspace(folder).get(d["id"])  # off never deletes
    assert "Turn on saved deals" in c.get("/deals").text


def test_desktop_launch_uses_the_remembered_folder(monkeypatch, tmp_path):
    from oyu import desktop

    monkeypatch.setenv(D.ENV, "")  # main() sets these; monkeypatch puts them back afterwards
    monkeypatch.setenv(D.DESKTOP_ENV, "0")
    monkeypatch.setenv(D.SETTINGS_ENV, str(tmp_path / "settings.json"))
    folder = tmp_path / "deals"
    folder.mkdir()
    D.remember_workspace(folder)
    seen = {}

    class FakeServer:
        def __init__(self, config):
            pass

        def run(self):
            import os

            seen["ws"], seen["desk"] = os.environ.get(D.ENV), os.environ.get(D.DESKTOP_ENV)

    import uvicorn

    monkeypatch.setattr(uvicorn, "Server", FakeServer)
    monkeypatch.setattr(uvicorn, "Config", lambda *a, **k: None)
    monkeypatch.setattr(desktop, "_our_app_on", lambda port: False)
    assert desktop.main(["--no-browser", "--port", "0"]) == 0
    assert seen == {"ws": str(folder), "desk": "1"}
    # A remembered folder that's gone (unplugged drive) leaves saved deals off rather than making a new one.
    monkeypatch.setenv(D.ENV, "")
    folder.rmdir()
    assert desktop.main(["--no-browser", "--port", "0"]) == 0
    assert seen["ws"] in (None, "") and not folder.exists()
