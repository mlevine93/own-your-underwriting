"""oyu-scrub: personal details out, numbers untouched. Every name, email and phone here is made up in the test."""

from __future__ import annotations

import io
import zipfile
from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment

from oyu.pipeline import process
from oyu.scrub import STAND_IN_PROPERTY, StandIns, main, personal_kind, scrub_file

ROOT = Path(__file__).resolve().parent.parent

# Made-up people. None of these strings may survive anywhere in the scrubbed file.
SECRETS = ["Quill Ashdown", "Marisol Vantreek", "Otto Brenneman", "qashdown@example.org", "(312) 555-0199", "312-555-0142",
           "078-05-1120", "Gate code 4471", "Thornbury Gardens", "Fennick Holdings LLC", "Petra Lindqvist"]


def fake_rent_roll() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Rent Roll"
    ws.append(["Thornbury Gardens"])
    ws.append(["Rent Roll as of 11/30/2026"])
    ws.append(["Unit", "Floorplan", "SqFt", "Resident", "Email", "Phone", "Status", "Market Rent", "Lease Rent", "Lease Start", "Lease End", "Notes"])
    rows = [
        (101, "1x1", 700, "Quill Ashdown", "qashdown@example.org", "(312) 555-0199", "Occupied", 1500, 1450, date(2026, 1, 1), date(2026, 12, 31), "Gate code 4471"),
        (102, "1x1", 700, "Marisol Vantreek", None, "312-555-0142", "Occupied", 1500, 1400, date(2025, 6, 1), date(2026, 5, 31), "SSN on file 078-05-1120"),
        (103, "2x2", 1000, "VACANT", None, None, "Vacant", 1900, None, None, None, None),
        (104, "2x2", 1000, "Otto Brenneman", None, None, "Occupied", 1900, 1850, date(2026, 3, 1), date(2027, 2, 28), "Thornbury Gardens transfer"),
        (105, "2x2", 1000, "MODEL", None, None, "Model", 1900, None, None, None, None),
    ]
    for r in rows:
        ws.append(list(r))
    ws.append(["Total", None, 4400, None, None, None, None, 8700, 4700])
    ws["D4"].comment = Comment("Spoke with Quill Ashdown", "Petra Lindqvist")
    ws["E4"].hyperlink = "mailto:qashdown@example.org"
    ws.oddFooter.center.text = "Prepared by Petra Lindqvist"
    wb.properties.creator = "Petra Lindqvist"
    wb.properties.lastModifiedBy = "Petra Lindqvist"
    wb.properties.title = "Thornbury Gardens rent roll"
    buf = io.BytesIO()
    wb.save(buf)
    # Company name in docProps/app.xml, as Excel writes it
    src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as dst:
        for item in src.infolist():
            body = src.read(item.filename)
            if item.filename == "docProps/app.xml":
                body = body.replace(b"</Properties>", b"<Company>Fennick Holdings LLC</Company></Properties>")
            dst.writestr(item, body)
    return out.getvalue()


def all_text(xlsx: bytes) -> str:
    z = zipfile.ZipFile(io.BytesIO(xlsx))
    return "\n".join(z.read(n).decode("utf-8", "replace") for n in z.namelist())


def test_no_personal_detail_survives_anywhere_in_the_file():
    data = fake_rent_roll()
    assert "Quill Ashdown" in all_text(data) and "Fennick Holdings LLC" in all_text(data)  # the fixture really has them
    res = scrub_file(data, "rent-roll.xlsx")
    text = all_text(res.data)
    left = [s for s in SECRETS if s.lower() in text.lower()]
    assert not left, left


def test_numbers_and_statuses_are_untouched():
    data = fake_rent_roll()
    res = scrub_file(data, "rent-roll.xlsx")
    assert res.numbers_ok is True
    before = process(rent_roll=(data, "rr.xlsx")).rent_roll.result.metric
    after = process(rent_roll=(res.data, "rr.xlsx")).rent_roll.result.metric
    # By hand: 5 units, 3 occupied, market 8,700 a month, in-place 1,450 + 1,400 + 1,850 = 4,700.
    for name, want in (("Total units", 5), ("Occupied units", 3), ("Market rent, all units (monthly)", 8700), ("In-place rent, occupied units (monthly)", 4700)):
        assert before(name) == pytest.approx(want) and after(name) == pytest.approx(want), name
    ws = load_workbook(io.BytesIO(res.data))["Rent Roll"]
    assert [ws.cell(row=r, column=4).value for r in range(4, 9)] == ["Resident 001", "Resident 002", "VACANT", "Resident 003", "MODEL"]
    assert ws["A1"].value == STAND_IN_PROPERTY
    assert ws["J4"].value.date() == date(2026, 1, 1) and ws["I6"].value is None and ws["H8"].value == 1900


def test_same_person_gets_the_same_stand_in_across_files():
    stand = StandIns()
    a = scrub_file(fake_rent_roll(), "a.xlsx", stand=stand)
    b = scrub_file(fake_rent_roll(), "b.xlsx", stand=stand)
    wa, wb_ = load_workbook(io.BytesIO(a.data))["Rent Roll"], load_workbook(io.BytesIO(b.data))["Rent Roll"]
    assert wa["D4"].value == wb_["D4"].value == "Resident 001"


def test_csv_with_text_numbers_keeps_its_rows():
    # A CSV row is all text, so a data row with a name in it must not be mistaken for a header row.
    csv = ("Unit,Floorplan,Resident,Status,Market Rent,Rent\n"
           "101,A1,Quill Ashdown,Current,\"1,400.00\",\"1,375.00\"\n"
           "102,A1,Resident Services Office,Admin,\"1,400.00\",\n"
           "103,A1,Marisol Vantreek,Current,\"1,400.00\",\"1,350.00\"\n").encode()
    res = scrub_file(csv, "rr.csv")
    out = res.data.decode()
    assert "Quill Ashdown" not in out and "Marisol Vantreek" not in out
    assert '"1,375.00"' in out and res.numbers_ok is True


def test_header_words_about_the_unit_are_not_personal():
    for h in ("Floorplan Name", "Unit Type Name", "Charge Code Description", "Property Name", "Market Rent", "Lease End"):
        assert personal_kind(h) is None, h
    for h, k in (("Resident", "name"), ("Tenant Name", "name"), ("Resident ID", "id"), ("E-mail", "email"), ("Cell Phone", "phone"), ("Notes", "text")):
        assert personal_kind(h) == k, h


def test_extra_text_and_every_sample_file_keeps_its_numbers():
    res = scrub_file(fake_rent_roll(), "rr.xlsx", extra_names=["Fennick"])
    assert "fennick" not in all_text(res.data).lower()
    for f in [*(ROOT / "samples").glob("*.xlsx"), *(ROOT / "tests/fixtures/pms").glob("*.*"), *(ROOT / "tests/fixtures/edge").glob("*.*")]:
        if f.suffix in (".xlsx", ".csv"):
            assert scrub_file(f.read_bytes(), f.name).numbers_ok is True, f.name


def test_pdf_is_refused_with_a_plain_message():
    with pytest.raises(ValueError, match="export the report to Excel or CSV"):
        scrub_file(b"%PDF-1.4", "rr.pdf")


def test_command_line_writes_a_scrubbed_copy_next_to_the_file(tmp_path):
    f = tmp_path / "rent-roll.xlsx"
    original = fake_rent_roll()
    f.write_bytes(original)
    assert main([str(f), "--property", "Fennick"]) == 0
    out = tmp_path / "rent-roll (scrubbed).xlsx"
    assert out.exists() and "Quill Ashdown" not in all_text(out.read_bytes())
    assert f.read_bytes() == original  # the original is left alone


def test_command_line_out_dir_is_made_and_a_file_name_is_a_plain_error(tmp_path, capsys):
    """QA pass, Dec 16: `oyu-scrub file --out x.xlsx` used to end in a traceback (argparse reads --out as --out-dir)."""
    f = tmp_path / "rent-roll.xlsx"
    f.write_bytes(fake_rent_roll())
    with pytest.raises(SystemExit):
        main([str(f), "--out", str(tmp_path / "copy.xlsx")])
    assert "takes a folder" in capsys.readouterr().err
    assert main([str(f), "--out-dir", str(tmp_path / "new" / "folder")]) == 0
    assert (tmp_path / "new" / "folder" / "rent-roll (scrubbed).xlsx").exists()


def test_web_scrub_returns_the_copy_and_notes_and_hosted_page_leaves_it_out():
    import json

    from fastapi.testclient import TestClient

    from oyu import web

    r = TestClient(web.app).post("/api/scrub", files={"file": ("rent-roll.xlsx", fake_rent_roll())}, data={"names": "Fennick"})
    assert r.status_code == 200
    assert 'filename="rent-roll (scrubbed).xlsx"' in r.headers["content-disposition"]
    info = json.loads(r.headers["x-oyu-scrub"])
    assert info["numbers_ok"] is True and "Quill Ashdown" not in all_text(r.content)
    assert "Quill" not in r.headers["x-oyu-scrub"]  # the notes never echo a name back
    assert "Scrub a file before you share it" in web.render_page()
    assert "Scrub a file" not in web.render_page(scrub=False)  # hosted: the real file shouldn't leave the computer


# ---- shape-only mode (the "worst export" bounty): dollars scaled by one hidden factor, layout kept ----------------

from oyu.scrub import SHAPE_HIGH, SHAPE_LOW, column_kind, new_factor  # noqa: E402


def test_shape_only_scales_every_dollar_and_keeps_counts_and_square_feet():
    data = fake_rent_roll()
    res = scrub_file(data, "rent-roll.xlsx", shape_only=True, factor=0.8)
    assert res.numbers_ok is True
    after = process(rent_roll=(res.data, "rr.xlsx")).rent_roll.result
    # By hand from the fixture: 5 units, 3 occupied, 4,400 sq ft; market 8,700 x 0.8 = 6,960; in-place 4,700 x 0.8 = 3,760.
    for name, want in (("Total units", 5), ("Occupied units", 3), ("Total rentable sq ft", 4400),
                       ("Market rent, all units (monthly)", 6960), ("In-place rent, occupied units (monthly)", 3760)):
        assert after.metric(name) == pytest.approx(want), name
    assert not [f for f in after.flags if f.severity == "error"]  # the scaled total row (8,700 -> 6,960) still ties
    ws = load_workbook(io.BytesIO(res.data))["Rent Roll"]
    assert [ws.cell(row=r, column=1).value for r in range(4, 9)] == ["U001", "U002", "U003", "U004", "U005"]
    assert ws["C4"].value == 700 and ws["H8"].value == 1520 and ws["H9"].value == 6960 and ws["C9"].value == 4400
    assert ws["J4"].value.date() == date(2026, 1, 1)  # dates untouched
    text = all_text(res.data)
    assert not [s for s in SECRETS if s.lower() in text.lower()]  # everything the normal scrub removes is gone too


def test_shape_only_t12_noi_moves_by_the_factor_and_still_ties():
    data = (ROOT / "samples/larkspur-flats-t12.xlsx").read_bytes()
    res = scrub_file(data, "larkspur-flats-t12.xlsx", shape_only=True, factor=1.25)
    assert res.numbers_ok is True
    t = process(t12=(res.data, "t12.xlsx")).t12.result
    # samples/expected.json: NOI 487,916.18 and expense ratio 477,451.02 / 965,367.20. NOI x 1.25 = 609,895.23.
    assert t.metric("NOI (T-12)") == pytest.approx(609_895.23, abs=0.05)
    assert t.metric("Expense ratio (T-12)") == pytest.approx(477_451.02 / 965_367.20, abs=1e-6)
    assert any("NOI ties" in f.message for f in t.flags)


def test_shape_only_text_numbers_keep_their_look_and_codes_stay():
    csv = ("Unit,Floorplan,Status,Market Rent,Rent,Charge Code\n"
           "101,A1,Current,\"1,400.00\",\"1,375.00\",4000\n"
           "102,A1,Current,\"$1,400.00\",(25.00),4010\n").encode()
    out = scrub_file(csv, "rr.csv", shape_only=True, factor=0.8).data.decode()
    # 1,400 x 0.8 = 1,120; 1,375 x 0.8 = 1,100; (25) x 0.8 = (20)
    assert '"1,120.00","1,100.00",4000' in out and '"$1,120.00",(20.00),4010' in out
    assert out.splitlines()[1].startswith("U001,A1,Current")


def test_shape_only_leaves_recap_counts_alone():
    data = (ROOT / "tests/fixtures/pms/yardi-rent-roll.xlsx").read_bytes()
    res = scrub_file(data, "yardi-rent-roll.xlsx", shape_only=True, factor=0.77)
    rows = list(load_workbook(io.BytesIO(res.data)).active.iter_rows(values_only=True))
    occ = next(r for r in rows if r[0] == "Occupied Units")
    # tests/fixtures/pms/expected.json: 19 occupied units. A count in the recap block is not money.
    assert 19 in occ and res.numbers_ok is True


def test_shape_only_every_sample_file_passes_with_a_random_hidden_factor():
    files = [*(ROOT / "samples").glob("*.*"), *(ROOT / "tests/fixtures/pms").glob("*.*"),
             *(ROOT / "tests/fixtures/edge").glob("*.*"), *(ROOT / "tests/fixtures/subsidy").glob("*.*")]
    for f in files:
        if f.suffix in (".xlsx", ".csv"):
            res = scrub_file(f.read_bytes(), f.name, shape_only=True)
            assert res.numbers_ok is True, f.name
            assert not any("factor" in n and any(ch.isdigit() for ch in n.split("factor")[1][:6]) for n in res.notes)


def test_hidden_factor_is_never_close_to_one():
    for _ in range(500):
        f = new_factor()
        assert SHAPE_LOW[0] <= f <= SHAPE_LOW[1] or SHAPE_HIGH[0] <= f <= SHAPE_HIGH[1]


def test_column_kinds():
    for h, k in (("Market Rent", "money"), ("Rent / SF", "money"), ("Amount", "money"), ("12 Mo Total", "money"),
                 ("Nov 2025", "money"), ("", "money"), ("Sq Ft", "keep"), ("Unit Type", "keep"), ("Beds", "keep"),
                 ("Total SqFt", "keep"), ("Charge Code", "id"), ("GL Account", "id"), ("Unit", "unit"), ("Apt #", "unit")):
        assert column_kind(h) == k, h


def test_command_line_shape_only(tmp_path, capsys):
    f = tmp_path / "rent-roll.xlsx"
    f.write_bytes(fake_rent_roll())
    assert main([str(f), "--shape-only"]) == 0
    out = load_workbook(tmp_path / "rent-roll (scrubbed).xlsx")["Rent Roll"]
    assert out["A4"].value == "U001" and out["H8"].value != 1900
    assert "Shape-only" in capsys.readouterr().out


def test_shape_only_check_catches_a_misread_column(monkeypatch):
    # If square feet were taken for money, the check must refuse the file rather than pass it.
    from oyu import scrub

    monkeypatch.setattr(scrub, "column_kind", lambda h: "unit" if _unit(h) else "money")
    res = scrub_file(fake_rent_roll(), "rr.xlsx", shape_only=True, factor=0.8)
    assert res.numbers_ok is False and any("NUMBERS CHECK FAILED" in n for n in res.notes)


def _unit(h: str) -> bool:
    return h.strip().lower() == "unit"


def test_web_scrub_shape_only():
    import json

    from fastapi.testclient import TestClient

    from oyu import web

    r = TestClient(web.app).post("/api/scrub", files={"file": ("rent-roll.xlsx", fake_rent_roll())}, data={"shape_only": "1"})
    assert r.status_code == 200 and json.loads(r.headers["x-oyu-scrub"])["numbers_ok"] is True
    ws = load_workbook(io.BytesIO(r.content))["Rent Roll"]
    assert ws["A4"].value == "U001" and ws["H8"].value != 1900 and ws["C4"].value == 700
    assert 'id="scrub-shape"' in web.render_page()
