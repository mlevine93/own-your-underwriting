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
