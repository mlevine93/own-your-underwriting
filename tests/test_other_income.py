"""Other income by type: label rules (coa.other_income_type), the type column on the T-12 (mapped) tab, and the
"Other income by type" table on the Operating Statement, with utility recovery.

Expected values are worked out from the Larkspur sample's own line amounts (scripts/make_samples.py) and
expected.json, never by reading the parser's output.
"""

from __future__ import annotations

import importlib.util
import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.coa import other_income_type
from oyu.pipeline import process, to_workbook

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
EXPECTED = json.loads((ROOT / "samples" / "expected.json").read_text())
_spec = importlib.util.spec_from_file_location("make_samples", ROOT / "scripts" / "make_samples.py")
MS = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(MS)


def larkspur():
    s = ROOT / "samples"
    return process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


def year(label: str) -> float:
    base = next(v for _, name, v in MS.INCOME if name == label)
    return sum(MS.month_value(base, i) for i in range(12))


@pytest.mark.parametrize("label,key", [
    ("Utility Reimbursement (RUBS)", "utility_reimb"), ("Water/Sewer Reimb", "utility_reimb"), ("RUBS Income", "utility_reimb"),
    ("Parking Income", "parking"), ("Garage Rent", "parking"), ("Pet Rent", "pet"), ("Pet Fees", "pet"),
    ("Storage Units", "storage"), ("Cable Income", "tech"), ("Internet Package", "tech"), ("Laundry Income", "laundry"),
    ("Late Fees", "fees"), ("Application Fees", "fees"), ("Admin Fee", "fees"), ("Lease Termination", "fees"),
    ("Miscellaneous Income", "other"), ("Carpet Cleaning Charge", "other"),
])
def test_label_rules(label, key):
    assert other_income_type(label) == key


def _table(ws):
    top = next(r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == "Other income by type")
    return {ws.cell(row=r, column=1).value: r for r in range(top + 2, top + 14)}


def test_other_income_by_type_from_the_sample():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    ws = wb["Operating Statement"]
    at = _table(ws)
    rubs, late, pet, parking = (year(x) for x in ("Utility Reimbursement (RUBS)", "Late Fees", "Pet Rent", "Parking Income"))
    total = EXPECTED["t12"]["categories"]["other_income"]
    assert rubs + late + pet + parking == pytest.approx(total)
    units = EXPECTED["rent_roll"]["total_units"]
    for name, v in (("Utility reimbursement (RUBS)", rubs), ("Parking and garage", parking), ("Pet rent and fees", pet),
                    ("Fees (late, application, admin, termination)", late)):
        assert ws.cell(row=at[name], column=4).value == pytest.approx(v), name
        assert ws.cell(row=at[name], column=7).value == pytest.approx(v / units / 12), name
        assert ws.cell(row=at[name], column=8).value == pytest.approx(v / total), name
    assert ws.cell(row=at["Storage"], column=4).value == 0
    assert ws.cell(row=at["Total other income"], column=4).value == pytest.approx(total)
    assert ws.cell(row=at["No type set (retype on the T-12 (mapped) tab)"], column=4).value == pytest.approx(0)
    rec = ws.cell(row=at["Utility recovery (RUBS / utilities expense)"], column=4).value
    assert rec == pytest.approx(rubs / EXPECTED["t12"]["categories"]["utilities"])
    mapped = wb["T-12 (mapped)"]
    col = [c.column for c in mapped[1] if c.value == "Other income type"][0]
    types = {mapped.cell(row=r, column=1).value: mapped.cell(row=r, column=col).value for r in range(2, mapped.max_row + 1)}
    assert types["Pet Rent"] == "Pet rent and fees" and types["Payroll"] is None


@needs_lo
def test_retyping_a_line_moves_it():
    """Retype Late Fees as Other on the mapped tab: the table follows; clear Pet Rent's type: it shows as not typed."""
    wb = load_workbook(io.BytesIO(to_workbook(larkspur(), cached_values=False)))
    mapped = wb["T-12 (mapped)"]
    col = [c.column for c in mapped[1] if c.value == "Other income type"][0]
    for r in range(2, mapped.max_row + 1):
        if mapped.cell(row=r, column=1).value == "Late Fees":
            mapped.cell(row=r, column=col, value="Other / not typed by label")
        if mapped.cell(row=r, column=1).value == "Pet Rent":
            mapped.cell(row=r, column=col).value = None
    buf = io.BytesIO()
    wb.save(buf)
    ws = recalculated(buf.getvalue())["Operating Statement"]
    at = _table(ws)
    assert ws.cell(row=at["Other / not typed by label"], column=4).value == pytest.approx(year("Late Fees"))
    assert ws.cell(row=at["Fees (late, application, admin, termination)"], column=4).value == pytest.approx(0)
    assert ws.cell(row=at["No type set (retype on the T-12 (mapped) tab)"], column=4).value == pytest.approx(year("Pet Rent"))
    assert ws.cell(row=at["Total other income"], column=4).value == pytest.approx(EXPECTED["t12"]["categories"]["other_income"])
