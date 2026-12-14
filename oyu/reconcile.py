"""Rent roll vs T-12 reconciliation.

A rent roll is a snapshot on one day; a T-12 is twelve months of history. They should tell a
consistent story. Each check compares a rent roll number with the matching T-12 number, states
both sources, and flags when they're further apart than the tolerance. A failed check is a
warning: rents move and units turn during a year, so a gap needs a human look, not an automatic
fix. A gap more than recon_big_gap_multiple times the tolerance is an error: that size usually means
the two files don't describe the same property, units or period, and the numbers built on them
shouldn't be trusted until someone looks.
"""

from __future__ import annotations

from dataclasses import dataclass

from .model import Flag
from .rentroll import RentRoll
from .t12 import T12

from .thresholds import current

# Tolerances live in oyu/thresholds.py (recon_* keys), each with its basis, and can be changed with a
# thresholds file. Percent checks are in percentage points of gross potential rent.


@dataclass
class Check:
    name: str
    rent_roll: float | None
    t12: float | None
    difference: float | None
    tolerance: str
    result: str  # "ok", "close" (passes, but near the line), "check", or "n/a"
    basis: str
    is_pct: bool = False


def _last_month(t: T12, cats: set[str]) -> tuple[float, int]:
    its = [i for i in t.items if i.category in cats]
    return sum(i.months[-1] for i in its), len(its)


def _annual(t: T12, cats: set[str]) -> tuple[float, int]:
    """The year's total: the T-12, or a short statement's months x 12/n."""
    its = [i for i in t.items if i.category in cats]
    return sum(i.total for i in its) * t.factor, len(its)


def reconcile(rr: RentRoll, t: T12) -> tuple[list[Check], list[Flag]]:
    th = current()
    GPR_TOLERANCE = th["recon_gpr_tolerance"]
    VACANCY_TOLERANCE_PTS = th["recon_vacancy_tolerance_pts"]
    NON_REVENUE_TOLERANCE_PTS = th["recon_non_revenue_tolerance_pts"]
    NET_RENT_TOLERANCE = th["recon_net_rent_tolerance"]
    BIG_GAP_MULTIPLE = th["recon_big_gap_multiple"]
    CLOSE_SHARE = th["recon_close_share"]
    checks: list[Check] = []
    flags: list[Flag] = []
    units = rr.units
    mkt = [u.market_rent for u in units if u.market_rent is not None]
    last = t.month_labels[-1]

    def add(c: Check, message: str) -> None:
        tol = {"Gross": GPR_TOLERANCE, "Vacancy": VACANCY_TOLERANCE_PTS, "Non-revenue": NON_REVENUE_TOLERANCE_PTS, "Net rental": NET_RENT_TOLERANCE}
        t = next((v for k, v in tol.items() if c.name.startswith(k)), None)
        if c.result == "ok" and c.difference is not None:
            if t is not None and round(abs(c.difference), 6) > CLOSE_SHARE * t:
                c.result = "close"
        checks.append(c)
        if c.result == "check":
            if t is not None and c.difference is not None and round(abs(c.difference), 6) > BIG_GAP_MULTIPLE * t:
                gap = f"{abs(c.difference):.1%}" + (" points" if c.is_pct else "")
                flags.append(Flag("error", "t12", f"{message} The gap ({gap}) is more than {BIG_GAP_MULTIPLE:g}x the tolerance. That usually means the "
                                  "rent roll and T-12 aren't the same property, the same units or the same period (or a big lease-up or "
                                  "renovation happened). Check that before relying on numbers that use both."))
            else:
                flags.append(Flag("warning", "t12", message))

    if not mkt:
        checks.append(Check("Rent roll has market rents", None, None, None, "", "n/a", "No market rent column on the rent roll, so the reconciliation can't run."))
        return checks, flags
    mkt_month = sum(mkt)

    # 1) GPR: T-12 annual and last month vs rent roll market rent
    gpr_year, n_gpr = _annual(t, {"gpr"})
    gpr_last, _ = _last_month(t, {"gpr"})
    if n_gpr:
        diff = (gpr_year - mkt_month * 12) / (mkt_month * 12)
        months = "12 months" if not t.partial else f"{t.n_months} months x 12/{t.n_months}"
        add(Check(f"Gross potential rent: {t.annual} vs rent roll market rent x 12", mkt_month * 12, gpr_year, diff, f"within {GPR_TOLERANCE * 100:g}%",
                  "ok" if round(abs(diff), 6) <= GPR_TOLERANCE else "check",
                  f"Rent roll: sum of market rent over {len(mkt)} units x 12. T-12: sum of {n_gpr} GPR line(s), {months}."),
            f"{t.annual} gross potential rent ({gpr_year:,.0f}) is {diff:+.1%} off the rent roll's market rent x 12 ({mkt_month * 12:,.0f}). Normal if rents moved during the year; check if large.")
        diff = (gpr_last - mkt_month) / mkt_month
        add(Check(f"Gross potential rent: {last} vs rent roll market rent (monthly)", mkt_month, gpr_last, diff, f"within {GPR_TOLERANCE * 100:g}%",
                  "ok" if round(abs(diff), 6) <= GPR_TOLERANCE else "check",
                  f"Rent roll: sum of market rent over {len(mkt)} units. T-12: GPR line(s) in the last month ({last})."),
            f"GPR in {last} ({gpr_last:,.0f}) is {diff:+.1%} off the rent roll's monthly market rent ({mkt_month:,.0f}). The latest month should be close to the rent roll; check the as-of dates match.")
    else:
        checks.append(Check("Gross potential rent", mkt_month * 12, None, None, "", "n/a", "No T-12 line mapped to gross potential rent."))
        return checks, flags

    # 2) Vacancy: rent roll vacant units' market rent vs T-12 vacancy loss in the last month, both as % of GPR
    vac_mkt = sum(u.market_rent or 0 for u in units if u.status == "vacant")
    vac_last, n_vac = _last_month(t, {"vacancy"})
    rr_pct = vac_mkt / mkt_month
    if n_vac and gpr_last:
        t_pct = -vac_last / gpr_last
        diff = t_pct - rr_pct
        add(Check(f"Vacancy: {last} vacancy loss vs rent roll vacant units (% of GPR)", rr_pct, t_pct, diff, f"within {VACANCY_TOLERANCE_PTS * 100:g} pts",
                  "ok" if round(abs(diff), 6) <= VACANCY_TOLERANCE_PTS else "check",
                  f"Rent roll: market rent of {sum(u.status == 'vacant' for u in units)} vacant units / total market rent. T-12: vacancy loss in {last} / GPR in {last}.", is_pct=True),
            f"Vacancy loss in {last} is {t_pct:.1%} of GPR, but vacant units on the rent roll are {rr_pct:.1%} of market rent ({diff * 100:+.1f} pts). Check move-ins/move-outs since month end, or vacancy booked elsewhere.")
    else:
        checks.append(Check("Vacancy (% of GPR)", rr_pct, None, None, "", "n/a", "No T-12 line mapped to vacancy loss.", is_pct=True))

    # 3) Non-revenue units: rent roll model/down/admin units vs T-12 non-revenue line
    nr_mkt = sum(u.market_rent or 0 for u in units if u.status == "non_revenue")
    nr_last, n_nr = _last_month(t, {"non_revenue_units"})
    rr_pct = nr_mkt / mkt_month
    if n_nr or nr_mkt:
        t_pct = -nr_last / gpr_last if gpr_last else None
        diff = (t_pct - rr_pct) if t_pct is not None else None
        ok = diff is not None and round(abs(diff), 6) <= NON_REVENUE_TOLERANCE_PTS
        add(Check(f"Non-revenue units: {last} vs rent roll (% of GPR)", rr_pct, t_pct, diff, f"within {NON_REVENUE_TOLERANCE_PTS * 100:g} pts",
                  "ok" if ok else "check",
                  f"Rent roll: market rent of {sum(u.status == 'non_revenue' for u in units)} model/down/admin units / total market rent. T-12: non-revenue line(s) in {last} / GPR in {last}.", is_pct=True),
            f"Non-revenue units are {rr_pct:.1%} of market rent on the rent roll but {t_pct or 0:.1%} of GPR in the T-12's {last}. Check whether model or down units are booked as vacancy instead.")

    # 4) Net rent: what the rent roll says occupied units pay vs the T-12's last month of rent after losses.
    #    A T-12 running above the rent roll is the classic sign the income can't be underwritten off the T-12 alone.
    paid = [u for u in units if u.status == "occupied" and u.rent]
    nri_cats = {"gpr", "loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units"}
    nri_last, _ = _last_month(t, nri_cats)
    if paid:
        ip = sum(u.rent for u in paid)
        diff = (nri_last - ip) / ip
        add(Check(f"Net rental income: {last} vs rent roll in-place rent (monthly)", ip, nri_last, diff, f"within {NET_RENT_TOLERANCE * 100:g}%",
                  "ok" if round(abs(diff), 6) <= NET_RENT_TOLERANCE else "check",
                  f"Rent roll: in-place rent of {len(paid)} occupied units. T-12: GPR less loss-to-lease, vacancy, concessions, bad debt and non-revenue units in {last}."),
            f"Net rental income in {last} ({nri_last:,.0f}) is {diff:+.1%} off the rent roll's in-place rent ({ip:,.0f}). "
            + ("The T-12 is running above what today's leases pay: check for rents that rolled down, move-outs since month end, or income booked to the wrong month." if diff > 0
               else "The T-12 is collecting less than the leases say: check delinquency, concessions and bad debt."))
    return checks, flags
