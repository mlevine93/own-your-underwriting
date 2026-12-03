"""The standard chart of accounts and the keyword rules that map T-12 line items onto it.

Edit this file to change how line items are categorized. Rules are checked top to
bottom inside each group; the first match wins. Matching is on the lowercased label
with punctuation turned into spaces.
"""

from __future__ import annotations

import re

# (key, display name, group)
CATEGORIES: list[tuple[str, str, str]] = [
    ("gpr", "Gross potential rent", "income"),
    ("loss_to_lease", "Loss-to-lease", "income"),
    ("vacancy", "Vacancy loss", "income"),
    ("concessions", "Concessions", "income"),
    ("bad_debt", "Bad debt", "income"),
    ("non_revenue_units", "Non-revenue units", "income"),
    ("other_income", "Other income", "income"),
    ("unmapped_income", "Unmapped income (see Flags)", "income"),
    ("payroll", "Payroll", "expense"),
    ("repairs", "Repairs & maintenance", "expense"),
    ("turnover", "Turnover / make-ready", "expense"),
    ("contract_services", "Contract services", "expense"),
    ("utilities", "Utilities", "expense"),
    ("marketing", "Marketing", "expense"),
    ("general_admin", "General & administrative", "expense"),
    ("management_fee", "Management fee", "expense"),
    ("taxes", "Real estate taxes", "expense"),
    ("insurance", "Insurance", "expense"),
    ("unmapped_expense", "Unmapped expense (see Flags)", "expense"),
    ("below_line", "Below NOI (capex, reserves, debt, non-operating)", "below_line"),
]
CATEGORY_NAMES = {k: n for k, n, _ in CATEGORIES}
CATEGORY_GROUP = {k: g for k, _, g in CATEGORIES}
DEDUCTIONS = {"loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units"}

# Checked first, in any section: these never belong in NOI.
BELOW_LINE = [
    "capital", "capex", "cap ex", "replacement reserve", "reserves", "reserve",
    "debt service", "mortgage", "interest expense", "loan interest", "principal",
    "depreciation", "amortization", "partnership", "asset management", "distribution",
    "income tax", "refinanc", "acquisition", "owner expense", "non operating", "nonoperating",
]

INCOME_RULES: list[tuple[str, list[str]]] = [
    ("loss_to_lease", ["loss to lease", "gain loss to lease", "gain to lease", "ltl"]),
    ("vacancy", ["vacancy", "vacant loss", "physical vacancy", "economic vacancy"]),
    ("concessions", ["concession", "free rent", "rent discount", "move in special", "specials"]),
    ("bad_debt", ["bad debt", "write off", "writeoff", "collection loss", "uncollect", "delinquen"]),
    ("non_revenue_units", ["model unit", "employee unit", "down unit", "admin unit", "non revenue", "courtesy"]),
    ("gpr", [
        "gross potential", "potential rent", "gpr", "market rent", "scheduled rent", "rental income",
        "rent income", "apartment rent", "residential rent", "base rent", "gross rent", "rents",
    ]),
    ("other_income", [
        "utility reimb", "rubs", "water reimb", "reimbursement", "late", "pet", "parking", "garage",
        "laundry", "application", "admin fee", "administrative fee", "storage", "cable", "internet",
        "misc", "other income", "fee", "forfeit", "termination", "damage", "valet", "amenity", "income",
    ]),
]

EXPENSE_RULES: list[tuple[str, list[str]]] = [
    ("management_fee", ["management fee", "mgmt fee", "property management", "management"]),
    ("payroll", [
        "payroll", "salar", "wage", "benefit", "bonus", "employee", "personnel", "401k",
        "workers comp", "staff", "health ins", "manager",
    ]),
    ("taxes", ["real estate tax", "property tax", "re tax", "taxes", "tax"]),
    ("insurance", ["insurance"]),
    ("turnover", ["turnover", "turn", "make ready", "carpet clean", "painting", "paint", "unit prep", "cleaning"]),
    ("repairs", ["repair", "maintenance", "r m", "plumbing", "hvac", "appliance", "keys", "locks"]),
    ("contract_services", [
        "landscap", "pest", "contract", "snow", "pool", "security", "elevator", "janitorial",
        "fire", "alarm", "grounds",
    ]),
    ("utilities", ["electric", "gas", "water", "sewer", "trash", "refuse", "garbage", "utilit", "power", "energy"]),
    ("marketing", ["marketing", "advertis", "promotion", "leasing commission", "locator", "resident event", "resident relations", "ils"]),
    ("general_admin", [
        "admin", "office", "legal", "accounting", "audit", "professional", "telephone", "phone",
        "software", "bank", "dues", "subscription", "license", "postage", "g a", "general",
        "travel", "training", "computer", "permit", "credit check", "screening", "supplies",
    ]),
]


def normalize_label(label: str) -> str:
    s = label.lower().replace("&", " ").replace("/", " ")
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _hits(label: str, patterns: list[str]) -> bool:
    """Long patterns match anywhere; short ones (4 chars or fewer) must start a word,
    so 'pet' matches 'pet rent' but not 'carpet'."""
    for p in patterns:
        if len(p) > 4:
            if p in label:
                return True
        elif re.search(rf"(?<![a-z0-9]){re.escape(p)}", label):
            return True
    return False


def _first(label: str, rules: list[tuple[str, list[str]]]) -> str | None:
    for key, patterns in rules:
        if _hits(label, patterns):
            return key
    return None


def classify(label: str, section: str | None) -> tuple[str | None, str]:
    """Return (category key or None, reason). section is 'income', 'expense', 'below_line' or None."""
    n = normalize_label(label)
    if _hits(n, BELOW_LINE) or section == "below_line":
        return "below_line", "below-NOI keyword" if _hits(n, BELOW_LINE) else "in a below-NOI section"
    if section == "income":
        key = _first(n, INCOME_RULES)
        return (key, "income rule") if key else ("unmapped_income", "no income rule matched")
    if section == "expense":
        key = _first(n, EXPENSE_RULES)
        return (key, "expense rule") if key else ("unmapped_expense", "no expense rule matched")
    inc = _first(n, INCOME_RULES)
    exp = _first(n, EXPENSE_RULES)
    if inc and not exp:
        return inc, "income rule (no section header)"
    if exp and not inc:
        return exp, "expense rule (no section header)"
    return None, "ambiguous without a section header" if inc and exp else "no rule matched"
