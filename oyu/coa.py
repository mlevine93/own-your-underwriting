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
    ("one_time", "One-time / non-recurring (left out of NOI)", "one_time"),
    ("below_line", "Below NOI (capex, reserves, debt, non-operating)", "below_line"),
]
CATEGORY_NAMES = {k: n for k, n, _ in CATEGORIES}
CATEGORY_GROUP = {k: g for k, _, g in CATEGORIES}
DEDUCTIONS = {"loss_to_lease", "vacancy", "concessions", "bad_debt", "non_revenue_units"}

# Checked first, in any section: these never belong in NOI.
BELOW_LINE = [
    "capital", "capex", "cap ex", "replacement reserve", "reserves", "reserve",
    "debt service", "mortgage", "interest expense", "loan interest", "loan payment", "loan fee", "principal",
    "depreciation", "amortization", "partnership", "asset management", "distribution",
    "income tax", "refinanc", "acquisition", "owner expense", "non operating", "nonoperating",
]

INCOME_RULES: list[tuple[str, list[str]]] = [
    ("loss_to_lease", ["loss to lease", "gain loss to lease", "gain to lease", "ltl"]),
    ("vacancy", ["vacancy", "vacant loss", "physical vacancy", "economic vacancy"]),
    ("concessions", ["concession", "free rent", "rent discount", "move in special", "specials"]),
    ("bad_debt", ["bad debt", "write off", "writeoff", "collection loss", "uncollect", "delinquen"]),
    ("non_revenue_units", ["model unit", "model office", "office unit", "employee unit", "down unit", "admin unit", "non revenue", "courtesy"]),
    ("gpr", [
        "gross potential", "potential rent", "gpr", "market rent", "scheduled rent", "rental income", "rental revenue",
        "tenant rent", "housing assistance", "hap income", "hap rent", "hap payment", "section 8 rent",
        "rent income", "apartment rent", "residential rent", "base rent", "gross rent", "rents",
    ]),
    ("other_income", [
        "utility reimb", "rubs", "water reimb", "reimbursement", "late", "pet", "parking", "garage",
        "laundry", "application", "admin fee", "administrative fee", "storage", "cable", "internet",
        "misc", "other income", "fee", "forfeit", "termination", "damage", "valet", "amenity", "washer", "dryer", "income",
    ]),
]

# Other income broken out by type, for the Operating Statement's "Other income by type" table. Read from the line's
# label only, first match wins; a line that matches none is "other". The type is a column on the T-12 (mapped) tab,
# so an analyst can retype a line there and the table follows.
OTHER_INCOME_TYPES: list[tuple[str, str, list[str]]] = [
    ("utility_reimb", "Utility reimbursement (RUBS)", ["utility reimb", "utilities reimb", "rubs", "water reimb", "sewer reimb", "trash reimb",
                                                       "electric reimb", "gas reimb", "utility recovery", "utility income", "reimbursement"]),
    ("parking", "Parking and garage", ["parking", "garage", "carport", "covered space"]),
    ("pet", "Pet rent and fees", ["pet"]),
    ("storage", "Storage", ["storage"]),
    ("tech", "Cable, internet, technology", ["cable", "internet", "wifi", "technology", "tech package"]),
    ("laundry", "Laundry and vending", ["laundry", "vending", "washer", "dryer"]),
    ("fees", "Fees (late, application, admin, termination)", ["late", "application", "admin fee", "administrative fee", "fee", "forfeit",
                                                            "termination", "damage", "nsf", "lease break", "month to month", "mtm"]),
]
OTHER_TYPE_NAMES = {k: n for k, n, _ in OTHER_INCOME_TYPES} | {"other": "Other / not typed by label"}


def other_income_type(label: str) -> str:
    """The other-income type key for a line's label ("other" when no rule matches)."""
    n = normalize_label(label)
    for key, _, patterns in OTHER_INCOME_TYPES:
        if _hits(n, patterns):
            return key
    return "other"


EXPENSE_RULES: list[tuple[str, list[str]]] = [
    # Payroll first, so "Property Management Salaries" is payroll and not the management fee.
    ("payroll", [
        "payroll", "salar", "wage", "benefit", "bonus", "employee", "personnel", "401k",
        "workers comp", "staff", "health ins", "manager",
    ]),
    ("management_fee", ["management fee", "mgmt fee", "property management", "management"]),
    ("taxes", ["real estate tax", "property tax", "re tax", "taxes", "tax"]),
    ("insurance", ["insurance"]),
    ("turnover", ["turnover", "turn", "make ready", "carpet clean", "painting", "paint", "unit prep", "cleaning"]),
    ("repairs", ["repair", "maintenance", "r m", "plumbing", "hvac", "appliance", "keys", "locks", "water heater", "replace"]),
    ("contract_services", [
        "landscap", "pest", "contract", "snow", "pool", "security service", "security patrol", "security guard",
        "security system", "security monitor", "courtesy patrol", "patrol", "elevator", "janitorial",
        "fire", "alarm", "grounds", "common area",
    ]),
    ("utilities", ["electric", "gas", "water", "sewer", "trash", "refuse", "garbage", "utilit", "power", "energy",
                   "bulk internet", "bulk cable", "internet service", "cable service", "cable tv"]),
    ("marketing", ["marketing", "advertis", "promotion", "leasing commission", "locator", "resident event", "resident relations", "resident retention",
                   "retention", "listing service", "ils"]),
    ("general_admin", [
        "admin", "office", "legal", "accounting", "audit", "professional", "telephone", "phone",
        "software", "bank", "dues", "subscription", "license", "postage", "g a", "general",
        "travel", "training", "computer", "permit", "credit check", "screening", "supplies",
        "sales tax", "franchise tax", "use tax", "excise tax", "vehicle", "mileage",
    ]),
]

# A rule's keyword can be a false friend: "tax" in "Sales Tax", "gas" in "Vehicle Gas". When a label
# also holds one of these words, that rule is skipped and the next one is tried.
EXCLUDE: dict[str, list[str]] = {
    "taxes": ["sales tax", "franchise tax", "use tax", "excise tax"],
    "utilities": ["vehicle", "mileage", "gasoline"],
    "turnover": ["common area", "janitorial"],
    "contract_services": ["electric", "water", "sewer"],  # "Electric - Common Area" is a utility, not a contract
}
# Words that look like a below-NOI keyword but aren't: "Reserved Parking" is income, not a reserve.
NOT_BELOW_LINE = re.compile(r"\breserved\b")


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
        if _hits(label, patterns) and not _hits(label, EXCLUDE.get(key, [])):
            return key
    return None


def _below(label: str, patterns: list[str]) -> bool:
    return _hits(NOT_BELOW_LINE.sub(" ", label), patterns)


def classify(label: str, section: str | None) -> tuple[str | None, str]:
    """Return (category key or None, reason). section is 'income', 'expense', 'below_line' or None."""
    n = normalize_label(label)
    if _below(n, BELOW_LINE) or section == "below_line":
        return "below_line", "below-NOI keyword" if _below(n, BELOW_LINE) else "in a below-NOI section"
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


# ---------------------------------------------------------------- editable mapping file
#
# A mapping file is a CSV you can open in Excel. One row per rule, checked top to bottom:
#
#   type,match,category
#   line,Utility Reimbursement,other_income     <- this exact line item always goes here
#   account,5110-0000,turnover                  <- this account code always goes here
#   keyword,rubs,other_income                   <- keyword rule (like the lists above)
#   below_line,capex,below_line                 <- keyword that always means below NOI
#
# 'line' and 'account' rows win over everything. If the file has any 'keyword' or
# 'below_line' rows, they replace the built-in keyword lists (so you can delete or
# reorder rules); if it has none, the built-in lists are kept.

import csv
import io
from dataclasses import dataclass, field, replace

MAPPING_HEADER = ["type", "match", "category"]
_TYPES = ("line", "account", "keyword", "below_line")
# A line name that means one thing under income and another under expenses ("Utilities").
_SECTION_TYPES = {"income_line": "income", "expense_line": "expense"}
# Rent roll words: what a status, a charge code or a column header means. "none" = a column we don't use.
UNIT_STATUSES = ("occupied", "vacant", "non_revenue")
CHARGE_KINDS = ("rent", "subsidy", "concession", "other")
HEADER_FIELDS = ("unit", "building", "floorplan", "sqft", "market_rent", "rent", "status", "tenant", "lease_start", "lease_end", "balance",
                 "concession", "beds", "baths", "prior_rent", "move_in", "lease_type", "finish", "charge_code", "charge_amount", "subsidy", "none")
WORD_TYPES = {"status": UNIT_STATUSES, "charge": CHARGE_KINDS, "header": HEADER_FIELDS}


@dataclass
class Mapping:
    lines: dict[str, str] = field(default_factory=dict)  # normalized label -> category
    accounts: dict[str, str] = field(default_factory=dict)  # account code -> category
    income_rules: list[tuple[str, list[str]]] = field(default_factory=lambda: [(k, list(p)) for k, p in INCOME_RULES])
    expense_rules: list[tuple[str, list[str]]] = field(default_factory=lambda: [(k, list(p)) for k, p in EXPENSE_RULES])
    below_line: list[str] = field(default_factory=lambda: list(BELOW_LINE))
    source: str = "built-in rules"
    section_lines: dict[tuple[str, str], str] = field(default_factory=dict)  # (section, normalized label) -> category
    words: dict[str, dict[str, str]] = field(default_factory=lambda: {t: {} for t in WORD_TYPES})  # type -> normalized word -> meaning
    reasons: dict[tuple[str, str], str] = field(default_factory=dict)  # why a section line is there, when a file didn't say it

    def classify(self, label: str, section: str | None, account: str = "") -> tuple[str | None, str]:
        n = normalize_label(label)
        if n in self.lines:
            return self.lines[n], f"your mapping ({self.source}): this line item"
        if (section, n) in self.section_lines:
            return self.section_lines[section, n], self.reasons.get((section, n), f"your mapping ({self.source}): this line item")
        a = account.strip()
        if a and a in self.accounts:
            return self.accounts[a], f"your mapping ({self.source}): account {a}"
        if _below(n, self.below_line) or section == "below_line":
            return "below_line", "below-NOI keyword" if _below(n, self.below_line) else "in a below-NOI section"
        if section == "income":
            key = _first(n, self.income_rules)
            return (key, "income rule") if key else ("unmapped_income", "no income rule matched")
        if section == "expense":
            key = _first(n, self.expense_rules)
            return (key, "expense rule") if key else ("unmapped_expense", "no expense rule matched")
        inc = _first(n, self.income_rules)
        exp = _first(n, self.expense_rules)
        if inc and not exp:
            return inc, "income rule (no section header)"
        if exp and not inc:
            return exp, "expense rule (no section header)"
        return None, "ambiguous without a section header" if inc and exp else "no rule matched"

    def copy(self) -> "Mapping":
        return replace(self, lines=dict(self.lines), accounts=dict(self.accounts), section_lines=dict(self.section_lines),
                       words={t: dict(w) for t, w in self.words.items()}, reasons=dict(self.reasons))

    def with_lines(self, overrides: dict[str, str]) -> "Mapping":
        """A copy with extra line-item overrides (from the review screen)."""
        for cat in overrides.values():
            if cat not in CATEGORY_NAMES:
                raise ValueError(f"Unknown category '{cat}'.")
        m = self.copy()
        m.lines.update({normalize_label(k): v for k, v in overrides.items()})
        return m

    def to_csv(self) -> str:
        buf = io.StringIO()
        w = csv.writer(buf)
        w.writerow(MAPPING_HEADER)
        for label, cat in self.lines.items():
            w.writerow(["line", label, cat])
        for (section, label), cat in self.section_lines.items():
            w.writerow([f"{section}_line", label, cat])
        for typ, known in self.words.items():
            for word, meaning in known.items():
                w.writerow([typ, word, meaning])
        for acct, cat in self.accounts.items():
            w.writerow(["account", acct, cat])
        for kw in self.below_line:
            w.writerow(["below_line", kw, "below_line"])
        for key, pats in self.income_rules + self.expense_rules:
            for p in pats:
                w.writerow(["keyword", p, key])
        return buf.getvalue()


def load_mapping(data: bytes | str, name: str = "mapping file") -> Mapping:
    """Read a mapping CSV. Raises ValueError naming the row for anything it can't read."""
    text = data.decode("utf-8-sig") if isinstance(data, bytes) else data
    rows = list(csv.reader(io.StringIO(text)))
    if not rows or [c.strip().lower() for c in rows[0][:3]] != MAPPING_HEADER:
        raise ValueError(f"{name}: the first row must be: type,match,category")
    m = Mapping(source=name)
    income: list[tuple[str, list[str]]] = []
    expense: list[tuple[str, list[str]]] = []
    below: list[str] = []
    for i, row in enumerate(rows[1:], start=2):
        if not any(c.strip() for c in row):
            continue
        if len(row) < 3:
            raise ValueError(f"{name} row {i}: needs type, match and category.")
        typ, match, cat = (c.strip() for c in row[:3])
        typ = typ.lower()
        if typ not in (*_TYPES, *_SECTION_TYPES, *WORD_TYPES):
            raise ValueError(f"{name} row {i}: type '{typ}' should be one of {', '.join((*_TYPES, *_SECTION_TYPES, *WORD_TYPES))}.")
        if not match:
            raise ValueError(f"{name} row {i}: 'match' is blank.")
        if typ in WORD_TYPES:
            if cat.lower() not in WORD_TYPES[typ]:
                raise ValueError(f"{name} row {i}: a {typ} should be one of: {', '.join(WORD_TYPES[typ])} (it says '{cat}').")
            m.words[typ][normalize_label(match)] = cat.lower()
            continue
        if cat not in CATEGORY_NAMES:
            raise ValueError(f"{name} row {i}: unknown category '{cat}'. Use one of: {', '.join(CATEGORY_NAMES)}.")
        if typ == "line":
            m.lines[normalize_label(match)] = cat
        elif typ in _SECTION_TYPES:
            m.section_lines[_SECTION_TYPES[typ], normalize_label(match)] = cat
        elif typ == "account":
            m.accounts[match] = cat
        elif typ == "below_line" or cat == "below_line":
            below.append(normalize_label(match))
        else:
            group = CATEGORY_GROUP[cat]
            rules = income if group == "income" else expense
            pat = normalize_label(match)
            for key, pats in rules:
                if key == cat:
                    pats.append(pat)
                    break
            else:
                rules.append((cat, [pat]))
    if income or expense or below:
        m.income_rules, m.expense_rules, m.below_line = income, expense, below
    return m


DEFAULT_MAPPING = Mapping()
