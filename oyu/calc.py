"""A small calculator for our own workbook's formulas.

Why: the workbook is live formulas, and Excel works them out when it opens. When the app types your inputs into the
yellow cells for you (oyu/offer.py), the saved file also needs the right stored results, or a phone preview, the saved
deals page and the IC memo would show stale numbers. This recalculates every cell that depends on a changed cell and
nothing else. It knows only the functions our own tabs use; anything else raises, it never guesses. Results are
checked against LibreOffice in tests/test_offer.py.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from typing import Any, Callable

from openpyxl.utils import column_index_from_string, get_column_letter

from .forecast import irr, npv

_TOKEN = re.compile(r"""\s*(?:
    (?P<str>"(?:[^"]|"")*")
  | (?P<ref>(?:'(?:[^']|'')+'!|[A-Za-z_][A-Za-z0-9_.]*!)?\$?[A-Z]{1,3}\$?\d+(?![A-Za-z0-9_(]))
  | (?P<num>\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)
  | (?P<func>[A-Z][A-Z0-9.]*)\(
  | (?P<bool>TRUE|FALSE)
  | (?P<op><>|>=|<=|[-+*/^&=<>(),:%])
)""", re.X)


class CalcError(Exception):
    """An Excel error value (#DIV/0!, #NUM!...) moving through a formula."""


class Unsupported(ValueError):
    """A formula this calculator doesn't know. Never guessed."""


def _num(v: Any) -> float:
    if isinstance(v, CalcError):
        raise v
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, (date, datetime)):
        d = v.date() if isinstance(v, datetime) else v
        return float((d - date(1899, 12, 30)).days)
    raise CalcError("#VALUE!")


def _flat(args: list) -> list:
    """Numbers in the arguments the way SUM / MIN / MAX / COUNT see them: text and blanks inside a range don't count."""
    out = []
    for a in args:
        for v in a if isinstance(a, list) else [a]:
            if isinstance(v, CalcError):
                raise v
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                out.append(v)
            elif not isinstance(a, list) and v is not None:
                out.append(_num(v))
    return out


def _cmp(a: Any, b: Any) -> int:
    """Excel's order: numbers before text before TRUE/FALSE; text without case; a blank equals 0 and ""."""
    for v in (a, b):
        if isinstance(v, CalcError):
            raise v
    if a is None:
        a = "" if isinstance(b, str) else 0
    if b is None:
        b = "" if isinstance(a, str) else 0
    rank = lambda v: 2 if isinstance(v, bool) else 1 if isinstance(v, str) else 0  # noqa: E731
    if rank(a) != rank(b):
        return -1 if rank(a) < rank(b) else 1
    x, y = (a.lower(), b.lower()) if isinstance(a, str) else (_num(a), _num(b))
    return (x > y) - (x < y)


def _pmt(r: float, n: float, pv: float, fv: float = 0.0) -> float:
    if n == 0:
        raise CalcError("#NUM!")
    if r == 0:
        return -(pv + fv) / n
    g = (1 + r) ** n
    return -(pv * g + fv) * r / (g - 1)


def _irr(vals: list, guess: float = 0.1) -> float:
    v = irr([float(x) for x in vals], guess)
    if v is None:
        raise CalcError("#NUM!")
    return v


class Calc:
    """The workbook's cells: values from the sheets, results of formulas from Book.cache until something changes."""

    def __init__(self, book) -> None:
        self.book = book
        self.sheets = {ws.title: ws for ws in book.wb.worksheets}
        self.compiled: dict[tuple[str, str], tuple[Callable[[], Any], set]] = {}
        self.fresh: dict[tuple[str, str], Any] = {}
        self.dirty: set[tuple[str, str]] = set()
        self.stack: set[tuple[str, str]] = set()

    # ---- cells
    def value(self, sheet: str, ref: str) -> Any:
        key = (sheet, ref)
        if key in self.fresh:
            v = self.fresh[key]
            return v
        cell = self.sheets[sheet][ref]
        if cell.data_type != "f":
            return cell.value
        if key not in self.dirty:
            cache = self.book.cache[sheet]
            return cache.get(ref)
        if key in self.stack:
            raise Unsupported(f"{sheet}!{ref} refers to itself")
        self.stack.add(key)
        try:
            v = self._compile(sheet, ref)[0]()
        except CalcError as e:
            v = e
        except ZeroDivisionError:
            v = CalcError("#DIV/0!")
        except OverflowError:
            v = CalcError("#NUM!")
        finally:
            self.stack.discard(key)
        self.fresh[key] = 0 if v is None else v  # a formula that points at a blank cell shows 0
        return self.fresh[key]

    def recalc(self, changed: set[tuple[str, str]]) -> int:
        """Work out every formula that depends on the changed cells and store the results in Book.cache."""
        users: dict[tuple[str, str], list[tuple[str, str]]] = {}
        tabs = {s for s, _ in changed}
        # Only formulas that can reach a changed tab matter; find them by following references from tab to tab.
        texts = {(ws.title, c.coordinate): c.value for ws in self.sheets.values() for row in ws.iter_rows() for c in row if c.data_type == "f"}
        links = {t: {s for s in self.sheets if s != t and any(_quoted(s) in f for (tt, _), f in texts.items() if tt == t)} for t in self.sheets}
        reach = set(tabs)
        while more := {t for t in self.sheets if t not in reach and links[t] & reach}:
            reach |= more
        for (sheet, ref), _ in texts.items():
            if sheet in reach:
                for dep in self._compile(sheet, ref)[1]:
                    users.setdefault(dep, []).append((sheet, ref))
        todo = list(changed)
        self.dirty = {k for k in changed if k in texts}
        while todo:
            for u in users.get(todo.pop(), ()):
                if u not in self.dirty:
                    self.dirty.add(u)
                    todo.append(u)
        for sheet, ref in self._in_order():
            v = self.value(sheet, ref)
            self.book.cache[sheet][ref] = "" if isinstance(v, CalcError) else v
            if isinstance(v, CalcError):
                raise Unsupported(f"{sheet}!{ref} works out to {v}")
        return len(self.dirty)

    def _in_order(self) -> list[tuple[str, str]]:
        """The changed formulas, each after the ones it reads, so a 120-month chain doesn't nest 120 deep."""
        out, seen = [], set()
        for start in self.dirty:
            stack = [(start, False)]
            while stack:
                key, ready = stack.pop()
                if ready:
                    out.append(key)
                elif key not in seen:
                    seen.add(key)
                    stack.append((key, True))
                    stack += [(d, False) for d in self._compile(*key)[1] if d in self.dirty and d not in seen]
        return out

    # ---- formulas
    def _compile(self, sheet: str, ref: str) -> tuple[Callable[[], Any], set]:
        key = (sheet, ref)
        if key not in self.compiled:
            self.compiled[key] = _Parser(self, sheet, self.sheets[sheet][ref].value[1:]).parse()
        return self.compiled[key]


def _quoted(s: str) -> str:
    return "'" + s.replace("'", "''") + "'!"


class _Parser:
    def __init__(self, calc: Calc, sheet: str, text: str) -> None:
        self.calc, self.sheet, self.text = calc, sheet, text
        self.deps: set[tuple[str, str]] = set()
        self.toks: list[tuple[str, str]] = []
        pos = 0
        while pos < len(text.rstrip()):
            m = _TOKEN.match(text, pos)
            if not m:
                raise Unsupported(f"can't read '{text[pos:pos + 20]}' in {text}")
            self.toks.append((m.lastgroup or "", m.group(m.lastgroup or 0)))
            pos = m.end()
        self.i = 0

    def peek(self) -> tuple[str, str]:
        return self.toks[self.i] if self.i < len(self.toks) else ("end", "")

    def take(self, op: str | None = None) -> tuple[str, str]:
        t = self.peek()
        if op is not None and t != ("op", op):
            raise Unsupported(f"expected {op} in {self.text}")
        self.i += 1
        return t

    def parse(self) -> tuple[Callable[[], Any], set]:
        f = self.compare()
        if self.peek()[0] != "end":
            raise Unsupported(f"can't read all of {self.text}")
        return f, self.deps

    def _binary(self, sub, ops: dict[str, Callable[[Any, Any], Any]]):
        f = sub()
        while self.peek()[0] == "op" and self.peek()[1] in ops:
            g, a, b = ops[self.take()[1]], f, sub()
            f = lambda g=g, a=a, b=b: g(a(), b())  # noqa: E731
        return f

    def compare(self):
        return self._binary(self.join, {"=": lambda a, b: _cmp(a, b) == 0, "<>": lambda a, b: _cmp(a, b) != 0, "<": lambda a, b: _cmp(a, b) < 0,
                                        ">": lambda a, b: _cmp(a, b) > 0, "<=": lambda a, b: _cmp(a, b) <= 0, ">=": lambda a, b: _cmp(a, b) >= 0})

    def join(self):
        return self._binary(self.add, {"&": lambda a, b: _text(a) + _text(b)})

    def add(self):
        return self._binary(self.mul, {"+": lambda a, b: _num(a) + _num(b), "-": lambda a, b: _num(a) - _num(b)})

    def mul(self):
        return self._binary(self.power, {"*": lambda a, b: _num(a) * _num(b), "/": lambda a, b: _num(a) / _num(b)})

    def power(self):
        return self._binary(self.unary, {"^": lambda a, b: _num(a) ** _num(b)})

    def unary(self):
        if self.peek() == ("op", "-"):
            self.take()
            f = self.unary()
            return lambda: -_num(f())
        if self.peek() == ("op", "+"):
            self.take()
            return self.unary()
        return self.atom()

    def _cells(self, a: str, b: str) -> tuple[str, list[list[str]]]:
        sheet, first = self._split(a)
        _, last = self._split(b)
        (c1, r1), (c2, r2) = _rc(first), _rc(last)
        return sheet, [[f"{get_column_letter(c)}{r}" for c in range(min(c1, c2), max(c1, c2) + 1)] for r in range(min(r1, r2), max(r1, r2) + 1)]

    def _split(self, ref: str) -> tuple[str, str]:
        sheet, _, cell = ref.rpartition("!")
        sheet = sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet
        return sheet or self.sheet, cell.replace("$", "")

    def atom(self):
        kind, t = self.take()
        if kind == "num":
            v = float(t)
            return lambda: v
        if kind == "str":
            s = t[1:-1].replace('""', '"')
            return lambda: s
        if kind == "bool":
            return lambda: t == "TRUE"
        if kind == "op" and t == "(":
            f = self.compare()
            self.take(")")
            return f
        if kind == "ref":
            if self.peek() == ("op", ":"):
                self.take()
                if self.peek() == ("func", "INDEX"):  # C5:INDEX(C5:L5,n): the first n cells
                    self.take()
                    sheet, rows = self._cells(*self._range())
                    self.take(",")
                    n = self.compare()
                    self.take(")")
                    refs = [r for row in rows for r in row]
                    if self._split(t) != (sheet, refs[0]):
                        raise Unsupported(f"range in {self.text}")
                    self.deps |= {(sheet, r) for r in refs}
                    return lambda: [self.calc.value(sheet, r) for r in refs[:int(_num(n()))]]
                sheet, rows = self._cells(t, self.take()[1])
                refs = [r for row in rows for r in row]
                self.deps |= {(sheet, r) for r in refs}
                return lambda: [self.calc.value(sheet, r) for r in refs]
            sheet, cell = self._split(t)
            if sheet not in self.calc.sheets:
                raise Unsupported(f"no tab {sheet} for {self.text}")
            self.deps.add((sheet, cell))

            def read():
                v = self.calc.value(sheet, cell)
                if isinstance(v, CalcError):
                    raise v
                return v
            return read
        if kind == "func":
            args = []
            if self.peek() != ("op", ")"):
                args.append(self.compare())
                while self.peek() == ("op", ","):
                    self.take()
                    args.append(self.compare())
            self.take(")")
            return self._call(t, args)
        raise Unsupported(f"can't read '{t}' in {self.text}")

    def _range(self) -> tuple[str, str]:
        a = self.take()[1]
        self.take(":")
        return a, self.take()[1]

    def _call(self, name: str, a: list):
        def true(v: Any) -> bool:
            if isinstance(v, str):
                raise CalcError("#VALUE!")
            return bool(_num(v))

        def iferror():
            try:
                v = a[0]()
                if isinstance(v, CalcError):
                    raise v
                return v
            except (CalcError, ZeroDivisionError, OverflowError):
                return a[1]()

        def n():
            v = a[0]()
            return _num(v) if not isinstance(v, str) else 0.0

        def index():
            v, i = a[0](), int(_num(a[1]()))
            if not 1 <= i <= len(v):
                raise CalcError("#REF!")
            if isinstance(v[i - 1], CalcError):
                raise v[i - 1]
            return v[i - 1]

        def match():
            x, v = a[0](), a[1]()
            for i, c in enumerate(v, start=1):
                if not isinstance(c, CalcError) and c is not None and isinstance(c, str) == isinstance(x, str) and _cmp(x, c) == 0:
                    return i
            raise CalcError("#N/A")

        nums = lambda: _flat([f() for f in a])  # noqa: E731
        rn = lambda: [_num(f()) for f in a]  # noqa: E731

        def pv():
            r, m, pay = rn()[:3]
            return -pay * m if r == 0 else -pay * (1 - (1 + r) ** -m) / r

        def fv():
            r, m, pay, p = rn()
            g = (1 + r) ** m
            return -(p * g + pay * ((g - 1) / r if r else m))

        def rounded():
            x, d = rn()
            q = 10 ** d
            return (1 if x >= 0 else -1) * int(abs(x) * q + 0.5) / q

        table: dict[str, Callable[[], Any]] = {
            "IF": lambda: a[1]() if true(a[0]()) else (a[2]() if len(a) > 2 else False),
            "AND": lambda: all([true(f()) for f in a]), "OR": lambda: any([true(f()) for f in a]), "NOT": lambda: not true(a[0]()),
            "N": n, "IFERROR": iferror, "SUM": lambda: sum(nums()), "MIN": lambda: min(nums(), default=0.0), "MAX": lambda: max(nums(), default=0.0),
            "COUNT": lambda: sum(isinstance(v, (int, float)) and not isinstance(v, bool) for f in a for v in _as_list(f())),
            "ABS": lambda: abs(_num(a[0]())), "INT": lambda: float(_num(a[0]()) // 1), "ROUND": rounded, "INDEX": index, "MATCH": match,
            "IRR": lambda: _irr(_flat([a[0]()]), _num(a[1]()) if len(a) > 1 else 0.1), "NPV": lambda: npv(_num(a[0]()), [0.0, *_flat([f() for f in a[1:]])]),
            "PMT": lambda: _pmt(*rn()), "PV": pv, "FV": fv,
        }
        if name not in table:
            # Data tabs use more functions (SUMIFS, COUNTIFS...). They don't depend on inputs, so this only matters if
            # a changed cell ever reaches one: then stop, rather than store a wrong number.
            def refuse():
                raise Unsupported(f"{name} in {self.text}")
            return refuse
        return table[name]


def _as_list(v: Any) -> list:
    return v if isinstance(v, list) else [v]


def _text(v: Any) -> str:
    if isinstance(v, CalcError):
        raise v
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v)


def _rc(cell: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", cell)
    if not m:
        raise Unsupported(f"cell {cell}")
    return column_index_from_string(m.group(1)), int(m.group(2))
