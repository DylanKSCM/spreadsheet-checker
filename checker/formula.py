"""Formulas as data: a form that stays the same when a formula is copied, a parser, and a small exact calculator."""
import re
from decimal import ROUND_DOWN, ROUND_HALF_UP, ROUND_UP, Decimal
from functools import lru_cache

from openpyxl.utils import column_index_from_string as col_number
from openpyxl.utils import get_column_letter as letter

A1 = r"\$?[A-Za-z]{1,3}\$?\d{1,7}"
REF = re.compile(r'"(?:[^"]|"")*"|(?<![\w.$\]»])(?:(?P<sheet>\'(?:[^\']|\'\')+\'|(?:\[\d+\])?[^\W\d][\w.]*|\[\d+\][\w.]*)!)?'
                 rf"(?:(?P<a>{A1})(?::(?P<b>{A1}))?|(?P<c1>\$?[A-Za-z]{{1,3}}):(?P<c2>\$?[A-Za-z]{{1,3}})|(?P<r1>\$?\d+):(?P<r2>\$?\d+))(?![\w(!.\[])")
TABLE = re.compile(r'"(?:[^"]|"")*"|([^\W\d][\w.]*)\[((?:[^\[\]]|\[[^\[\]]*\])*)\]')
NAME = re.compile(r'"(?:[^"]|"")*"|\'(?:[^\']|\'\')+\'!|(?<![\w.$!\]])[^\W\d][\w.]*(?![\w.(!\[])')
SLOT = re.compile("«([^»]*)»")
LAST_ROW, LAST_COL = 1_048_576, 16_384


def relative(text, r, c, names=(), tables=()):
    """Rewrite each reference as its distance from the cell, so =B2*C2 in row 2 and =B3*C3 in row 3 come out equal."""
    if tables:
        text = TABLE.sub(lambda m: table_ref(m, r, tables), text)
    if names:
        text = NAME.sub(lambda m: names.get(m[0].lower(), m[0]), text)

    def spot(a, both=True):
        m = re.fullmatch(r"(\$?)([A-Za-z]*)(\$?)(\d*)", a)
        row = col = ""
        if m[2]:
            n = col_number(m[2].upper())
            col = f"C{n}" if m[1] else f"c{n - c}"
        if m[4]:
            row = f"R{m[4]}" if m[3] or (m[1] and not m[2]) else f"r{int(m[4]) - r}"
        return row, col

    def swap(m):
        if m[0].startswith('"'):
            return m[0]
        sheet = (m["sheet"] or "").strip("'").replace("''", "'")
        if m["a"]:
            if col_number(re.sub(r"[$\d]", "", m["a"]).upper()) > LAST_COL:
                return m[0]
            (r1, c1), (r2, c2) = spot(m["a"]), spot(m["b"] or m["a"])
        elif m["c1"]:
            r1, r2, c1, c2 = "R1", f"R{LAST_ROW}", spot(m["c1"])[1], spot(m["c2"])[1]
        else:
            r1, r2, c1, c2 = spot(m["r1"])[0], spot(m["r2"])[0], "C1", f"C{LAST_COL}"
        return f"«{sheet}|{r1}|{c1}|{r2}|{c2}»"
    return REF.sub(swap, text[1:])


def table_ref(m, r, tables):
    if not m[1] or m[1].lower() not in tables:
        return m[0]
    sheet, top, end, c1, c2, cols = tables[m[1].lower()]
    parts = [p.lower() for p in re.findall(r"\[([^\[\]]*)\]", m[2])] or [m[2].lower()]
    chosen = [cols[p.lstrip("@")] for p in parts if p.lstrip("@") in cols] or [c1, c2]
    here = "#this row" in parts or m[2].startswith("@")
    if "#totals" in parts:
        top = end = end + 1
    q = "'" + sheet.replace("'", "''") + "'!"
    a, b = letter(min(chosen)), letter(max(chosen))
    return f"{q}${a}{r}:${b}{r}".replace(f":${a}{r}", "") if here else f"{q}${a}${top}:${b}${end}"


@lru_cache(200_000)
def slots(key):
    return [tuple(s.rsplit("|", 4)) for s in SLOT.findall(key)]


def place(code, base):
    return int(code[1:]) if code[0].isupper() else base + int(code[1:])


def at(slot, r, c, home):
    r1, c1, r2, c2 = place(slot[1], r), place(slot[2], c), place(slot[3], r), place(slot[4], c)
    return slot[0] or home, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def areas(key, r, c, home):
    return [at(s, r, c, home) for s in slots(key)]


def written(key, r, c):
    """The formula as it would read in this cell."""
    def one(m):
        s = m[1].rsplit("|", 4)
        n = [f"{'$' if s[i][0] == 'R' else ''}{place(s[i], r)}" for i in (1, 3)]
        k = [f"{'$' if s[i][0] == 'C' else ''}{letter(max(1, place(s[i], c)))}" for i in (2, 4)]
        sheet = ("'" + s[0].replace("'", "''") + "'!" if re.search(r"\W", s[0]) else s[0] + "!") if s[0] else ""
        if s[3] == f"R{LAST_ROW}":
            return f"{sheet}{k[0]}:{k[1]}"
        return sheet + k[0] + n[0] + (f":{k[1]}{n[1]}" if s[1:3] != s[3:5] else "")
    return "=" + SLOT.sub(one, key)


TOKEN = re.compile(r'\s*("(?:[^"]|"")*"|«[^»]*»|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?|#[A-Z/0]+[!?]?A?|<>|<=|>=|[-+*/^&=<>%(),]|[^\W\d][\w.]*)')
LEVELS = [("=", "<>", "<", ">", "<=", ">="), ("&",), ("+", "-"), ("*", "/"), ("^",)]


@lru_cache(100_000)
def parse(key):
    """A small tree for the formula, or None if it uses something this parser doesn't know."""
    tokens, i = [], 0
    key = key.strip()
    while i < len(key):
        m = TOKEN.match(key, i)
        if not m:
            return None
        tokens.append(m[1])
        i = m.end()
    tokens.append("")
    pos = [0]

    def take(want=None):
        t = tokens[pos[0]]
        if want is not None and t != want:
            raise ValueError
        pos[0] += 1
        return t

    def level(n):
        if n == len(LEVELS):
            return unary()
        left = level(n + 1)
        while tokens[pos[0]] in LEVELS[n]:
            left = ("op", take(), left, level(n + 1))
        return left

    def unary():
        if tokens[pos[0]] in ("-", "+"):
            return ("neg", unary()) if take() == "-" else unary()
        x = single()
        while tokens[pos[0]] == "%":
            take()
            x = ("pct", x)
        return x

    def single():
        t = take()
        if t == "(":
            x = level(0)
            take(")")
            return x
        if t.startswith('"'):
            return "str", t[1:-1].replace('""', '"')
        if t.startswith("«"):
            return "ref", tuple(t[1:-1].rsplit("|", 4))
        if t[:1].isdigit() or t[:1] == ".":
            return "num", float(t)
        if t.startswith("#"):
            return "err", t
        if t.upper() in ("TRUE", "FALSE"):
            return "num", t.upper() == "TRUE"
        if not t or not (t[0].isalpha() or t[0] == "_"):
            raise ValueError
        if tokens[pos[0]] != "(":
            return "name", t
        take()
        args = []
        while tokens[pos[0]] != ")":
            args.append(("none",) if tokens[pos[0]] == "," else level(0))
            if tokens[pos[0]] != ")":
                take(",")
                if tokens[pos[0]] == ")":
                    args.append(("none",))
        take()
        return "fn", t.upper().replace("_XLFN.", ""), args
    try:
        tree = level(0)
        take("")
        return tree
    except (ValueError, IndexError, RecursionError):
        return None


def walk(tree):
    """Every part of a formula tree, with the part it sits in."""
    stack = [(tree, None)] if tree else []
    while stack:
        node, parent = stack.pop()
        yield node, parent
        kids = node[2] if node[0] == "fn" else [x for x in node[1:] if isinstance(x, tuple) and node[0] in ("op", "neg", "pct")]
        stack += [(k, node) for k in kids]


class CantSay(Exception):
    """Outside the small set of functions that can be worked out exactly."""


class SheetError(Exception):
    pass


KNOWN = "SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, SUMPRODUCT, ABS, INT, ROUND, ROUNDUP, ROUNDDOWN, IF, AND, OR, NOT and IFERROR"


class Calculator:
    """Works a formula out from the saved values of the cells it reads. Nothing is ever run as code."""

    def __init__(self, book, budget=15_000_000):
        self.book, self.left = book, budget

    def cell(self, key, r, c, home):
        tree = parse(key)
        if tree is None or self.left < 0:
            raise CantSay
        try:
            return self.value(tree, (r, c, home))
        except SheetError as e:
            return str(e)
        except (OverflowError, RecursionError):
            raise CantSay

    def area(self, node, where):
        if node[1][0].startswith("[") or (node[1][0] or where[2]) not in self.book.sheets:
            raise CantSay
        a = at(node[1], *where)
        if a[1] < 1 or a[2] < 1:
            raise CantSay
        s = self.book.sheets[a[0]]
        self.left -= (min(a[3], s.max_r) - a[1] + 1) * (min(a[4], s.max_c) - a[2] + 1)
        if self.left < 0:
            raise CantSay
        return a

    def read(self, x):
        if x is None or x.value is None:
            if x is not None and x.formula:
                raise CantSay
            return None
        if x.is_error:
            raise SheetError(x.value)
        return x.plain

    def value(self, n, w):
        kind = n[0]
        if kind in ("num", "str"):
            return n[1]
        if kind == "err":
            raise SheetError(n[1])
        if kind == "ref":
            a = self.area(n, w)
            if a[1:3] != a[3:5]:
                raise CantSay
            return self.read(self.book.get(*a[:3]))
        if kind == "neg":
            return -self.number(n[1], w)
        if kind == "pct":
            return self.number(n[1], w) / 100
        if kind == "op":
            return self.operate(n, w)
        if kind == "fn":
            return self.call(n[1], n[2], w)
        raise CantSay

    def number(self, n, w):
        v = self.value(n, w)
        if v is None:
            return 0.0
        if isinstance(v, str) and not re.fullmatch(r"\d{1,15}(\.\d+)?", v):
            raise CantSay
        return float(v)      # Excel also reads plain digits stored as text in + - * /

    def operate(self, n, w):
        o = n[1]
        if o in LEVELS[0]:
            a, b = self.value(n[2], w), self.value(n[3], w)
            a, b = (("" if isinstance(y, str) else 0) if x is None else x for x, y in ((a, b), (b, a)))
            if isinstance(a, str) != isinstance(b, str) or isinstance(a, bool) != isinstance(b, bool):
                raise CantSay
            a, b = (x.lower() if isinstance(x, str) else x for x in (a, b))
            if isinstance(a, str) and o not in ("=", "<>"):
                raise CantSay
            return {"=": a == b, "<>": a != b, "<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[o]
        if o == "&":
            raise CantSay
        a, b = self.number(n[2], w), self.number(n[3], w)
        if o == "/":
            if b == 0:
                raise SheetError("#DIV/0!")
            return a / b
        if o == "^":
            if abs(b) > 1000 or a == 0 and b <= 0 or a < 0 and b != int(b):
                raise CantSay
            return a ** b
        return a + b if o == "+" else a - b if o == "-" else a * b

    def listed(self, args, w):
        """The numbers in the arguments, skipping text and blanks in ranges as Excel does."""
        out = []
        for n in args:
            if n[0] == "ref":
                out += [v for v in map(self.read, self.book.inside(self.area(n, w))) if isinstance(v, (int, float)) and not isinstance(v, bool)]
            else:
                out.append(self.number(n, w))
        return out

    def call(self, name, args, w):
        if name in ("SUM", "AVERAGE", "MIN", "MAX", "COUNT"):
            if name == "COUNT" and any(a[0] != "ref" for a in args):
                raise CantSay
            v = self.listed(args, w)
            if name == "AVERAGE" and not v:
                raise SheetError("#DIV/0!")
            return {"SUM": sum, "AVERAGE": lambda x: sum(x) / len(x), "COUNT": len}.get(name, lambda x: (min if name == "MIN" else max)(x, default=0))(v)
        if name == "COUNTA" and all(a[0] == "ref" for a in args):
            return sum(x.value is not None or x.formula is not None for a in args for x in self.book.inside(self.area(a, w)))
        if name == "SUMPRODUCT" and all(a[0] == "ref" for a in args):
            boxes = [self.area(a, w) for a in args]
            if len({(b[3] - b[1], b[4] - b[2]) for b in boxes}) != 1 or boxes[0][3] > 100_000:
                raise CantSay
            total = 0.0
            for r in range(boxes[0][3] - boxes[0][1] + 1):
                for c in range(boxes[0][4] - boxes[0][2] + 1):
                    part = 1.0
                    for b in boxes:
                        v = self.read(self.book.get(b[0], b[1] + r, b[2] + c))
                        part *= v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
                    total += part
            return total
        if name == "IF" and len(args) in (2, 3):
            return self.value(args[1], w) if self.number(args[0], w) else self.value(args[2], w) if len(args) == 3 else False
        if name == "IFERROR" and len(args) == 2:
            try:
                return self.value(args[0], w)
            except SheetError:
                return self.value(args[1], w)
        if name in ("AND", "OR") and all(a[0] == "op" for a in args):
            return (all if name == "AND" else any)([bool(self.number(a, w)) for a in args])
        if name == "NOT" and len(args) == 1:
            return not self.number(args[0], w)
        if name == "ABS" and len(args) == 1:
            return abs(self.number(args[0], w))
        if name == "INT" and len(args) == 1:
            return float(self.number(args[0], w) // 1)
        if name in ("ROUND", "ROUNDUP", "ROUNDDOWN") and len(args) == 2:
            x, d = self.number(args[0], w), int(self.number(args[1], w))
            if abs(d) > 12 or abs(x) > 1e15:
                raise CantSay
            how = {"ROUND": ROUND_HALF_UP, "ROUNDUP": ROUND_UP, "ROUNDDOWN": ROUND_DOWN}[name]
            return float(Decimal(f"{x:.15g}").quantize(Decimal(1).scaleb(-d), how))
        raise CantSay
