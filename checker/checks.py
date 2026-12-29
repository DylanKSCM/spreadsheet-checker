"""The checks. Each one yields Findings; look() runs them all, traces what they affect and puts them in order."""
import re
from collections import Counter, defaultdict
from datetime import date, time, timedelta
from statistics import median

from . import formula as fx
from .formula import CantSay, Calculator, parse, walk
from .trace import Trace

ON_PURPOSE = re.compile(r"\b(overrid\w*|overwrit\w*|manual\w*|actuals?|agreed|fixed|contract\w*|one.?off|adjust\w*|confirmed|quoted?|deliberate\w*|on purpose|intentional\w*|as per|per the|capped|negotiated)\b", re.I)
LEFT_OUT = re.compile(r"\b(memo|not (?:included|in total|counted|added)|excl\w*|for (?:info|information|reference)|opening|brought forward|b/f|start(?:ing)? balance|last year|prior|previous|target|budget ref\w*|check|headcount|of which|statistic\w*)\b", re.I)
PERCENT = re.compile(r"%|\b(percent\w*|pct|rate|margin|growth|discount|markup|mark-up|uplift|share|tax|vat|commission|interest)\b", re.I)
IN_ORDER = re.compile(r"(?P<month>(jan|feb|mar|apr|may|june?|july?|aug|sept?|oct|nov|dec)[a-z]*\W*(\d{2,4})?)|(?P<day>(mon|tue|wed|thu|fri|sat|sun)[a-z]*\W*\d*)|(?P<other>(q|qtr|quarter|w|wk|week|month|m|p|period|day|year|y|fy)\W*\d+)", re.I)
TEXT_NUMBER = re.compile(r"[-(]?\s?[$€£]?\s?-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?\s?%?\)?-?")
MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()
TEXT_DATE = re.compile(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})|\d{4}[/.-]\d{1,2}[/.-]\d{1,2}|\d{1,2}[ -](?:%s)[a-z]*[ -,]*\d{2,4}|(?:%s)[a-z]* \d{1,2},? \d{4}" % (("|".join(MONTHS),) * 2), re.I)
# Calendar numbers and unit conversions don't change, so typing them into formulas is fine
ORDINARY = {0, 1, 2, 3, 4, 5, 6, 7, 8, 10, 12, 13, 24, 26, 30, 31, 52, 60, 90, 100, 360, 365, 365.25, 366, 1000, 1440, 3600, 1e6, .5, .25, .75, .1, .01, .001,
            2.2046, 2.20462, 2.205, .4536, .453592, .454, 1.609, 1.60934, 1.6093, .6214, .621371, 2.54, 25.4, .3048, 3.2808, 3.28084, 3.785, 3.78541, 28.35, 28.3495, 1.8, 32, 746, 8760, 2080}
SUMS = {"SUM", "AVERAGE", "SUBTOTAL", "MIN", "MAX", "PRODUCT", "SUMPRODUCT", "MEDIAN"}
REPEATS = 6      # a typed rate has to appear in this many formulas before it's mentioned

CHECKS = {   # name: (heading, how much it matters by itself)
    "error": ("Error value", 3), "total": ("Total that misses or repeats rows", 3), "typed": ("Typed number among formulas", 3),
    "pattern": ("Formula that breaks the pattern", 3), "text": ("Number stored as text", 3), "lookup": ("Lookup that can pick the wrong row", 3),
    "stale": ("Saved result doesn't match its formula", 3), "units": ("Different units in one column", 3), "dates": ("Date stored as text", 2),
    "links": ("Depends on another workbook", 2), "hidden": ("Hidden cells that count", 1), "constant": ("Same number typed into many formulas", 1)}


class Finding:
    def __init__(self, check, cells, what, why, look, effect=None, expected=None, also=()):
        self.check, self.cells, self.what, self.why, self.look = check, cells, what, why, look
        self.effect, self.expected, self.also = effect, expected, list(also)   # also: other cells worth shading in the picture
        self.noted, self.feeds, self.ends, self.whole, self.level, self.share = None, 0, [], True, 1, 0.0

    @property
    def cell(self):
        return self.cells[0]

    @property
    def sheet(self):
        return self.cell.sheet

    @property
    def where(self):
        return places(self.cells)


def places(cells, most=4):
    """B4, or B4 to B9, or B4, C7 and 3 more."""
    at = [x.at for x in cells]
    if len(cells) > 2 and len({x.sheet for x in cells}) == 1:
        rs, cs = [x.r for x in cells], [x.c for x in cells]
        if (max(rs) - min(rs) + 1) * (max(cs) - min(cs) + 1) == len(cells):
            return f"{fx.letter(min(cs))}{min(rs)} to {fx.letter(max(cs))}{max(rs)}"
    return ", ".join(at[:most]) + (f" and {len(at) - most} more" if len(at) > most else "")


def num(v):
    a = abs(v)
    return f"{v:,.0f}" if a >= 1000 or v == int(v) else f"{v:,.2f}" if a >= 1 else f"{v:.4g}"


def is_name(x):
    return x is not None and x.formula is None and isinstance(x.value, str) and re.search(r"[^\W\d]", x.value) and not x.is_error


class Checker:
    def __init__(self, book):
        self.book, self.trace, self.calc = book, Trace(book), Calculator(book)
        self.sums, self.headings = {}, {}
        self.checked = self.formulas = 0

    # --- reading the layout ---
    def row_name(self, x):
        s = self.book.sheets[x.sheet]
        return next((s.cells[x.r, c].value.strip() for c in range(x.c - 1, 0, -1) if is_name(s.cells.get((x.r, c)))), "")

    def column_cell(self, x):
        """The nearest heading above, remembered for the cells passed on the way."""
        s, passed, found = self.book.sheets[x.sheet], [], None
        for r in range(x.r - 1, 0, -1):
            if (x.sheet, r, x.c) in self.headings:
                found = self.headings[x.sheet, r, x.c]
                break
            passed.append(r)
            y = s.cells.get((r, x.c))
            if is_name(y) or (y and y.formula is None and y.is_date and any(z and z.is_date for w in (1, -1) for z in [s.cells.get((r, x.c + w))])) or self.year_heading(y):
                found = y
                break
        for r in passed:
            self.headings[x.sheet, r, x.c] = found
        return found

    def column_name(self, x):
        y = self.column_cell(x)
        return "" if y is None else y.value.strip() if isinstance(y.value, str) else f"{y.value:%b %Y}" if isinstance(y.value, date) else str(y.value) if y.is_number else ""

    def year_heading(self, y):
        """2025 beside 2026 in a row of its own is a heading, not an amount."""
        if y is None or not y.typed or y.value not in range(1990, 2101):
            return False
        beside = [self.book.get(y.sheet, y.r, y.c + w) for w in (1, -1)]
        return any(z and z.typed and abs(z.value - y.value) == 1 for z in beside)

    def label(self, x):
        parts = [p for p in dict.fromkeys((self.row_name(x), self.column_name(x))) if p]
        return ", ".join(p if len(p) < 40 else p[:38] + "…" for p in parts)

    def reason(self, x):
        """A comment on the cell, or words beside it, saying it's meant to be that way."""
        if x.note and x.note.strip():
            return x.note.strip()
        s = self.book.sheets[x.sheet]
        for c in range(x.c + 1, s.max_c + 1):
            y = s.cells.get((x.r, c))
            if is_name(y) and ON_PURPOSE.search(y.value):
                return y.value.strip()
        return None

    def lines(self, sheet, down):
        """The numbers and formulas of each column (down) or each row, in order."""
        out = defaultdict(list)
        for (r, c), x in sorted(sheet.cells.items()):
            if x.formula or x.typed:
                out[c if down else r].append(x)
        return out

    def adds(self, x):
        """The areas a formula adds up, if adding up is all it does."""
        k = (x.sheet, x.r, x.c)
        if k not in self.sums:
            self.sums[k] = self._adds(x)
        return self.sums[k]

    def _adds(self, x):
        tree, out = parse(x.key) if x.key else None, []
        if tree and tree[0] == "fn" and tree[1] == "ROUND" and tree[2]:
            tree = tree[2][0]
        if not tree or tree[0] not in ("fn", "op"):
            return None
        todo = [tree]
        while todo:
            n = todo.pop()
            if n[0] == "ref" and (n[1][0] or x.sheet) in self.book.sheets:
                out.append(fx.at(n[1], x.r, x.c, x.sheet))
            elif n[0] == "op" and n[1] == "+":
                todo += n[2:]
            elif n[0] == "fn" and (n[1] == "SUM" or n is tree and n[1] == "AVERAGE" and len(n[2]) == 1):
                todo += n[2]
            elif n[0] == "fn" and n[1] == "SUBTOTAL" and n[2] and n[2][0] in (("num", 9.0), ("num", 109.0)):
                todo += n[2][1:]
            else:
                return None
        return out[::-1]

    def summed(self, x):
        """The areas whose numbers go into a sum, average or similar inside this formula."""
        for n, _ in walk(parse(x.key)):
            if n[0] == "fn":
                a = n[2]
                use = a if n[1] in SUMS else a[2:3] or a[:1] if n[1] in ("SUMIF", "AVERAGEIF") else a[:1] if n[1] in ("SUMIFS", "AVERAGEIFS") else []
                yield from (fx.at(k[1], x.r, x.c, x.sheet) for k in use if k[0] == "ref")

    def goes_into_sum(self, x):
        return any(a[0] == x.sheet and a[1] <= x.r <= a[3] and a[2] <= x.c <= a[4] and a[1:3] != a[3:5]
                   for y in self.trace.readers(x.sheet, x.r, x.c) for a in self.summed(y))

    def would_be(self, key, x):
        try:
            v = self.calc.cell(key, x.r, x.c, x.sheet)
            return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None
        except CantSay:
            return None

    # --- typed numbers among formulas, and formulas unlike their neighbours ---
    def misfits(self):
        for s in self.book.sheets.values():
            odd = {}
            for down in (True, False):
                raw = {}
                for line in self.lines(s, down).values():
                    for i, x in enumerate(line):
                        k = self.misfit(line, i, down)
                        if k:
                            raw[x.r, x.c] = k
                step = (0, 1) if down else (1, 0)
                for (r, c), k in raw.items():
                    x = s.cells[r, c]
                    # When a whole row or column differs in the same way, it's a different kind of row, not a slip
                    run = 1
                    for way in (1, -1):
                        n = 1
                        while (r + way * n * step[0], c + way * n * step[1]) in raw and s.cells[r + way * n * step[0], c + way * n * step[1]].key == x.key:
                            n += 1
                        run += n - 1
                    beside = [s.cells.get(q) for w in (1, -1, 2, -2, 3, -3) for q in [(r + w * step[0], c + w * step[1])] if abs(w) == 1 or q in raw]
                    if run >= (2 if x.key else 3) or (x.key and any(b and b.key == x.key for b in beside)):
                        continue
                    odd.setdefault((r, c), k)
            yield from self.misfit_findings(s, odd)

    def misfit(self, line, i, down):
        x = line[i]
        spot = (lambda y: y.r) if down else (lambda y: y.c)

        def nearby(way):
            """Formulas within three cells on one side, without crossing a wide gap."""
            out = []
            for n in range(1, 4):
                j = i + way * n
                if not 0 <= j < len(line) or abs(spot(line[j]) - spot(line[j - way])) > 3:
                    break
                if line[j].key and line[j].key != x.key:
                    out.append(line[j].key)
            return out
        before, after = nearby(-1), nearby(1)
        near = line[max(0, i - 12):i + 13]
        many = Counter(y.key for y in near)
        k = max((q for q in before if q in after), key=many.get, default=None)
        if not k:      # the last or first of a run
            back, on = [y.key for y in line[max(0, i - (3 if x.key else 4)):i]], [y.key for y in line[i + 1:i + 5]]
            total_next = i + 1 < len(line) and self.adds(line[i + 1])
            if len(back) == (3 if x.key else 4) and len(set(back)) == 1 and back[0] and back[0] != x.key and (not after or total_next) and self.alike(x.key, back[0]):
                k = back[0]
                if x.key is None and any(y and y.typed and self.book.get(x.sheet, y.r - down, y.c - (not down)) and self.book.get(x.sheet, y.r - down, y.c - (not down)).key
                                         for w in (1, -1) for y in [self.book.get(x.sheet, x.r + (not down) * w, x.c + down * w)]):
                    return None      # its neighbour is typed too, where the rows above have formulas: a line of another kind
            elif not x.key and len(on) == 4 and len(set(on)) == 1 and on[0] and not before and not (i and spot(x) - spot(line[i - 1]) == 1):
                k = on[0]
        if not k or many[k] < 3:
            return None
        if not x.key:
            peer = next(y for y in near if y.key == k)
            like_it = sum(self.has_inputs(k, y, peer) for y in near if y.key is None)
            return k if self.has_inputs(k, x, peer) and like_it <= max(2, many[k] // 3) else None
        if many[x.key] > max(1, many[k] // 3):
            return None
        across = [self.book.get(x.sheet, x.r + (not down) * w, x.c + down * w) for w in (1, -1)]
        if all(y and y.typed for y in across) and not any(a[1] <= x.r <= a[3] if down else a[2] <= x.c <= a[4] for a in fx.areas(k, x.r, x.c, x.sheet)):
            return None   # a linked figure in a line of typed ones
        if self.same_cells(x, k):
            return None
        if any(a[1:3] != a[3:5] and (a[2] == a[4] == x.c if down else a[1] == a[3] == x.r) for a in self.adds(x) or ()):
            return None   # a subtotal of the line it sits in
        return k

    @staticmethod
    def alike(a, b):
        shape = lambda k: re.sub(r"\d+\.?\d*", "0", fx.SLOT.sub("#", k))
        return a is None or shape(a) == shape(b)

    def same_cells(self, x, k):
        return fx.SLOT.sub("#", x.key) == fx.SLOT.sub("#", k) and self.book.areas(x) == [a for a in fx.areas(k, x.r, x.c, x.sheet) if a[0] in self.book.sheets]

    def has_inputs(self, k, x, peer):
        """Would the neighbours' formula have numbers to work with here? A freight line with no quantity doesn't."""
        for a, b in zip(fx.areas(k, x.r, x.c, x.sheet), fx.areas(k, peer.r, peer.c, peer.sheet)):
            if a[0] not in self.book.sheets or a[1] < 1 or a[2] < 1:
                return False
            if a[1:3] == a[3:5]:
                y = self.book.get(*a[:3])
                z = self.book.get(*b[:3])
                if y is None or y is x or not (y.is_number or y.is_date) and not (is_name(y) and is_name(z)):
                    return False
            elif a == b:
                continue      # a fixed list they all read
            elif not any(y.is_number for y in self.book.inside(a)) or (a[1] <= x.r <= a[3] and a[2] <= x.c <= a[4] and a[0] == x.sheet):
                return False
        return bool(fx.slots(k))

    def misfit_findings(self, s, odd):
        done = set()
        for (r, c), k in sorted(odd.items()):
            if (r, c) in done:
                continue
            group, todo = [], [(r, c)]
            while todo:
                p = todo.pop()
                if p in done or odd.get(p) != k or s.cells[p].key != s.cells[r, c].key:
                    continue
                done.add(p)
                group.append(s.cells[p])
                todo += [(p[0] + 1, p[1]), (p[0], p[1] + 1), (p[0] - 1, p[1]), (p[0], p[1] - 1)]
            group.sort(key=lambda y: (y.r, y.c))
            x, wants = group[0], [self.would_be(k, y) for y in group]
            effect = sum(w - y.value for w, y in zip(wants, group)) if all(w is not None and y.is_number for w, y in zip(wants, group)) else None
            should = fx.written(k, x.r, x.c)
            if x.key is None:
                gives = "" if effect is None else " Right now it gives the same number." if abs(effect) < 1e-6 else f" The formula would give {num(wants[0])}, not {num(x.value)}." if len(group) == 1 else f" The formulas would add up to {num(abs(effect))} {'more' if effect > 0 else 'less'}."
                yield Finding("typed", group, f"{'A number was' if len(group) == 1 else 'Numbers were'} typed over what looks like a formula.{gives}",
                              "It won't change when the numbers it should depend on do.", f"If nobody chose this number on purpose, put back {should}.", effect, should)
            else:
                yield Finding("pattern", group, f"This formula isn't the same as the ones on either side of it: {x.formula}" + (f" It gives {num(x.value)}. Theirs would give {num(wants[0])}." if effect and len(group) == 1 else ""),
                              "One formula in a row or column that works differently is often a copying slip.", f"The neighbours' version would be {should}. Check which one is right.", effect, should)

    # --- totals ---
    def totals(self):
        for x in list(self.book.cells()):
            parts = self.adds(x) if x.formula else None
            if not parts or len({a[0] for a in parts}) > 1:
                continue
            down = all(a[2] == a[4] == parts[0][2] for a in parts)
            if not down and not all(a[1] == a[3] == parts[0][1] for a in parts):
                continue
            if sum(a[3] - a[1] + a[4] - a[2] + 1 for a in parts) < 2 or any(a[0] == x.sheet and a[1] <= x.r <= a[3] and a[2] <= x.c <= a[4] for a in parts):
                continue
            if self.running(x, parts, down):
                continue
            yield from self.repeated(x, parts)
            yield from self.missed(x, parts, down)

    def running(self, x, parts, down):
        """A year-so-far or last-three-months column: each cell adds a different stretch of the same line."""
        if parts[0][0] != x.sheet or (x.c == parts[0][2] if down else x.r == parts[0][1]):
            return False
        beside = [self.book.get(x.sheet, x.r + down * w, x.c + (not down) * w) for w in (1, -1)]
        return any(own and len(own) == len(parts) and own != parts and all((a[2], a[4]) == (b[2], b[4]) if down else (a[1], a[3]) == (b[1], b[3]) for a, b in zip(own, parts))
                   for y in beside if y and y.formula for own in [self.adds(y)])

    def repeated(self, x, parts):
        inside = [y for a in parts for y in self.book.inside(a)]
        ids = Counter((y.r, y.c) for y in inside)
        twice = [y for y in {(y.r, y.c): y for y in inside}.values() if ids[y.r, y.c] > 1]
        name = parts[0][0]
        for y in inside:
            own = self.adds(y) if y.formula else None
            if own and not ("SUBTOTAL" in y.key and "SUBTOTAL" in x.key) and all(a[0] == name for a in own):
                leaves = [z for a in own for z in self.book.inside(a) if z is not y]
                if len(leaves) > 1 and all((z.r, z.c) in ids for z in leaves):
                    twice.append(y)
        if twice:
            effect = sum(y.value for y in twice if y.is_number)
            names = self.row_name(twice[0]) if len(twice) == 1 else ""
            yield Finding("total", [x], f"This total adds {places(twice)}{f' ({names})' if names else ''} as well as the rows already inside {'it' if len(twice) == 1 else 'them'}, so {num(abs(effect))} is counted twice.",
                          "A total that repeats part of its rows is too high.", f"Its formula is {x.formula}. Leave the subtotal{'s' if len(twice) > 1 else ''} out, or add only the subtotals.", -effect, None, twice)

    def missed(self, x, parts, down):
        name, s = parts[0][0], self.book.sheets[parts[0][0]]
        fixed = parts[0][2] if down else parts[0][1]
        get = lambda p: s.cells.get((p, fixed) if down else (fixed, p))
        spans = [(a[1], a[3]) if down else (a[2], a[4]) for a in parts]
        members = {p for lo, hi in spans for p in range(lo, min(hi, s.max_r if down else s.max_c) + 1)}
        if not members:
            return
        lo, hi, size = min(members), max(members), len(members)
        here = (x.r if down else x.c) if x.sheet == name and (x.c if down else x.r) == fixed else None
        kinds = Counter(self.kind(get(p), down) for p in members if get(p))
        usual = kinds.most_common(1)[0][0] if kinds else None

        def counts(y):
            if y is None or not y.is_number or y.is_date:
                return False
            own = [a for a in self.book.areas(y) if a[0] == name] if y.formula else []
            if any(a[2] <= fixed <= a[4] and a[1] <= y.r - 1 and a[3] >= lo if down else a[1] <= fixed <= a[3] and a[2] <= y.c - 1 and a[4] >= lo for a in own) and self.reads_line(own, members, fixed, down):
                return False      # worked out from the rows themselves: a subtotal, a tax line, an average
            if "%" in y.fmt and usual != "%" or self.kind(y, down) != usual:
                return False
            if self.year_heading(y):
                return False
            return not LEFT_OUT.search(self.row_name(y) if down else self.column_name(y))
        section = lambda y: y and y.formula and any(a[1:3] != a[3:5] and (a[2] == a[4] if down else a[1] == a[3]) for a in self.adds(y) or ())
        gap = []
        if len(spans) >= 2 and all(a == b for a, b in spans):
            tops = [get(p) for p in sorted(members)]
            if all(y and y.formula and self.adds(y) for y in tops):
                last = here if here and here > hi else hi + 1
                gap = [y for y in map(get, range(lo + 1, last)) if y and (y.r if down else y.c) not in members and y.formula and self.adds(y) and self.alike(y.key, tops[0].key) and counts(y)]
                gap = [y for y in gap if not any((a[1] if down else a[2]) <= p <= (a[3] if down else a[4]) for a in self.adds(y) for p in members)]
            elif size >= 3 and size >= .7 * (hi - lo + 1):
                gap = [y for p in range(lo, hi) if p not in members for y in [get(p)] if counts(y)]
        elif len(spans) == 1:
            end = here if here and here > hi else None
            p, blanks = hi + 1, 0
            while (end is None and get(p) is not None) or (end is not None and p < end):
                y = get(p)
                if counts(y) and not (down and section(y)):
                    gap.append(y)
                elif end is None or (y and y.formula and self.adds(y)):
                    break
                p += 1
            p, first = lo - 1, []
            while p > 0 and p != here and counts(get(p)) and not (down and section(get(p))):
                first.append(get(p))
                p -= 1
            gap = first[::-1] + gap
        gap = [y for y in gap if not self.counted_elsewhere(y, x, members, down) and not self.set_against(y, x, down)]
        if not gap or len(gap) > max(2, size // 2):
            return
        effect = sum(y.value for y in gap)
        what = ", ".join(dict.fromkeys(n for n in ((self.row_name(y) if down else self.column_name(y)) for y in gap[:3]) if n))
        yield Finding("total", [x], f"This total leaves out {places(gap)}{f' ({what})' if what else ''}, worth {num(effect)}.",
                      "Rows added at the edge of a list are often missed by the total.", f"Its formula is {x.formula}. If {'that belongs' if len(gap) == 1 else 'those belong'} in the total, widen the range.", effect, None, gap)

    def set_against(self, y, x, down):
        """Income above a total of costs: a result that subtracts one from the other, here or in the next column, shows they're meant to be apart."""
        for w in (0, 1, -1):
            a, b = ({id(z): z for z in self.trace.single.get((t.sheet, t.r + (not down) * w, t.c + down * w), ())} for t in (y, x))
            for z in (a[i] for i in a if i in b):
                signs = {n[1] for n, _ in walk(parse(z.key)) if n[0] == "op"}
                if "-" in signs and "/" not in signs:
                    return True
        return False

    def kind(self, y, down):
        """In a column: percent or not. Across a row: months, weekdays and so on, so a rate beside Monday isn't mistaken for a day."""
        if down:
            return "%" if "%" in y.fmt else "n"
        h = self.column_cell(y)
        if h is None:
            return y       # equal to nothing else
        if h.is_date:
            return "date"
        if h.is_number:
            return "year"
        m = IN_ORDER.fullmatch(h.value.strip())
        return next(k for k, v in m.groupdict().items() if v) if m else y

    @staticmethod
    def reads_line(areas, members, fixed, down):
        return any((a[2] <= fixed <= a[4] if down else a[1] <= fixed <= a[3]) and any((a[1] if down else a[2]) <= p <= (a[3] if down else a[4]) for p in members) for a in areas)

    def counted_elsewhere(self, y, x, members, down):
        """A second total beside this one that covers the cell: two halves of a list, each with its own total."""
        for z in self.trace.readers(y.sheet, y.r, y.c):
            own = self.adds(z) if z is not x else None
            if own and all(a[0] == y.sheet and ((a[2] == a[4] == y.c) if down else (a[1] == a[3] == y.r)) for a in own) and not self.reads_line(own, members, y.c if down else y.r, down):
                return True
        return False

    # --- cells that hold the wrong kind of thing ---
    def text_numbers(self):
        for s in self.book.sheets.values():
            found = defaultdict(list)
            for (r, c), x in sorted(s.cells.items()):
                if x.formula is None and isinstance(x.value, str) and TEXT_NUMBER.fullmatch(x.value.replace("\u00a0", " ").strip()) and self.goes_into_sum(x):
                    heading = self.column_cell(x) is None and not any((q, c) in s.cells and s.cells[q, c].is_number for q in range(1, r))
                    if not heading:
                        found[c].append(x)
            for cells in found.values():
                worth = sum(self.text_value(x.value) for x in cells)
                yield Finding("text", cells, f"{'This looks like a number but is' if len(cells) == 1 else f'These {len(cells)} cells look like numbers but are'} stored as text{f': “{cells[0].value}”' if len(cells) == 1 else ''}. Sums skip {'it' if len(cells) == 1 else 'them'}, so {num(abs(worth))} is missing.",
                              "Excel's SUM ignores text without saying so.", "Retype it, or use Excel's Convert to Number.", worth)

    @staticmethod
    def text_value(t):
        v = float(re.sub(r"[^\d.]", "", t) or 0) / (100 if "%" in t else 1)
        return -v if "-" in t or "(" in t else v

    def errors(self):
        groups = defaultdict(list)
        for x in self.book.cells():
            broken = x.key and "#REF!" in x.key
            if (x.is_error or broken) and x.key != "NA()":
                if broken or not any(y.is_error for a in self.book.areas(x) for y in self.book.inside(a)):
                    groups[x.sheet, x.value if x.is_error else "#REF!", x.key or (x.r, x.c)].append(x)
        says = {"#DIV/0!": "a division by zero or by an empty cell", "#N/A": "a lookup that found nothing", "#REF!": "a reference to cells that were deleted", "#NAME?": "a misspelled function or name", "#VALUE!": "text where a number was needed"}
        for (_, v, _), cells in groups.items():
            shown = [y for y in self.trace.reach(cells)[0] if y.is_error]
            hides = "" if cells[0].is_error else " The formula hides it, so no error shows."
            yield Finding("error", cells, f"{v}: {says.get(v, 'something Excel could not work out')}.{hides}" + (f" It spreads to {len(shown)} more cell{'s' if len(shown) > 1 else ''}." if shown else ""),
                          "Every formula that reads an error shows an error too, unless it's written to hide it.", f"Fix it here first{'' if not shown else ', and the others clear up by themselves'}." + (f" The formula is {cells[0].formula}" if cells[0].formula else ""))

    def dates(self):
        for s in self.book.sheets.values():
            columns = defaultdict(list)
            for (r, c), x in sorted(s.cells.items()):
                if x.formula is None:
                    columns[c].append(x)
            for col in columns.values():
                text = [x for x in col if isinstance(x.value, str) and TEXT_DATE.fullmatch(x.value.strip())]
                real = [x for x in col if isinstance(x.value, date)]
                if not text or not (len(real) >= 3 or len(text) >= 3) or len(text) + len(real) < .6 * len(col):
                    continue
                first = [TEXT_DATE.fullmatch(x.value.strip()).groups()[:2] for x in text]
                day, month = (sum(int(a[i]) > 12 for a in first if a[0]) for i in (0, 1))
                if day and month:
                    more = " Some have the day first and some the month first."
                elif real and (day or month):
                    more = f" {'It only makes' if len(text) == 1 else 'They only make'} sense with the {'day' if day else 'month'} first, so the real dates in this column may have had day and month swapped when they came in."
                else:
                    more = ""
                yield Finding("dates", text, f"{len(text)} date{'s are' if len(text) > 1 else ' is'} stored as text ({text[0].value.strip()}{', …' if len(text) > 1 else ''})" + (f", beside {len(real)} real dates." if real else ".") + more,
                              "Text dates sort in the wrong place, and formulas that compare dates skip them.", "Retype them as dates, and check the day and month against the source.")

    def units(self):
        for s in self.book.sheets.values():
            seen = set()
            for down in (True, False):
                for line in self.lines(s, down).values():
                    run = []
                    for x in line + [None]:
                        if x and (not run or (x.r - run[-1].r if down else x.c - run[-1].c) == 1):
                            run.append(x)
                            continue
                        for f in self.unit_run(run, down) if len(run) >= 4 else ():
                            if not seen & {(y.r, y.c) for y in f.cells}:
                                seen |= {(y.r, y.c) for y in f.cells}
                                yield f
                        run = [x]

    def unit_run(self, run, down):
        typed = [x for x in run if x.typed and x.value]
        name = (self.column_name(run[0]) if down else self.row_name(run[0]))
        for x in typed if len(typed) >= 4 else ():
            if not (PERCENT.search(name) or "%" in x.fmt and (down or sum("%" in y.fmt for y in typed) > len(typed) / 2)):
                continue
            rest = sorted(abs(y.value) for y in typed if y is not x)
            fractions, v, mid = [sum(y <= k for y in rest) / len(rest) for k in (1.5, 1)], abs(x.value), median(rest)
            if fractions[0] >= .75 and v >= 1 and v / mid >= 15 and rest[0] / 3 <= v / 100 <= rest[-1] * 3 or fractions[1] <= .25 and v < 1 and mid / v >= 15 and rest[0] / 3 <= v * 100 <= rest[-1] * 3:
                yield Finding("units", [x], f"{num(x.value)} sits among numbers like {num(mid)}. One is written as a percentage and the other as a fraction.",
                              "Read as a fraction, 5 means 500%.", f"Should this be {num(x.value / 100 if v >= 1 else x.value * 100)}?")
        if down:
            units = Counter(u for u in map(unit, run) if u)
            if len(units) > 1:
                usual = units.most_common(1)[0][0]
                other = [x for x in run if unit(x) and unit(x) != usual]
                if self.goes_into_sum(other[0]):
                    yield Finding("units", other, f"Shown in {unit(other[0])}, in a column that's mostly in {usual}, and added to the same total.", "Adding two currencies or units gives a number that means nothing.", "Convert it first, or give it its own column.")

    # --- how formulas reach out ---
    def links(self):
        groups = defaultdict(list)
        for x in self.book.cells():
            for n in {re.match(r"\[(\d+)\]", k[0])[1] for k in fx.slots(x.key or "") if re.match(r"\[\d+\]", k[0])}:
                groups[n].append(x)
        for n, cells in groups.items():
            file = re.split(r"[/\\]", self.book.links.get(n, "?"))[-1]
            yield Finding("links", cells, f"{len(cells)} formula{'s read' if len(cells) > 1 else ' reads'} from another workbook, {file}.", "If that file is moved, renamed or out of date, these numbers go wrong or stay old without a warning.", "Check the file still exists and is the right version. This tool didn't open it.")

    def hidden(self):
        for s in self.book.sheets.values():
            groups = defaultdict(list)
            for (r, c), x in sorted(s.cells.items()):
                if x.is_number:
                    if s.hidden:
                        groups["sheet"].append(x)
                    elif r in s.hidden_rows:
                        groups["row", r - sorted(s.hidden_rows).index(r)].append(x)
                    elif c in s.hidden_cols:
                        groups["column", c - sorted(s.hidden_cols).index(c)].append(x)
            for k, cells in groups.items():
                use = [x for x in cells[:3000] if any(self.visible(y) for y in self.trace.readers(x.sheet, x.r, x.c) if not re.search(r"SUBTOTAL\(10\d", y.key))]
                if not use:
                    continue
                if k == "sheet":
                    what = f"The sheet “{s.name}” is hidden, and visible formulas use {len(use)} of its numbers."
                else:
                    ends = sorted({x.r if k[0] == "row" else x.c for x in use})
                    names = [str(e) if k[0] == "row" else fx.letter(e) for e in ends]
                    what = f"{k[0].capitalize()}{'s' if len(names) > 1 else ''} {names[0]}{' to ' + names[-1] if len(names) > 1 else ''} {'are' if len(names) > 1 else 'is'} hidden but still {'count' if len(names) > 1 else 'counts'} in visible formulas."
                yield Finding("hidden", use, what, "Someone checking the page by eye will get a different answer.", "Unhide it and make sure it should still be included.", None)

    def visible(self, x):
        s = self.book.sheets[x.sheet]
        return not (s.hidden or x.r in s.hidden_rows or x.c in s.hidden_cols)

    def lookups(self):
        groups, sorted_as = defaultdict(list), {}
        for x in self.book.cells():
            for n, _ in walk(parse(x.key)) if x.key else ():
                if n[0] != "fn" or n[1] not in ("VLOOKUP", "HLOOKUP", "MATCH", "LOOKUP") or len(n[2]) < 2 or n[2][1][0] != "ref":
                    continue
                last = n[2][{"VLOOKUP": 3, "HLOOKUP": 3, "MATCH": 2}.get(n[1], 9):][:1]
                if last and last[0] not in (("num", 1.0), ("num", True)):
                    continue
                a = fx.at(n[2][1][1], x.r, x.c, x.sheet)
                if a[0] not in self.book.sheets:
                    continue
                a = a[:3] + ((a[1], a[4]) if n[1] == "HLOOKUP" or n[1] == "MATCH" and a[1] == a[3] else (a[3], a[2]))
                if a not in sorted_as:
                    sorted_as[a] = self.out_of_order(a)
                if sorted_as[a]:
                    groups[a, n[1], bool(last)].append(x)
        for (a, name, _), cells in groups.items():
            bad = sorted_as[a]
            yield Finding("lookup", cells, f"{name} is set to find the nearest match, which only works on a sorted list. {bad.at}{'' if a[0] == cells[0].sheet else f' on “{a[0]}”'} is out of order.",
                          "It can return another row's value without showing an error.", "For an exact match, " + ("end the formula with ,0)." if name == "MATCH" else "end the formula with ,FALSE)." if name != "LOOKUP" else "use XLOOKUP or VLOOKUP with FALSE.") + " If the nearest match is intended, sort the list.", None, None, [bad])

    def out_of_order(self, a):
        cells = [x for x in self.book.inside(a) if x.value is not None and not isinstance(x.value, bool)]
        words = [x for x in cells if isinstance(x.value, str)]
        cells = words if len(words) > len(cells) / 2 else [x for x in cells if not isinstance(x.value, str) and not isinstance(x.value, (time, timedelta))]
        tidy = lambda v: re.sub(r"[-']", "", v).lower() if isinstance(v, str) else v
        top = 1 if cells and words is cells and a[1] == 1 else 0   # a heading
        return next((y for x, y in zip(cells[top:], cells[top + 1:]) if tidy(y.plain) < tidy(x.plain)), None)

    def constants(self):
        uses = defaultdict(list)
        numbers = {}
        for x in self.book.cells():
            if not x.key:
                continue
            if x.key not in numbers:
                numbers[x.key] = set()
                for n, up in walk(parse(x.key)):
                    if n[0] == "num" and not isinstance(n[1], bool) and up and up[0] in ("op", "pct"):
                        v = n[1] / 100 if up[0] == "pct" else n[1]
                        if v not in ORDINARY and (up[0] == "pct" or up[1] in "*/" or up[1] in "+-" and v != int(v)):
                            numbers[x.key].add(v)
            for v in numbers[x.key]:
                uses[v].append(x)
        inputs = defaultdict(list)
        for x in self.book.cells():
            if x.typed and x.value in uses:
                inputs[x.value].append(x)
        for v, cells in uses.items():
            if len(cells) >= REPEATS:
                home = Counter(x.sheet for x in cells).most_common(1)[0][0]
                cells.sort(key=lambda x: x.sheet != home)
                has = inputs[v]
                spots = ", ".join(x.at + ("" if x.sheet == home else f" on “{x.sheet}”") for x in has[:3])
                yield Finding("constant", cells, f"The number {num(v)} is typed into {len(cells)} separate formulas." + (f" It's also in {spots}. If one of those is the same rate, the formulas should read it from there." if has else ""),
                              "When it changes, every one has to be found and edited. Missing one is easy.", "Put it in one labelled cell and point the formulas there.")

    def stale(self):
        found = defaultdict(list)
        for x in self.book.cells():
            if not x.formula:
                continue
            self.formulas += 1
            if x.value is None:
                continue
            try:
                v = self.calc.cell(x.key, x.r, x.c, x.sheet)
            except CantSay:
                continue
            self.checked += 1
            was = x.plain
            if v is None:
                v = 0.0
            if isinstance(v, (int, float)) and isinstance(was, (int, float)):
                same = abs(v - was) <= max(1e-6, 1e-7 * abs(was))
            else:
                same = v == was
            if not same:
                found[x.sheet, x.key].append((x, v))
        for hits in found.values():
            x, v = hits[0]
            show = lambda q: num(q) if isinstance(q, (int, float)) else f"“{q}”"
            effect = v - x.plain if isinstance(v, (int, float)) and x.is_number else None
            yield Finding("stale", [h[0] for h in hits], f"The workbook shows {show(x.plain)}, but {x.formula} gives {show(v)}.", "The file was saved without recalculating, so people may be reading an old number.", "Press F9 in Excel, check that calculation is set to automatic, and save it again.", effect)

    # --- putting it together ---
    def rank(self, f):
        reached, f.whole = self.trace.reach(f.cells)
        own = {(x.sheet, x.r, x.c) for x in f.cells}
        f.feeds = sum((x.sheet, x.r, x.c) not in own for x in reached)
        f.ends = [x for x in {id(x): x for x in f.cells + reached}.values() if self.trace.is_end(x)][:200]
        sizes = [abs(x.value) for x in f.cells + reached if x.is_number and x.value]
        base = CHECKS[f.check][1]
        f.share = min(1.0, abs(f.effect) / max(sizes)) if f.effect is not None and sizes else 0.0      # against the largest number it feeds
        f.level = base if f.ends else max(1, base - 1)
        if base == 3 and f.effect is not None and f.share < .001:
            f.level = min(f.level, 2)
        size = f.share if f.effect is not None else 1 if f.check == "error" else .05
        return -f.level, -size, -len(f.ends), -f.feeds, f.sheet, f.cell.r, f.cell.c


def unit(x):
    t = x.fmt.split(";")[0]
    m = re.search(r"\[\$([^\]-]+)", t) or re.search(r"([$€£¥])", t) or re.search(r'"\s*([A-Za-z]{1,5})\s*"', t)
    return m[1].strip() if m else None


def look(book):
    """Every finding, most important first. Those with a note saying they're on purpose are marked, not dropped."""
    c = Checker(book)
    out, totals = [], set()
    for f in c.totals():
        out.append(f)
        totals.add((f.sheet, f.cell.r, f.cell.c))
    # Neighbouring totals that miss the same rows are one mistake
    merged = {}
    for f in out:
        merged.setdefault((f.sheet, f.cell.key, "leaves out" in f.what), []).append(f)
    out = []
    for same in merged.values():
        f = same[0]
        f.cells = [g.cell for g in same]
        if len(same) > 1:
            f.what += f" The same goes for {places(f.cells[1:])}."
            f.effect = sum(g.effect for g in same) / len(same)
        out.append(f)
    broken = list(c.errors())
    out += broken
    totals |= {(x.sheet, x.r, x.c) for f in broken for x in f.cells}
    for f in c.misfits():
        f.cells = [x for x in f.cells if (x.sheet, x.r, x.c) not in totals]
        if f.cells:
            out.append(f)
    for check in (c.text_numbers, c.lookups, c.stale, c.units, c.dates, c.links, c.hidden, c.constants):
        out += check()
    keys = {id(f): c.rank(f) for f in out}
    out.sort(key=lambda f: keys[id(f)])
    for f in out:
        if f.check in ("typed", "pattern", "total", "units"):
            f.noted = c.reason(f.cell)
    return out, c
