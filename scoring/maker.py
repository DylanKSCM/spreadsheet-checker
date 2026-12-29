"""Build made-up workbooks whose saved values are worked out here in Python, not by the checker."""
import io
import re
import zipfile
from datetime import date
from html import escape

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.packaging.relationship import Relationship
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as letter
from openpyxl.workbook.external_link.external import ExternalBook, ExternalLink

STAMP = (2026, 1, 1, 0, 0, 0)


class Bad(Exception):
    """An Excel error value, passed along as Excel does."""


def ref(r, c, fix=""):
    return ("$" if "c" in fix else "") + letter(c) + ("$" if "r" in fix else "") + str(r)


class Made:
    def __init__(self, name):
        self.name, self.cells, self.sheets, self.key, self.fine, self.links = name, {}, {}, [], [], []
        self.memo, self.frozen = {}, {}        # results so far, and results kept at an old value on purpose

    def sheet(self, name, **look):
        self.sheets[name] = {"hidden": False, "rows": set(), "cols": set(), "folded": set(), **look}
        return name

    def put(self, s, r, c, value=None, f=None, calc=None, fmt=None, note=None, bold=False):
        """A typed value, or a formula with a function that works out its result."""
        self.cells[s, r, c] = [value, f, calc, fmt, note, bold]
        self.memo = {}

    def row(self, s, r, c, values, **kw):
        for i, v in enumerate(values):
            if v is not None:
                self.put(s, r, c + i, v, **kw)

    def raw(self, s, r, c):
        if (s, r, c) in self.memo:
            v = self.memo[s, r, c]
        elif (s, r, c) in self.frozen:
            v = self.frozen[s, r, c]
        else:
            x = self.cells.get((s, r, c))
            if x is None:
                return None
            if x[1] is None:
                if x[0] == "#N/A":
                    raise Bad(x[0])
                return x[0]
            try:
                v = x[2]()
            except Bad as e:
                v = e
            except ZeroDivisionError:
                v = Bad("#DIV/0!")
            self.memo[s, r, c] = v
        if isinstance(v, Bad):
            raise v
        return v

    def v(self, s, r, c):
        """The value used in arithmetic."""
        x = self.raw(s, r, c)
        if isinstance(x, str):
            return float(x.replace(",", "").strip())
        return x or 0

    def add(self, s, r1, c1, r2, c2):
        """What SUM gives: text is skipped."""
        return sum(x for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) for x in [self.raw(s, r, c)] if isinstance(x, (int, float)))

    def total(self, s, r, c, r1, c1, r2, c2, of=None, **kw):
        of = of or s
        q = "" if of == s else (f"'{of}'!" if " " in of else f"{of}!")
        self.put(s, r, c, f=f"=SUM({q}{ref(r1, c1)}:{ref(r2, c2)})", calc=lambda: self.add(of, r1, c1, r2, c2), **kw)

    def planted(self, check, s, spots, about=""):
        self.key.append((check, s, {f"{letter(c)}{r}" for r, c in spots}, about))

    def freeze(self, s, r, c, v):
        """Save an old result that the formula no longer gives."""
        self.frozen[s, r, c] = v
        self.memo = {}

    def link(self, target):
        x = ExternalLink(externalBook=ExternalBook(id="rId1"))
        x.file_link = Relationship(type="externalLinkPath", Id="rId1", Target=target, TargetMode="External")
        self.links.append(x)
        return len(self.links)

    def save(self, path):
        wb = Workbook()
        wb.remove(wb.active)
        for n, look in self.sheets.items():
            ws = wb.create_sheet(n)
            ws.sheet_state = "hidden" if look["hidden"] else "visible"
            for r in look["rows"]:
                ws.row_dimensions[r].hidden = True
            for r in look["folded"]:
                ws.row_dimensions[r].hidden, ws.row_dimensions[r].outlineLevel = True, 1
            for c in look["cols"]:
                ws.column_dimensions[letter(c)].hidden = True
        for (s, r, c), (value, f, _, fmt, note, bold) in self.cells.items():
            x = wb[s].cell(r, c, f or value)
            if fmt or isinstance(value, date):
                x.number_format = fmt or "yyyy-mm-dd"
            if note:
                x.comment = Comment(note, "budget owner")
            if bold:
                x.font = Font(bold=True)
        wb._external_links = self.links
        plain, out = io.BytesIO(), io.BytesIO()
        wb.save(plain)
        with zipfile.ZipFile(plain) as a, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as b:
            for p in a.namelist():
                data = a.read(p)
                m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", p)
                if m:
                    data = self.with_results(data.decode(), list(self.sheets)[int(m[1]) - 1]).encode()
                if p == "docProps/core.xml":
                    data = re.sub(rb"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ", b"2026-01-01T00:00:00Z", data)
                b.writestr(zipfile.ZipInfo(p, STAMP), data, zipfile.ZIP_DEFLATED)
        path.write_bytes(out.getvalue())

    def with_results(self, xml, s):
        """openpyxl writes formulas without results, so add them the way Excel saves them."""
        at = {f"{letter(c)}{r}": (r, c) for (n, r, c) in self.cells if n == s}

        def one(m):
            try:
                v, kind = self.raw(s, *at[m[1]]), ""
            except Bad as e:
                v, kind = str(e), ' t="e"'
            if isinstance(v, bool):
                v, kind = int(v), ' t="b"'
            elif isinstance(v, str) and not kind:
                kind = ' t="str"'
            elif isinstance(v, date):
                v = (v - date(1899, 12, 30)).days
            return f'<c r="{m[1]}"{m[2] or ""}{kind}>{m[3]}<v>{escape(str(v)) if isinstance(v, str) else repr(v)}</v></c>'
        return re.sub(r'<c r="([A-Z]+\d+)"( s="\d+")?>(<f>.*?</f>)<v ?(?:/>|></v>)</c>', one, xml)
