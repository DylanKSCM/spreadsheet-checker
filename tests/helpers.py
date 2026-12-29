"""Small workbooks for the tests, written as {cell: value} and {cell: (formula, saved result)}."""
import tempfile
import zipfile
from pathlib import Path

from checker.book import load
from checker.checks import look
from scoring.maker import Made
from scoring.unseen_set import rc


def save(path, sheets, look_of=None, notes=None, fmts=None, links=()):
    m = Made("test")
    for t in links:
        m.link(t)
    for s, cells in sheets.items():
        m.sheet(s, **(look_of or {}).get(s, {}))
        for a, v in cells.items():
            kw = {"note": (notes or {}).get(a), "fmt": (fmts or {}).get(a)}
            m.put(s, *rc(a), f=v[0], calc=lambda v=v: v[1], **kw) if isinstance(v, tuple) else m.put(s, *rc(a), v, **kw)
    m.save(path)
    return path


def check(cells, **kw):
    """The findings for one workbook, as (check, where), plus the findings themselves."""
    sheets = cells if any(isinstance(v, dict) for v in cells.values()) else {"Sheet1": cells}
    with tempfile.TemporaryDirectory() as t:
        found, c = look(load(save(Path(t) / "t.xlsx", sheets, **kw)))
    return [(f.check, f.where) for f in found if not f.noted], found, c


def column(letter, first, values):
    return {f"{letter}{first + i}": v for i, v in enumerate(values) if v is not None}


def repack(src, dst, change=None, extra=None):
    """Copy a workbook, changing or adding parts."""
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as b:
        for n in a.namelist():
            data = a.read(n)
            b.writestr(n, change(n, data) if change else data)
        for n, data in (extra or {}).items():
            b.writestr(n, data)
    return dst
