"""Open a workbook as data only: size limits first, then every filled cell with its formula and its saved value."""
import io
import re
import warnings
import zipfile
from datetime import date, datetime, time, timedelta
from pathlib import Path
from urllib.parse import unquote

import openpyxl
from openpyxl.utils import get_column_letter as letter
from openpyxl.utils import range_boundaries
from openpyxl.utils.datetime import to_excel

from . import formula

MAX_FILE = 60_000_000      # bytes on disk
MAX_OPENED = 250_000_000   # bytes once unzipped: a small file that unpacks to more than this is refused
MAX_CELLS = 400_000        # filled cells; formatted-but-empty ones are dropped first and don't count
ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"}
CELL = re.compile(rb"<(?:\w+:)?c[ >]")
EMPTY_CELL = re.compile(rb"<(?:\w+:)?c(?: [^<>]*)?/>|<((?:\w+:)?c)(?: [^<>]*)?></\1>")
EMPTY_ROW = re.compile(rb"<(?:\w+:)?row(?: [^<>]*)?/>|<((?:\w+:)?row)(?: [^<>]*)?>\s*</\1>")


class Stop(Exception):
    """Something the person has to know, in plain words."""


class Cell:
    __slots__ = ("sheet", "r", "c", "formula", "key", "value", "fmt", "note")

    def __init__(self, sheet, r, c, value, fmt="General", text=None, key=None, note=None):
        self.sheet, self.r, self.c, self.value, self.fmt, self.formula, self.key, self.note = sheet, r, c, value, fmt, text, key, note

    @property
    def at(self):
        return f"{letter(self.c)}{self.r}"

    @property
    def is_number(self):
        return isinstance(self.value, (int, float)) and not isinstance(self.value, bool)

    @property
    def is_date(self):
        return isinstance(self.value, (date, time, timedelta))

    @property
    def is_error(self):
        return isinstance(self.value, str) and self.value in ERRORS

    @property
    def typed(self):
        return self.formula is None and self.is_number

    @property
    def plain(self):
        """The value as Excel counts it: dates become day numbers."""
        return to_excel(self.value) if self.is_date else self.value


class Sheet:
    def __init__(self, name, hidden):
        self.name, self.hidden, self.cells = name, hidden, {}
        self.hidden_rows, self.hidden_cols, self.max_r, self.max_c = set(), set(), 1, 1


class Book:
    def __init__(self, name):
        self.name, self.sheets, self.links, self.no_saved, self.untraced = name, {}, {}, 0, 0

    def get(self, sheet, r, c):
        s = self.sheets.get(sheet)
        return s.cells.get((r, c)) if s else None

    def cells(self):
        for s in self.sheets.values():
            yield from s.cells.values()

    def inside(self, area):
        """The filled cells in (sheet, r1, c1, r2, c2)."""
        name, r1, c1, r2, c2 = area
        s = self.sheets[name]
        r2, c2 = min(r2, s.max_r), min(c2, s.max_c)
        if (r2 - r1 + 1) * (c2 - c1 + 1) > len(s.cells):
            return [x for (r, c), x in sorted(s.cells.items()) if r1 <= r <= r2 and c1 <= c <= c2]
        return [s.cells[r, c] for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) in s.cells]

    def areas(self, cell):
        """Every place a formula reads from, except other workbooks."""
        return [a for a in formula.areas(cell.key, cell.r, cell.c, cell.sheet) if a[0] in self.sheets] if cell.key else []


def slim(path, max_opened, max_cells):
    """Check the package, then copy only what's needed: no macros, pictures or empty formatted cells."""
    try:
        size = path.stat().st_size
        with open(path, "rb") as f:
            head = f.read(8)
    except OSError:
        raise Stop("The file couldn't be opened. Check the name, and close it in Excel if it's open there.")
    if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise Stop("This is either protected with a password or in the old .xls format. Open it in Excel, remove the password, and save it as .xlsx.")
    if size > MAX_FILE:
        raise Stop(f"The file is {size / 1e6:.0f} MB. The limit is {MAX_FILE / 1e6:.0f} MB.")
    links, out, filled = {}, io.BytesIO(), 0
    try:
        with zipfile.ZipFile(path) as z, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as new:
            parts = z.infolist()
            # zipfile never unpacks more than a part's stated size, so the stated sizes are a real limit
            opened = sum(p.file_size for p in parts)
            if opened > max_opened or len(parts) > 5000:
                raise Stop(f"The file unpacks to {opened / 1e6:,.0f} MB in {len(parts):,} parts, which is more than this tool will open.")
            if "xl/workbook.xml" not in z.namelist():
                raise Stop("This isn't an Excel workbook (.xlsx or .xlsm)." + (" The .xlsb format can't be read. Save it as .xlsx." if "xl/workbook.bin" in z.namelist() else ""))
            for p in parts:
                if p.flag_bits & 1:
                    raise Stop("The file is protected with a password. Save a copy without one.")
                if not p.filename.lower().endswith((".xml", ".rels")):
                    continue
                data = z.read(p)
                flat = data.replace(b"\0", b"")[:200_000] if b"\0" in data[:200] else data
                if b"<!DOCTYPE" in flat or b"<!ENTITY" in flat:
                    raise Stop("The file has hidden definitions that Excel never writes, so it wasn't opened.")
                if re.search(r"externalLinks/_rels/externalLink(\d+)\.xml", p.filename):
                    target = re.search(rb'Target="([^"]*)"', data)
                    links[re.search(r"(\d+)\.xml", p.filename)[1]] = unquote(target[1].decode("utf-8", "replace")) if target else "?"
                if "/worksheets/" in p.filename and p.filename.endswith(".xml"):
                    data = EMPTY_ROW.sub(b"", EMPTY_CELL.sub(b"", data))
                    filled += len(CELL.findall(data))
                    if filled > max_cells:
                        raise Stop(f"The workbook has more than {max_cells:,} filled cells, which is the limit. Try a copy with only the sheets you rely on.")
                new.writestr(p.filename, data)
    except (zipfile.BadZipFile, EOFError, NotImplementedError, zipfile.zlib.error):
        raise Stop("The file is damaged, or isn't an Excel workbook.")
    return out, links


def spans(book_xl):
    """Named ranges and tables, as plain references a formula could have used instead."""
    names, tables = {}, {}
    for ws in book_xl.worksheets:
        for t in ws.tables.values():
            c1, r1, c2, r2 = range_boundaries(t.ref)
            top, end = r1 + (t.headerRowCount if t.headerRowCount is not None else 1), r2 - (t.totalsRowCount or 0)
            tables[t.displayName.lower()] = (ws.title, top, end, c1, c2, {x.name.lower(): c1 + i for i, x in enumerate(t.tableColumns)})
    for name, d in book_xl.defined_names.items():
        if d.attr_text and re.fullmatch(r"('(?:[^']|'')+'|[\w.]+)!\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?", d.attr_text):
            names[name.lower()] = d.attr_text
    return names, tables


def load(path, max_opened=MAX_OPENED, max_cells=MAX_CELLS):
    path = Path(path)
    if path.suffix.lower() == ".xls":
        raise Stop("This is the old .xls format. Open it in Excel and save it as .xlsx.")
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise Stop("Only .xlsx and .xlsm files can be checked.")
    data, links = slim(path, max_opened, max_cells)
    book = Book(path.name)
    book.links = links
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            source, saved = (openpyxl.load_workbook(data, data_only=d, keep_links=False) for d in (False, True))
            names, tables = spans(source)
            for ws in source.worksheets:
                read_sheet(book, ws, saved[ws.title], names, tables)
    except Stop:
        raise
    except Exception as e:  # openpyxl raises many kinds for a malformed file
        raise Stop(f"The workbook couldn't be read ({type(e).__name__}). Opening it in Excel and saving a fresh copy may help.")
    if not any(s.cells for s in book.sheets.values()):
        raise Stop("The workbook has no filled cells.")
    return book


def read_sheet(book, ws, saved, names, tables):
    s = book.sheets[ws.title] = Sheet(ws.title, ws.sheet_state != "visible")
    values = saved._cells
    for (r, c), x in ws._cells.items():
        value, text = x.value, None
        if x.data_type == "f" or hasattr(value, "ref"):
            text = getattr(value, "text", value)
            if not isinstance(text, str):   # a what-if data table
                continue
            text = text if text.startswith("=") else "=" + text
            value = values[r, c].value if (r, c) in values else None
            book.no_saved += value is None
        note = x.comment.text if x.comment else None
        if value is None and text is None and not note:
            continue
        key = formula.relative(text, r, c, names, tables) if text else None
        s.cells[r, c] = Cell(ws.title, r, c, value, x.number_format or "General", text, key, note)
        s.max_r, s.max_c = max(s.max_r, r), max(s.max_c, c)
    # Rows folded under a visible + button don't count as hidden: the reader can see something is there
    s.hidden_rows = {r for r, d in ws.row_dimensions.items() if d.hidden and not d.outlineLevel}
    for d in ws.column_dimensions.values():
        if d.hidden and not d.outlineLevel:
            s.hidden_cols |= set(range(d.min, min(d.max, s.max_c) + 1))
