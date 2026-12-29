"""The page and the list. Both treat everything from the workbook as plain text."""
import csv
import re
from datetime import date, datetime
from html import escape
from pathlib import Path

from .checks import CHECKS, num
from .formula import KNOWN, letter

PAGE = Path(__file__).resolve().parent / "page"
LEVEL = {3: "Check first", 2: "Worth a look", 1: "Good to know"}
SHOWN = 60       # findings per sheet on the page; the list has them all


def safe(v):
    """Text that Excel can't take for a formula, in any column separator it might split on."""
    s = re.sub(r"[\x00-\x1f\u2028\u2029]+", " ", str(v)).strip()
    s = re.sub(r"(;[\s\"']*)([=+\-@\uff1d\uff0b\uff0d\uff20])", r"\1'\2", s)
    return "'" + s if s[:1] and s[0] in "=+-@\uff1d\uff0b\uff0d\uff20" else s


def e(v, most=400):
    s = str(v)
    return escape(s if len(s) <= most else s[:most - 1] + "…")


def many(n, one, more=None):
    return f"{n:,} {one if n == 1 else more or one + 's'}"


def shown(x):
    v = x.value
    if v is None:
        return "?" if x.formula else ""
    if isinstance(v, bool):
        return str(v).upper()
    if isinstance(v, (int, float)):
        return f"{v * 100:,.4g}%" if "%" in x.fmt else num(v)
    if isinstance(v, (date, datetime)):
        return f"{v.day} {v:%b %Y}"
    return str(v)


def effect(f, c):
    """One line on how far this goes."""
    if not f.ends:
        return "No formula depends on this." if not f.feeds else f"{many(f.feeds, 'cell depends', 'cells depend')} on it."
    itself = [x for x in f.ends if any(x is y for y in f.cells)]
    names = []
    for x in f.ends:
        n = c.label(x) or x.at
        if n not in names and x not in itself:
            names.append(n if x.sheet == f.sheet else f"{n} on {x.sheet}")
    if not f.feeds:
        return "Nothing else uses it: it's a final number itself."
    n = len(f.ends) - len(itself)
    return f"{'' if f.whole else 'At least '}{many(f.feeds, 'cell depends', 'cells depend')} on it" + (f", including {many(n, 'final number')}: {'; '.join(names[:3])}{' and others' if len(names) > 3 else ''}." if names else ".")


def picture(f, c):
    """A few rows and columns around the cell, so it can be recognised."""
    x, s = f.cell, c.book.sheets[f.sheet]
    also = {(y.r, y.c) for y in f.also if y.sheet == f.sheet}
    marked = {(y.r, y.c) for y in f.cells}
    rows, cols = set(range(x.r - 2, x.r + 3)), set(range(x.c - 2, x.c + 3))
    for r, k in sorted(also)[:4]:
        rows |= {r - 1, r, r + 1}
        cols |= {k}
    head = c.column_cell(x)
    rows |= {head.r} if head else set()
    cols |= {next((k for k in range(1, x.c) if (x.r, k) in s.cells), x.c)}
    rows = [r for r in sorted(rows) if 0 < r <= s.max_r]
    cols = [k for k in sorted(cols) if 0 < k <= s.max_c]
    out = ["<div class='tw grid'><table><thead><tr><th></th>" + "".join(f"<th>{letter(k)}</th>" for k in cols) + "</tr></thead><tbody>"]
    for i, r in enumerate(rows):
        gap = " class='gap'" if i and r - rows[i - 1] > 1 else ""
        out.append(f"<tr{gap}><th>{r}</th>")
        for k in cols:
            y = s.cells.get((r, k))
            css = [n for n, on in (("hit", (r, k) in marked), ("also", (r, k) in also), ("n", y and (y.is_number or y.is_date)), ("fx", y and y.formula)) if on]
            out.append(f"<td{' class=' + chr(39) + ' '.join(css) + chr(39) if css else ''}>{e(shown(y), 26) if y else ''}</td>")
        out.append("</tr>")
    return "".join(out) + "</tbody></table></div>"


def card(f, c, n):
    name = c.label(f.cell)
    head = f"<span class='pill l{1 if f.noted else f.level}'>{'Has a note' if f.noted else LEVEL[f.level]}</span> <b>{e(f.where)}</b> {e(CHECKS[f.check][0])}" + (f" <span>{e(name, 90)}</span>" if name else "")
    note = f"<p class='note'>The sheet has a note about it: “{e(f.noted, 200)}”</p>" if f.noted else ""
    return (f"<details id='f{n}'{' open' if f.level == 3 and not f.noted else ''}><summary>{head}</summary><div class='two'><div>{note}<p>{e(f.what)}</p><p class='why'>{e(f.why)}</p>"
            f"<p><b>What to look at:</b> {e(f.look)}</p><p class='why'><b>Reach:</b> {e(effect(f, c))}</p></div>{picture(f, c)}</div></details>")


def tile(name, value, more):
    return f"<div class='cd cc'><div class='cl'>{name}</div><div class='cv'>{value}</div><p class='cg'>{more}</p></div>"


def body(book, found, c):
    real, noted = [f for f in found if not f.noted], [f for f in found if f.noted]
    number = {id(f): i for i, f in enumerate(found, 1)}
    count = {k: sum(f.level == k for f in real) for k in LEVEL}
    touched = {(x.sheet, x.r, x.c) for f in real if f.level > 1 for x in f.ends}
    ends = sum(c.trace.is_end(x) for x in book.cells() if x.formula)
    out = ["<div class='c4g'>", tile("Check first", count[3], "could change a number people read"), tile("Worth a look", count[2], "smaller, or feeds less"),
           tile("Good to know", count[1], "not wrong in itself"), tile("Final numbers affected", f"{len(touched):,} of {ends:,}", "final means no other formula uses it"), "</div>"]
    if not count[3] and not count[2]:
        out.append("<section class='cd'><h2>Nothing that looks like a mistake</h2><p class='sum'>That isn't proof the workbook is right. It means none of the checks below found anything.</p></section>")
    elif len(real) > 3:
        rows = "".join(f"<li><a href='#f{number[id(f)]}'>{e(f.sheet)}, {e(f.where)}</a> <span>{e(f.what, 170)}</span></li>" for f in real[:5])
        out.append(f"<section class='cd'><h2>Start here</h2><p class='sum'>Roughly in order of how much they could change the final numbers.</p><ol class='top'>{rows}</ol></section>")
    for sheet in dict.fromkeys(f.sheet for f in real):
        here = [f for f in real if f.sheet == sheet]
        more = f"<p class='sum'>{len(here) - SHOWN:,} more are in the list.</p>" if len(here) > SHOWN else ""
        out.append(f"<section class='cd'><h2>{e(sheet)} <span class='sub'>{many(len(here), 'finding')}</span></h2>" + "".join(card(f, c, number[id(f)]) for f in here[:SHOWN]) + more + "</section>")
    if noted:
        out.append("<section class='cd'><h2>Probably on purpose</h2><p class='sum'>These break a pattern, but a note beside them suggests somebody meant it.</p>" + "".join(card(f, c, number[id(f)]) for f in noted[:SHOWN]) + "</section>")
    facts = [f"{many(len(book.sheets), 'sheet')}, {many(sum(len(s.cells) for s in book.sheets.values()), 'filled cell')} and {many(c.formulas, 'formula')} were read.",
             f"{many(c.checked, 'formula was', 'formulas were')} worked out again and compared with the saved result. That covers + − × ÷ ^ %, comparisons, {KNOWN}. Formulas using anything else weren't recalculated."]
    if book.no_saved:
        facts.append(f"{many(book.no_saved, 'formula has', 'formulas have')} no saved result, so checks that need a value skipped them. Open the workbook in Excel and save it to fix that.")
    if c.trace.left <= 0 or c.calc.left <= 0:
        facts.append("The workbook is large enough that some tracing or recalculating stopped early.")
    facts.append("Macros weren't run, and other workbooks weren't opened.")
    out.append("<section class='cd'><h2>What was checked</h2><ul class='notes'>" + "".join(f"<li>{e(t)}</li>" for t in facts) + "</ul></section>")
    return "".join(out)


def write(book, found, c, folder):
    folder.mkdir(parents=True, exist_ok=True)
    stem = Path(book.name).stem
    page, sheet = folder / f"{stem}.report.html", folder / f"{stem}.findings.csv"
    kit = lambda n: (PAGE / "kit" / n).read_text(encoding="utf-8")
    html = (PAGE / "template.html").read_text(encoding="utf-8")
    for mark, text in (("/*KIT_CSS*/", kit("brand.css") + kit("dashboard.css") + kit("glass-motion.css")), ("/*KIT_JS*/", kit("motion.js")), ("<!--NAME-->", e(book.name)), ("<!--BODY-->", body(book, found, c))):
        html = html.replace(mark, text)
    page.write_text(html, encoding="utf-8", newline="\n")
    with open(sheet, "w", encoding="utf-8-sig", newline="") as out:
        w = csv.writer(out, quoting=csv.QUOTE_ALL)
        w.writerow(["Order", "How important", "Sheet", "Cells", "Label", "Finding", "What's wrong", "Why it matters", "What to look at", "Cells that depend on it", "Final numbers affected", "Formula now", "Formula expected", "Note in the sheet"])
        for i, f in enumerate(found, 1):
            row = [i, "Probably on purpose" if f.noted else LEVEL[f.level], f.sheet, f.where, c.label(f.cell), CHECKS[f.check][0], f.what, f.why, f.look, f.feeds, len(f.ends), f.cell.formula or "", f.expected or "", f.noted or ""]
            w.writerow([safe(v) for v in row])
    return page, sheet
