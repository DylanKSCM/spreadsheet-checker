import contextlib
import csv
import io
import re
import tempfile
import time
import unittest
import zipfile
from pathlib import Path

import run
from checker import book, report
from checker.book import Stop, load
from checker.checks import look
from tests.helpers import repack, save

SIMPLE = {"S": {"A1": 1, "A2": 2, "A3": ("=SUM(A1:A2)", 3)}}


class Files(unittest.TestCase):
    def setUp(self):
        t = tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.dir = Path(t.name)
        self.good = save(self.dir / "good.xlsx", SIMPLE)

    def stops(self, path, words, **kw):
        with self.assertRaises(Stop) as e:
            load(path, **kw)
        self.assertIn(words, str(e.exception))

    def test_refusals(self):
        def file(name, data):
            (self.dir / name).write_bytes(data)
            return self.dir / name
        self.stops(file("old.xls", b"x"), "old .xls format")
        self.stops(file("locked.xlsx", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"0" * 600), "password")
        self.stops(file("not.xlsx", b"hello"), "damaged")
        self.stops(file("list.csv", b"a,b"), "Only .xlsx")
        self.stops(self.dir / "missing.xlsx", "couldn't be opened")
        with zipfile.ZipFile(self.dir / "doc.xlsx", "w") as z:
            z.writestr("word/document.xml", "<a/>")
        self.stops(self.dir / "doc.xlsx", "isn't an Excel workbook")
        self.stops(repack(self.good, self.dir / "torn.xlsx", lambda n, d: d[:200] if "sheet1" in n else d), "couldn't be read")
        self.stops(save(self.dir / "empty.xlsx", {"S": {}}), "no filled cells")

    def test_zip_bomb_is_refused_before_unpacking(self):
        bomb = repack(self.good, self.dir / "bomb.xlsx", extra={"xl/worksheets/sheet9.xml": b" " * 40_000_000})
        self.assertLess(bomb.stat().st_size, 200_000)
        start = time.time()
        self.stops(bomb, "unpacks to", max_opened=30_000_000)
        self.assertLess(time.time() - start, 1)
        self.assertLessEqual(book.MAX_OPENED, 300_000_000)

    def test_xml_bomb_is_refused(self):
        for text in (b'<!DOCTYPE x [<!ENTITY a "aaaa">]>', '<!DOCTYPE x>'.encode("utf-16")):
            self.stops(repack(self.good, self.dir / "x.xlsx", lambda n, d, text=text: text + d if "sheet1" in n else d), "hidden definitions")

    def test_cell_limit_both_sides(self):
        self.assertEqual(len(load(self.good, max_cells=3).sheets["S"].cells), 3)
        self.stops(self.good, "more than 2 filled cells", max_cells=2)

    def test_formatted_but_empty_cells_are_dropped(self):
        blank = b"".join(b'<row r="%d">' % r + b'<c r="B%d" s="0"/><c r="C%d" s="0"></c>' % (r, r) + b"</row>" for r in range(10, 60_000))
        big = repack(self.good, self.dir / "blank.xlsx", lambda n, d: d.replace(b"</sheetData>", blank + b"</sheetData>") if "sheet1" in n else d)
        start = time.time()
        b = load(big, max_cells=3)
        self.assertLess(time.time() - start, 5)
        self.assertEqual((len(b.sheets["S"].cells), b.sheets["S"].max_r), (3, 3))

    def test_macros_are_left_unread(self):
        x = repack(self.good, self.dir / "macro.xlsm", lambda n, d: d.replace(b"vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", b"vnd.ms-excel.sheet.macroEnabled.main+xml") if n == "[Content_Types].xml" else d, {"xl/vbaProject.bin": b"not really a macro"})
        self.assertEqual(len(load(x).sheets["S"].cells), 3)

    def test_formulas_shared_the_way_excel_saves_them(self):
        rows = b"".join(b'<row r="%d"><c r="A%d"><v>%d</v></c><c r="B%d"><f t="shared" si="0"%s</f><v>%d</v></c></row>' % (r, r, r, r, b' ref="B1:B5">A1*2' if r == 1 else b">", r * 2) for r in range(1, 6))
        x = repack(self.good, self.dir / "shared.xlsx", lambda n, d: re.sub(rb"<sheetData>.*</sheetData>", b"<sheetData>" + rows + b"</sheetData>", d, flags=re.S) if "sheet1" in n else d)
        s = load(x).sheets["S"]
        self.assertEqual(s.cells[4, 2].formula, "=A4*2")
        self.assertEqual(s.cells[1, 2].key, s.cells[4, 2].key)

    def test_no_saved_results(self):
        import openpyxl
        wb = openpyxl.Workbook()
        wb.active["A1"], wb.active["A2"] = 1, "=A1*2"
        wb.save(self.dir / "never_opened.xlsx")
        b = load(self.dir / "never_opened.xlsx")
        found, c = look(b)
        self.assertEqual((found, b.no_saved, c.checked), ([], 1, 0))

    def test_ten_thousand_running_totals(self):
        n = 10_000
        cells = {f"A{r}": 1 for r in range(1, n + 1)} | {f"B{r}": (f"=SUM(A$1:A{r})", r - (r >= 5)) for r in range(1, n + 1)}
        cells["A5"] = "1"
        path = save(self.dir / "running.xlsx", {"S": cells})
        start = time.time()
        found, _ = look(load(path))
        self.assertLess(time.time() - start, 20)
        self.assertEqual(found[0].check, "text")

    def test_the_workbook_is_not_changed(self):
        before = self.good.read_bytes()
        with contextlib.redirect_stdout(io.StringIO()) as out:
            code = run.main([str(self.good), str(self.dir / "missing.xlsx"), "--out", str(self.dir / "out")])
        self.assertEqual(self.good.read_bytes(), before)
        self.assertEqual(code, 2)
        self.assertIn("missing.xlsx: stopped.", out.getvalue())
        self.assertNotIn("Traceback", out.getvalue())


class Output(unittest.TestCase):
    def test_csv_cells_cannot_start_a_formula(self):
        for v in ("=1+1", "+1", "-1", "@SUM(A1)", "\t=1", "\n=1", " =1", "＝1", "a;=1", 'a;"=1', "a; -1"):
            s = report.safe(v)
            for part in re.split("[;\t\n]", s):
                self.assertNotRegex(part.strip().strip('"'), r"^[=+\-@＝]", v)
        self.assertEqual(report.safe("Rent, May"), "Rent, May")

    def test_hostile_text_stays_text(self):
        bad = '<img src=x onerror=alert(1)>'
        rows = {f"A{r}": f"{bad}{r}" for r in range(1, 8)} | {f"B{r}": r for r in range(1, 8)} | {f"C{r}": (f"=B{r}*2", r * 2) for r in range(1, 8)}
        rows["C4"] = 50
        with tempfile.TemporaryDirectory() as t:
            b = load(save(Path(t) / "x.xlsx", {"<b>S": rows}))
            found, c = look(b)
            page, sheet = report.write(b, found, c, Path(t))
            html, lines = page.read_text(encoding="utf-8"), list(csv.reader(open(sheet, encoding="utf-8-sig", newline="")))
        self.assertEqual(len(lines), 2)
        self.assertNotIn("<img", html)
        self.assertNotIn("<b>S", html)
        self.assertIn("&lt;img", html)
        self.assertFalse([v for row in lines for v in row if v[:1] in tuple("=+-@")])

    def test_demo(self):
        got = {}
        for name in ("company_budget", "company_budget_clean"):
            found, _ = look(load(run.HERE / "samples" / f"{name}.xlsx"))
            got[name] = {(f.check, f.sheet, f.cell.at) for f in found if not f.noted}
        self.assertEqual(got["company_budget_clean"], set())
        self.assertEqual(got["company_budget"], {("typed", "Sales", "G5"), ("total", "Sales", "O9"), ("lookup", "Sales", "B4"), ("units", "Assumptions", "B12"), ("dates", "Assumptions", "C3"), ("text", "Costs", "B7"),
                                                 ("pattern", "Costs", "F12"), ("hidden", "Costs", "B20"), ("links", "Costs", "B12"), ("constant", "Staff", "E2"), ("error", "Summary", "B11"), ("stale", "Summary", "B8")})

    def test_the_sample_opens_in_excel(self):
        """Excel calls a workbook damaged if a link to another workbook has no ID, or one that isn't in its list."""
        with zipfile.ZipFile(Path(run.__file__).parent / "samples" / "company_budget.xlsx") as z:
            link = z.read("xl/externalLinks/externalLink1.xml").decode()
            listed = z.read("xl/externalLinks/_rels/externalLink1.xml.rels").decode()
        self.assertIn(re.search(r'r:id="(\w+)"', link).group(1), re.findall(r'Id="(\w+)"', listed))


if __name__ == "__main__":
    unittest.main()
