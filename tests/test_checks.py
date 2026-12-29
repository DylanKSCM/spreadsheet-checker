import unittest
from datetime import datetime

from scoring.maker import Bad
from tests.helpers import check, column

NAMES = column("A", 2, ["Ash", "Bay", "Cob", "Dun", "Elk", "Fir"])
QTY = [3, 5, 7, 2, 9, 4]


def table(total=("=SUM(D2:D7)", 300), **change):
    """Six lines of quantity x price, and a total."""
    cells = {"A1": "Item", "B1": "Units", "C1": "Price", "D1": "Amount", **NAMES, **column("B", 2, QTY), **column("C", 2, [10] * 6), "A8": "Total", "D8": total}
    cells.update({f"D{r}": (f"=B{r}*C{r}", q * 10) for r, q in zip(range(2, 8), QTY)})
    cells.update(change)
    return {k: v for k, v in cells.items() if v is not None}


class Misfits(unittest.TestCase):
    def test_clean(self):
        self.assertEqual(check(table())[0], [])

    def test_typed_number(self):
        got, found, _ = check(table(D4=99, D8=("=SUM(D2:D7)", 329)))
        self.assertEqual(got, [("typed", "D4")])
        self.assertEqual(found[0].expected, "=B4*C4")
        self.assertAlmostEqual(found[0].effect, 70 - 99)

    def test_typed_number_with_a_note_is_set_aside(self):
        for kw in ({"notes": {"D4": "Agreed price"}}, {}):
            got, found, _ = check(table(D4=99, D8=("=SUM(D2:D7)", 329), **({} if kw else {"E4": "Fixed price, as per contract"})), **kw)
            self.assertEqual(got, [])
            self.assertTrue(found[0].noted)

    def test_line_with_nothing_to_multiply(self):
        self.assertEqual(check(table(B4=None, C4=None, D4=99, D8=("=SUM(D2:D7)", 329)))[0], [])

    def test_different_formula(self):
        self.assertEqual(check(table(D5=("=B5*C4", 20)))[0], [("pattern", "D5")])

    def test_same_cells_written_with_dollar_signs(self):
        self.assertEqual(check(table(D5=("=$B$5*C5", 20)))[0], [])

    def test_first_forecast_month_and_a_change_of_rate(self):
        row, v = {"A1": "Sales", "B1": 100}, 100
        for c in "CDEFGHIJ":
            v *= 1.02 if c < "F" else 1.03
            row[f"{c}1"] = (f"={chr(ord(c) - 1)}1*{1.02 if c < 'F' else 1.03}", v)
        self.assertEqual(check(row)[0], [])

    def test_a_whole_typed_row_between_formula_rows(self):
        cells = {"A1": "x"}
        for r in range(2, 9):
            for c in "BCDE":
                cells[f"{c}{r}"] = 50 if r == 5 else (f"={c}$12*2", 20)
        cells.update({f"{c}12": 10 for c in "BCDE"})
        self.assertEqual(check(cells)[0], [])


class Totals(unittest.TestCase):
    def test_misses_the_last_or_first_row(self):
        for f, worth, cell in (("=SUM(D2:D6)", 40, "D7"), ("=SUM(D3:D7)", 30, "D2")):
            got, found, _ = check(table((f, 300 - worth)))
            self.assertEqual(got, [("total", "D8")])
            self.assertEqual(found[0].effect, worth)
            self.assertIn(cell, found[0].what)

    def test_memo_line_and_blank_row_are_fine(self):
        self.assertEqual(check(table(("=SUM(D2:D6)", 260), A7="Memo: not included"))[0], [])
        cells = table()
        del cells["A8"], cells["D8"]
        self.assertEqual(check({**cells, "A10": "Total", "D10": ("=SUM(D2:D8)", 300)})[0], [])

    def test_income_above_a_total_of_costs(self):
        cells = {"A1": "Line", "B1": "May", **column("A", 2, ["Income", "Rent", "Wages", "Costs", "Result"]), "B2": 90, "B3": 20, "B4": 30, "B5": ("=SUM(B3:B4)", 50)}
        self.assertEqual(check({**cells, "B6": ("=B2-B5", 40)})[0], [])
        self.assertEqual(check({**cells, "A6": "Note"})[0], [("total", "B5")])

    def test_subtotal_counted_twice(self):
        cells = {"A1": "Item", "B1": "Amount", **column("A", 2, ["a", "b", "Subtotal", "c", "d", "Subtotal", "Total"]), "B2": 1, "B3": 2, "B4": ("=SUM(B2:B3)", 3), "B5": 5, "B6": 6, "B7": ("=SUM(B5:B6)", 11)}
        got, found, _ = check({**cells, "B8": ("=SUM(B2:B7)", 28)})
        self.assertEqual(got, [("total", "B8")])
        self.assertEqual(found[0].effect, -14)
        self.assertEqual(check({**cells, "B8": ("=B4+B7", 14)})[0], [])
        self.assertEqual(check({**cells, "B8": ("=SUM(B2:B7)/2", 14)})[0], [])
        sub = {**cells, "B4": ("=SUBTOTAL(9,B2:B3)", 3), "B7": ("=SUBTOTAL(9,B5:B6)", 11)}
        self.assertEqual(check({**sub, "B8": ("=SUBTOTAL(9,B2:B7)", 14)})[0], [])
        self.assertEqual(check({**sub, "B8": ("=SUM(B2:B7)", 28)})[0], [("total", "B8")])

    def test_rate_beside_the_days_is_not_a_day(self):
        cells = {"A1": "Role", "B1": "Rate", "C1": "Mon", "D1": "Tue", "E1": "Wed", "F1": "Hours", "A2": "Cook", "B2": 20, "C2": 7, "D2": 8, "E2": 6}
        self.assertEqual(check({**cells, "F2": ("=SUM(C2:E2)", 21)})[0], [])
        self.assertEqual(check({**cells, "F2": ("=SUM(D2:E2)", 14)})[0], [("total", "F2")])

    def test_running_total(self):
        cells = {"A1": "Month", "B1": "Sales", "C1": "So far", **column("A", 2, ["Jan", "Feb", "Mar", "Apr"]), **column("B", 2, [1, 2, 3, 4])}
        self.assertEqual(check({**cells, **{f"C{r}": (f"=SUM(B$2:B{r})", s) for r, s in zip(range(2, 6), (1, 3, 6, 10))}})[0], [])


class Values(unittest.TestCase):
    def test_text_number_only_matters_when_summed(self):
        got, found, _ = check({"A1": "Item", "B1": "Amount", "A2": "a", "B2": 5, "A3": "b", "B3": "1,200", "A4": "Total", "B4": ("=SUM(B2:B3)", 5)})
        self.assertEqual(got, [("text", "B3")])
        self.assertEqual(found[0].effect, 1200)
        self.assertEqual(check({"A1": "Code", "A2": "00417", "A3": "00500", "B2": 5, "B3": 6, "B4": ("=SUM(B2:B3)", 11)})[0], [])

    def test_text_heading_in_a_whole_column_sum(self):
        self.assertEqual(check({"Data": {"A1": "Item", "B1": "2025", "A2": "a", "B2": 5, "B3": 6}, "Top": {"A1": "Sum", "B1": ("=SUM(Data!B:B)", 11)}})[0], [])

    def test_error_is_reported_where_it_starts(self):
        bad = Bad("#DIV/0!")
        got, found, _ = check({"A1": 5, "B1": ("=A1/A9", bad), "C1": ("=B1+1", bad), "D1": ("=IFERROR(B1,0)", 0)})
        self.assertEqual(got, [("error", "B1")])
        self.assertIn("1 more cell", found[0].what)

    def test_stale(self):
        self.assertEqual(check(table(("=SUM(D2:D7)", 299)))[0], [("stale", "D8")])
        self.assertEqual(check(table(("=SUM(D2:D7)", 300.0000001)))[0], [])

    def test_dates(self):
        d = [datetime(2026, 1, k) for k in (3, 4, 5, 6)]
        got, found, _ = check({"A1": "Date", **column("A", 2, d + ["13/01/2026"])})
        self.assertEqual(got, [("dates", "A6")])
        self.assertIn("day first", found[0].what)
        self.assertIn("some the month first", check({"A1": "Date", **column("A", 2, ["13/01/2026", "01/14/2026", "15/01/2026"])})[1][0].what)
        self.assertEqual(check({"A1": "Date", **column("A", 2, d)})[0], [])

    def test_units(self):
        got, found, _ = check({"A1": "Tax rate", **column("A", 2, [.05, .06, 5, .07, .05])})
        self.assertEqual(got, [("units", "A4")])
        self.assertIn("0.05", found[0].look)
        self.assertEqual(check({"A1": "Growth", **column("A", 2, [.05, .06, 1.2, .07, .05])})[0], [])
        self.assertEqual(check({"A1": "Litres", **column("A", 2, [.05, .06, 5, .07, .05])})[0], [])

    def test_two_currencies_in_one_total(self):
        cells = {"A1": "Cost", **column("A", 2, [5, 6, 7, 8]), "A6": ("=SUM(A2:A5)", 26)}
        self.assertEqual(check(cells, fmts={"A2": "$0", "A3": "$0", "A4": "[$€-2]0", "A5": "$0"})[0], [("units", "A4")])


class Reach(unittest.TestCase):
    def test_lookup(self):
        t = {"D1": "a", "D2": "c", "D3": "b", "E1": 1, "E2": 2, "E3": 3, "A1": "b"}
        for f, want in (("=VLOOKUP(A1,D1:E3,2)", ["lookup"]), ("=VLOOKUP(A1,D1:E3,2,TRUE)", ["lookup"]), ("=VLOOKUP(A1,D1:E3,2,FALSE)", []), ("=VLOOKUP(A1,D1:E3,2,0)", []), ("=MATCH(A1,D1:D3)", ["lookup"]), ("=MATCH(A1,D1:D3,0)", [])):
            self.assertEqual([k for k, _ in check({**t, "B1": (f, 3)})[0]], want, f)
        self.assertEqual(check({**t, "D2": "b", "D3": "c", "B1": ("=VLOOKUP(A1,D1:E3,2)", 2)})[0], [])

    def test_link(self):
        got, found, _ = check({"A1": ("=[1]Plan!B2*2", 8)}, links=["folder/prices%20old.xlsx"])
        self.assertEqual(got, [("links", "A1")])
        self.assertIn("prices old.xlsx", found[0].what)
        self.assertNotIn("folder", found[0].what)

    def test_hidden(self):
        kinds = lambda **look: [k for k, _ in check(table(), look_of={"Sheet1": look})[0]]
        self.assertEqual(kinds(rows={4}), ["hidden"])
        self.assertEqual(kinds(folded={4}), [])          # there's a + button to open it
        self.assertEqual(kinds(rows={12}), [])
        self.assertEqual(kinds(cols={2}), ["hidden"])
        self.assertEqual([k for k, _ in check({"Top": {"A1": ("=Back!A1", 4)}, "Back": {"A1": 4}}, look_of={"Back": {"hidden": True}})[0]], ["hidden"])

    def test_constant_needs_six_uses(self):
        for n, want in ((5, []), (6, ["constant"])):
            cells = {f"A{r}": r for r in range(1, n + 1)} | {f"B{r}": (f"=A{r}*1.175", r * 1.175) for r in range(1, n + 1)}
            self.assertEqual([k for k, _ in check(cells)[0]], want)
        self.assertEqual(check({f"A{r}": r for r in range(1, 9)} | {f"B{r}": (f"=A{r}*12", r * 12) for r in range(1, 9)})[0], [])

    def test_counts_what_depends_on_a_cell(self):
        _, found, _ = check({**table(D4=99, D8=("=SUM(D2:D7)", 329)), "F1": ("=D8*2", 658), "F2": ("=D8*3", 987)})
        self.assertEqual((found[0].feeds, sorted(x.at for x in found[0].ends)), (3, ["F1", "F2"]))

    def test_loops_finish(self):
        cells = {f"D{r}": (f"=D{r + 1}+B{r}", 1) for r in range(2, 40)} | {"D40": ("=D2", 1)} | {f"B{r}": 1 for r in range(2, 40)}
        _, _, c = check(cells)
        self.assertEqual(len(c.trace.reach([c.book.get("Sheet1", 5, 4)])[0]), 39)

    def test_bigger_effects_come_first(self):
        cells = table(("=SUM(D2:D6)", 260 + 1), D3=51)
        _, found, _ = check(cells)
        self.assertEqual([(f.check, f.where) for f in found][:2], [("total", "D8"), ("typed", "D3")])


if __name__ == "__main__":
    unittest.main()
