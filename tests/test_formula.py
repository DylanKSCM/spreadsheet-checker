import unittest

from checker.formula import CantSay, Calculator, areas, parse, relative, written
from checker.book import Book, Cell, Sheet


def calc(f, cells=None):
    b = Book("t")
    s = b.sheets["S"] = Sheet("S", False)
    for (r, c), v in (cells or {}).items():
        s.cells[r, c] = Cell("S", r, c, v)
        s.max_r, s.max_c = max(s.max_r, r), max(s.max_c, c)
    return Calculator(b).cell(relative(f, 9, 9), 9, 9, "S")


class Relative(unittest.TestCase):
    def test_copying_down_gives_the_same_form(self):
        self.assertEqual(relative("=B2*C2", 2, 4), relative("=B3*C3", 3, 4))
        self.assertNotEqual(relative("=B2*C2", 2, 4), relative("=B2*C2", 3, 4))
        self.assertEqual(relative("=B2*$C$1", 2, 4), relative("=B9*$C$1", 9, 4))

    def test_writes_back_what_it_read(self):
        for f in ("=SUM($B2:B9)*Costs!C3", "='My sheet'!$D$4+1", "=SUM(A:A)", '=IF(A1="B2",1,0)', "=LOG10(A1)"):
            self.assertEqual(written(relative(f, 3, 4), 3, 4), f)

    def test_text_and_function_names_are_not_cells(self):
        self.assertEqual(areas(relative('=IF(A1="B2",LOG10(5),0)', 3, 3), 3, 3, "S"), [("S", 1, 1, 1, 1)])

    def test_names_and_tables(self):
        k = relative("=B5*Rate", 5, 3, {"rate": "Inputs!$B$2"})
        self.assertIn(("Inputs", 2, 2, 2, 2), areas(k, 5, 3, "S"))
        t = {"sales": ("S", 2, 9, 1, 3, {"item": 1, "amount": 3})}
        self.assertEqual(areas(relative("=SUM(Sales[Amount])", 12, 3, (), t), 12, 3, "S"), [("S", 2, 3, 9, 3)])
        self.assertEqual(areas(relative("=Sales[[#This Row],[Amount]]*2", 4, 4, (), t), 4, 4, "S"), [("S", 4, 3, 4, 3)])

    def test_unknown_syntax_is_left_alone(self):
        self.assertIsNone(parse(relative("=SUM({1,2,3})", 1, 1)))
        self.assertIsNone(parse("1+"))


class Calculate(unittest.TestCase):
    def test_by_hand(self):
        cells = {(1, 1): 10, (2, 1): 4, (3, 1): "text", (4, 1): None, (5, 1): True, (6, 1): 2.5}
        for f, want in {"=A1+A2*2": 18, "=-2^2": 4, "=2^3^2": 64, "=10%*50": 5, "=SUM(A1:A6)": 16.5, "=AVERAGE(A1:A6)": 5.5, "=COUNT(A1:A6)": 3,
                        "=ROUND(2.5,0)": 3, "=ROUND(-2.5,0)": -3, "=ROUND(1.005,2)": 1.01, "=ROUNDDOWN(2.79,1)": 2.7, "=IF(A1>A2,1,2)": 1, "=IF(A1<A2,1)": False, "=A1/0": "#DIV/0!",
                        "=IFERROR(A1/0,7)": 7, "=MAX(A1:A2,20)": 20, "=AND(A1>1,A2>5)": False, "=INT(-1.5)": -2, "=SUMPRODUCT(A1:A2,A1:A2)": 116}.items():
            got = calc(f, cells)
            self.assertAlmostEqual(got, want, msg=f) if isinstance(want, (int, float)) else self.assertEqual(got, want, f)

    def test_says_when_it_cannot_tell(self):
        for f in ("=TODAY()", "=A3+1", "=OFFSET(A1,1,0)", "=A1&\"x\"", "=VLOOKUP(1,A1:A6,1)", "=[1]Other!A1"):
            with self.assertRaises(CantSay, msg=f):
                calc(f, {(1, 1): 10, (3, 1): "text"})


if __name__ == "__main__":
    unittest.main()
