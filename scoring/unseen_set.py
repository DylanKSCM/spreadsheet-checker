"""The workbooks the checks are scored on. Written after the checks were settled, and in another style from tuning_set.py:

each sheet is laid out as text with formulas typed as a person would type them, copied across or down as Excel copies them,
and worked out by a small calculator of its own. Every layout lists the mistakes that could be made in it. Most also hold
things that only look like mistakes.
"""
import random
import re
from datetime import date, timedelta

from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter as letter
from openpyxl.utils import range_boundaries
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string

from .maker import Bad, Made

MONTHS = "January February March April May June July August September October November December".split()
REF = re.compile(r"\"[^\"]*\"|(?:('[^']+'|\w+)!)?(\$?[A-Z]{1,2}\$?\d+)(?::(\$?[A-Z]{1,2}\$?\d+))?(?![\w(])")


def rc(a):
    c, r = coordinate_from_string(a.replace("$", ""))
    return r, column_index_from_string(c)


class Pad:
    """A workbook being typed into."""

    def __init__(self, name, r):
        self.m, self.r, self.at, self.slips, self.keep = Made(name), r, "", [], {}

    def on(self, sheet, **look):
        if sheet not in self.m.sheets:
            self.m.sheet(sheet, **look)
        self.at = sheet
        return self

    def type(self, a, v, fmt=None, note=None, sheet=None):
        """Type a value, or a formula worked out by this file's own calculator."""
        s, (r, c) = sheet or self.at, rc(a)
        if isinstance(v, str) and v.startswith("="):
            self.m.put(s, r, c, f=v, calc=lambda: self.work_out(v, s), fmt=fmt, note=note)
        else:
            self.m.put(s, r, c, v, fmt=fmt, note=note)

    def lay(self, a, text, fmt=None):
        """Lay out rows of text: columns split by |, numbers read as numbers."""
        r0, c0 = rc(a)
        for i, row in enumerate(text.strip("\n").split("\n")):
            for j, t in enumerate(row.split("|")):
                t = t.strip()
                if t:
                    v = float(t) if re.fullmatch(r"-?\d+\.\d+", t) else int(t) if re.fullmatch(r"-?\d+", t) else t
                    self.type(f"{letter(c0 + j)}{r0 + i}", v, fmt)

    def fill(self, area, f, fmt=None):
        """Type a formula in the first cell and copy it over the area."""
        c1, r1, c2, r2 = range_boundaries(area)
        first = f"{letter(c1)}{r1}"
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                self.type(f"{letter(c)}{r}", Translator(f, first).translate_formula(f"{letter(c)}{r}"), fmt)

    def some(self, area, lo, hi, step=1):
        c1, r1, c2, r2 = range_boundaries(area)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                self.type(f"{letter(c)}{r}", self.r.randrange(lo, hi, step))

    def slip(self, check, cells, **change):
        """A mistake that could be made here: change is what gets typed, keyed by cell."""
        self.slips.append((check, self.at, cells.split(), change))

    def work_out(self, f, sheet):
        m = self.m

        def swap(x):
            if x[0].startswith('"'):
                return x[0]
            s = (x[1] or sheet).strip("'")
            return f"AREA({s!r},{x[2] + ':' + x[3]!r})" if x[3] else f"ONE({s!r},{x[2]!r})"
        t = REF.sub(swap, f[1:]).replace("^", "**").replace("<>", "!=").replace("IFERROR(", "IFERROR(lambda:")
        t = re.sub(r"(?<![<>!=])=(?!=)", "==", t).replace("SUBTOTAL(9,AREA(", "(SUBTOTAL(")

        def subtotal(s, a):
            """Like Excel, skip the subtotals inside."""
            c1, r1, c2, r2 = range_boundaries(a)
            return sum(m.v(s, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (s, r, c) in m.cells and "SUBTOTAL" not in str(m.cells[s, r, c][1]) and not isinstance(m.raw(s, r, c), str))

        def area(s, a):
            c1, r1, c2, r2 = range_boundaries(a.replace("$", ""))
            return [[m.raw(s, r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]
        nums = lambda *a: [v for x in a for v in ([k for row in x for k in row if isinstance(k, (int, float))] if isinstance(x, list) else [x])]

        def nearest(v, col, exact):
            if exact:
                if v not in col:
                    raise Bad("#N/A")
                return col.index(v)
            return max([i for i, k in enumerate(col) if k is not None and k <= v], default=0)

        def iferror(a, b):
            try:
                return a()
            except (Bad, ZeroDivisionError):
                return b
        # These are this file's own formulas, never anything read from a workbook
        return eval(t, dict(
            __builtins__={},
            AREA=area, ONE=lambda s, a: m.v(s, *rc(a)) if not isinstance(m.raw(s, *rc(a)), str) or re.fullmatch(r"[\d,.]+", m.raw(s, *rc(a))) else m.raw(s, *rc(a)), IFERROR=iferror,
            SUM=lambda *a: sum(nums(*a)), AVERAGE=lambda *a: sum(nums(*a)) / len(nums(*a)), MAX=lambda *a: max(nums(*a)), MIN=lambda *a: min(nums(*a)), SUBTOTAL=subtotal,
            IF=lambda a, b, c: b if a else c, ROUND=lambda x, d: round(x + (1e-9 if x > 0 else -1e-9), int(d)), SUMIF=lambda k, w, v: sum(b[0] for a, b in zip(k, v) if a[0] == w and isinstance(b[0], (int, float))),
            VLOOKUP=lambda v, t, n, q=True: t[nearest(v, [k[0] for k in t], not q)][int(n) - 1], MATCH=lambda v, t, q=1: nearest(v, [k[0] for k in t], q == 0) + 1, INDEX=lambda t, i: t[int(i) - 1][0], FALSE=False, TRUE=True))


def sideways_budget(p):
    p.on("Plan")
    p.lay("B2", "Community centre plan")
    p.lay("B4", "Cost|Hall|Kitchen|Garden|Office||All areas|Last year")
    p.lay("B5", "Heating\nLighting\nInsurance\nSupplies\nRepairs")
    p.some("C5:F9", 120, 2400, 10)
    p.fill("H5:H9", "=SUM(C5:F5)")
    p.some("I5:I9", 900, 6000, 50)
    p.lay("B11", "Subtotal\nReserve\nTotal")
    p.fill("C11:F11", "=SUM(C5:C9)")
    p.fill("H11", "=SUM(H5:H9)")
    p.fill("C12:F12", "=C11*$C$15")
    p.fill("H12", "=SUM(C12:F12)")
    p.fill("C13:F13", "=C11+C12")
    p.fill("H13", "=H11+H12")
    p.lay("B15", "Reserve rate")
    p.type("C15", .05, "0%")
    p.slip("total", "D11", D11="=SUM(D5:D8)")
    p.slip("total", "H11", H11="=SUM(H6:H9)")
    p.slip("typed", "E12", E12=88)
    p.slip("pattern", "D13", D13="=D11-D12")
    p.slip("text", "C7", C7="1,250")
    p.slip("hidden", "C8 D8 E8 F8 H8", hide=("rows", 8))
    p.slip("typed", "H7", H7=4100)
    p.slip("stale", "H13", freeze=("H13", 9999))


def subscriptions(p):
    n = p.r.choice([8, 12])
    end = letter(n + 1)
    p.on("Forecast")
    p.lay("A1", "|" + "|".join(MONTHS[:n]) + "|Total")
    p.lay("A2", "Members at start\nJoined\nLeft\nMembers at end\n\nPrice\nFees\nCosts\nMargin\nMargin share")
    p.type("B2", p.r.randrange(200, 900))
    p.fill(f"C2:{end}2", "=B5")
    p.some(f"B3:{end}3", 20, 90)
    p.fill(f"B4:{end}4", "=ROUND(B2*0.04,0)")
    p.fill(f"B5:{end}5", "=B2+B3-B4")
    p.type("B7", 12)
    p.fill(f"C7:{end}7", "=B7")
    p.fill(f"F7:{end}7", "=E7+0")          # replaced just below: the price goes up in May
    p.type("F7", 13)
    p.fill(f"G7:{end}7", "=F7")
    p.fill(f"B8:{end}8", "=B5*B7")
    p.some(f"B9:{end}9", 1500, 2500, 10)
    p.fill(f"B10:{end}10", "=B8-B9")
    p.fill(f"B11:{end}11", "=IFERROR(B10/B8,0)", "0%")
    t = letter(n + 2)
    for r in (3, 4, 8, 9, 10):
        p.fill(f"{t}{r}", f"=SUM(B{r}:{end}{r})")
    p.m.cells["Forecast", 7, 6][4] = "Price rise agreed for May"
    p.slip("constant", " ".join(f"{letter(c)}4" for c in range(2, n + 2)), always=True)
    p.slip("typed", "G8", G8=9000)
    p.slip("typed", "D5 E5", D5=640, E5=655)
    p.slip("pattern", "E10", E10="=E8+E9")
    p.slip("total", f"{t}8", **{f"{t}8": f"=SUM(B8:{letter(n)}8)"})
    p.slip("total", f"{t}9", **{f"{t}9": f"=SUM(C9:{end}9)"})
    p.slip("text", "E9", E9="1900")
    p.slip("links", "D9", D9="=[1]Costs!D9", value=1800)
    p.slip("stale", "F8", freeze=("F8", 1111))


def workshop_stock(p):
    n = p.r.randint(8, 18)
    e = n + 3
    p.on("Parts")
    p.lay("A1", "Workshop parts")
    p.lay("A3", "Part no.|Bin|In stock|Reorder at|To order|Supplier|Lead days|Cost each|Order cost")
    makers = ["Alder", "Birch", "Cedar", "Elm", "Maple"]
    for r in range(4, e + 1):
        p.type(f"A{r}", f"{p.r.randrange(100, 99999):06d}")
        p.type(f"B{r}", p.r.randrange(1, 40))
        p.type(f"F{r}", p.r.choice(makers))
        p.type(f"H{r}", round(p.r.uniform(.5, 40), 2))
    p.some(f"C4:D{e}", 0, 90)
    p.fill(f"E4:E{e}", "=MAX(D4-C4,0)")
    p.fill(f"G4:G{e}", "=VLOOKUP(F4,Suppliers!$A$2:$B$6,2,FALSE)")
    p.fill(f"I4:I{e}", "=E4*H4", "#,##0.00")
    p.lay(f"A{e + 2}", "Total to order")
    p.fill(f"E{e + 2}", f"=SUM(E4:E{e})")
    p.fill(f"I{e + 2}", f"=SUM(I4:I{e})")
    p.on("Suppliers")
    p.lay("A1", "Supplier|Days\nMaple|14\nAlder|3\nElm|9\nBirch|5\nCedar|21")       # unsorted, which an exact match allows
    p.on("Parts")
    p.slip("lookup", " ".join(f"G{r}" for r in range(4, e + 1)), **{f"G{r}": f"=VLOOKUP(F{r},Suppliers!$A$2:$B$6,2)" for r in range(4, e + 1)})
    p.slip("typed", "E7", E7=25)
    p.slip("typed", f"I{e - 1}", **{f"I{e - 1}": 310.5})
    p.slip("pattern", "I6", I6="=C6*H6")
    p.slip("total", f"I{e + 2}", **{f"I{e + 2}": f"=SUM(I4:I{e - 2})"})
    p.slip("error", "G5", G5="=VLOOKUP(\"Oak\",Suppliers!$A$2:$B$6,2,FALSE)")
    p.slip("hidden", " ".join(f"H{r}" for r in range(4, e + 1)), hide=("cols", 8))
    p.slip("stale", "I8", freeze=("I8", 77777))


def stacked_weeks(p):
    p.on("Rota")
    p.lay("A1", "Team|Mon|Tue|Wed|Thu|Fri|Hours")
    r, subs = 2, []
    for w in range(p.r.choice([3, 4])):
        p.type(f"A{r}", f"Week {w + 1}")
        top = r + 1
        k = p.r.randint(3, 5)
        for i in range(k):
            p.type(f"A{top + i}", ["Counter", "Kitchen", "Delivery", "Cleaning", "Stores"][i])
        p.some(f"B{top}:F{top + k - 1}", 0, 30)
        p.fill(f"G{top}:G{top + k - 1}", f"=SUM(B{top}:F{top})")
        r = top + k
        p.type(f"A{r}", "Week total")
        p.fill(f"B{r}:G{r}", f"=SUM(B{top}:B{r - 1})")
        subs.append((top, r))
        r += 2
    p.type(f"A{r}", "All weeks")
    p.fill(f"B{r}:G{r}", "=" + "+".join(f"B{q}" for _, q in subs))
    p.type(f"A{r + 1}", "Budget hours")
    p.type(f"G{r + 1}", 900)
    p.type(f"A{r + 2}", "Over budget")
    p.type(f"G{r + 2}", f"=G{r}-G{r + 1}")
    a, b = subs[1]
    p.slip("total", f"G{r}", **{f"G{r}": "=" + "+".join(f"G{q}" for _, q in subs[:-1])})
    p.slip("total", " ".join(f"{c}{r}" for c in "BCDEFG"), **{f"{c}{r}": f"=SUM({c}2:{c}{r - 2})" for c in "BCDEFG"})
    p.slip("total", f"D{b}", **{f"D{b}": f"=SUM(D{a}:D{b - 2})"})
    p.slip("typed", f"G{a + 1}", **{f"G{a + 1}": 61})
    p.slip("typed", f"E{subs[0][1]}", **{f"E{subs[0][1]}": 44})
    p.slip("total", f"G{a}", **{f"G{a}": f"=SUM(B{a}:E{a})"})
    p.slip("text", f"C{subs[0][0]}", **{f"C{subs[0][0]}": "12"})


def loan_across(p):
    n = p.r.choice([10, 16, 24])
    e = letter(n + 2)
    p.on("Van loan")
    p.lay("A1", "Rate a month\nMonthly payment")
    p.type("B1", .008, "0.0%")
    p.type("B2", p.r.randrange(500, 900, 5))
    p.lay("B4", "|" + "|".join(f"Month {i + 1}" for i in range(n)))
    p.lay("A5", "Owed at start\nInterest\nPayment\nOwed at end\nInterest so far")
    p.type("C5", p.r.randrange(9000, 24000, 250))
    p.fill(f"D5:{e}5", "=C8")
    p.fill(f"C6:{e}6", "=C5*$B$1")
    p.fill(f"C7:{e}7", "=$B$2")
    p.fill(f"C8:{e}8", "=C5+C6-C7")
    p.fill(f"C9:{e}9", "=SUM($C$6:C6)")
    p.type("H7", 2000, note="One-off extra payment, agreed with the lender")
    p.lay("A11", "Interest paid\nTotal paid")
    p.type("B11", f"=SUM(C6:{e}6)")
    p.type("B12", f"=SUM(C7:{e}7)")
    p.slip("typed", "F6", F6=90)
    p.slip("pattern", "G8", G8="=G5-G7")
    p.slip("pattern", "J6", J6="=I5*$B$1")
    p.slip("total", "B11", B11=f"=SUM(C6:{letter(n + 1)}6)")
    p.slip("total", "B12", B12=f"=SUM(D7:{e}7)")
    p.slip("stale", "I6", freeze=("I6", 5))
    p.slip("typed", "K5", K5=8000)


def quote_sheet(p):
    n = p.r.randint(7, 14)
    e = n + 2
    p.on("Quote")
    p.lay("A2", "Service|Hours|Hourly price|Discount|Net|With tax")
    jobs = p.r.sample("Survey,Drawings,Groundwork,Drainage,Paving,Fencing,Planting,Turfing,Lighting,Decking,Watering,Clearing,Pruning,Pond,Steps".split(","), n)
    for i, j in enumerate(jobs):
        r = i + 3
        p.type(f"A{r}", j)
        p.type(f"B{r}", p.r.randrange(2, 60))
        p.type(f"C{r}", p.r.randrange(25, 70), '"$"#,##0')
        p.type(f"D{r}", p.r.choice([0, .05, .1, .15]), "0%")
    p.fill(f"E3:E{e}", "=B3*C3*(1-D3)", '"$"#,##0.00')
    p.fill(f"F3:F{e}", "=E3*1.085", '"$"#,##0.00')
    p.type(f"A{e + 1}", "Skip hire")
    p.type(f"E{e + 1}", 240, '"$"#,##0.00')
    p.type(f"F{e + 1}", 240, '"$"#,##0.00')
    p.type(f"A{e + 2}", "Total")
    p.fill(f"E{e + 2}:F{e + 2}", f"=SUM(E3:E{e + 1})", '"$"#,##0.00')
    p.type(f"A{e + 3}", "Price for each hour")
    p.type(f"E{e + 3}", f"=E{e + 2}/SUM(B3:B{e})")
    p.slip("constant", " ".join(f"F{r}" for r in range(3, e + 1)), always=True)
    p.slip("units", "D5", D5=(10, "0%"))
    p.slip("units", "C6 E6", C6=(45, "[$€-2]#,##0"), E6=("=B6*C6*(1-D6)", "[$€-2]#,##0.00"))
    p.slip("typed", "F7", F7=1200)
    p.slip("pattern", "F8", F8="=E8*1.05")
    p.slip("total", f"E{e + 2}", **{f"E{e + 2}": f"=SUM(E3:E{e})"})
    p.slip("total", f"F{e + 2}", **{f"F{e + 2}": f"=SUM(F4:F{e + 1})"})
    p.slip("text", "E4", E4="815.50")


def project_costs(p):
    p.on("Rates", hidden=False)
    p.lay("A1", "Trade|Day rate\nCarpenter|210\nElectrician|260\nPainter|180\nPlumber|255")
    p.on("Project")
    p.lay("A1", "Stage|Trade|Days|Day rate|Cost")
    r, tops = 2, []
    for stage in ("Prepare", "Build", "Finish"):
        top = r
        for _ in range(p.r.randint(3, 6)):
            p.type(f"A{r}", stage)
            p.type(f"B{r}", p.r.choice(["Carpenter", "Electrician", "Painter", "Plumber"]))
            p.type(f"C{r}", p.r.randrange(1, 15))
            p.type(f"D{r}", f"=INDEX(Rates!$B$2:$B$5,MATCH(B{r},Rates!$A$2:$A$5,0))")
            p.type(f"E{r}", f"=C{r}*D{r}")
            r += 1
        p.type(f"A{r}", f"{stage} subtotal")
        p.type(f"C{r}", f"=SUBTOTAL(9,C{top}:C{r - 1})")
        p.type(f"E{r}", f"=SUBTOTAL(9,E{top}:E{r - 1})")
        tops.append((top, r))
        r += 1
    p.type(f"A{r}", "Project total")
    p.type(f"C{r}", f"=SUBTOTAL(9,C2:C{r - 1})")
    p.type(f"E{r}", f"=SUBTOTAL(9,E2:E{r - 1})")
    p.lay(f"A{r + 1}", "Memo: volunteer time, not included")
    p.type(f"E{r + 1}", 1500)
    p.type(f"A{r + 2}", "Contingency")
    p.type(f"E{r + 2}", f"=E{r}*0.1")
    p.type(f"A{r + 3}", "Budget needed")
    p.type(f"E{r + 3}", f"=E{r}+E{r + 2}")
    (a, b), (c, d) = tops[0], tops[1]
    spots = [q for t, u in tops for q in range(t, u)]
    p.slip("lookup", " ".join(f"D{q}" for q in spots), scramble=True, **{f"D{q}": f"=INDEX(Rates!$B$2:$B$5,MATCH(B{q},Rates!$A$2:$A$5))" for q in spots})
    p.slip("typed", f"E{c + 1}", **{f"E{c + 1}": 990})
    p.slip("typed", f"D{a + 1}", **{f"D{a + 1}": 195})
    p.slip("pattern", f"E{c}", **{f"E{c}": f"=C{c}*D{c + 1}"})
    p.slip("total", f"E{d}", **{f"E{d}": f"=SUBTOTAL(9,E{c}:E{d - 2})"})
    p.slip("total", f"E{r}", **{f"E{r}": f"=SUM(E2:E{r - 1})"})
    p.slip("hidden", f"C{a} E{a}", hide=("rows", a))
    p.slip("text", f"C{c + 1}", **{f"C{c + 1}": "9"})


def fair_accounts(p):
    p.on("Fair")
    p.lay("A1", "Spring fair")
    p.lay("A3", "Money in|2023|2024|2025|2026\nTickets\nStalls\nRaffle\nTeas\nTotal in\n\nMoney out\nMarquee\nMusic\nPrinting\nPermits\nTotal out\n\nLeft over\nChange on the year")
    p.some("B4:E7", 80, 1600)
    p.fill("B8:E8", "=SUM(B4:B7)")
    p.some("B11:E14", 40, 700)
    p.m.cells.pop(("Fair", 13, 3))
    p.fill("B15:E15", "=SUM(B11:B14)")
    p.fill("B17:E17", "=B8-B15")
    p.fill("C18:E18", "=C17-B17")
    p.lay("G3", "Four years")
    p.fill("G4:G7", "=SUM(B4:E4)")
    p.fill("G11:G14", "=SUM(B11:E11)")
    p.slip("total", "D8", D8="=SUM(D4:D6)")
    p.slip("total", "C15", C15="=SUM(C12:C14)")
    p.slip("total", "G5", G5="=SUM(B5:D5)")
    p.slip("typed", "D17", D17=700)
    p.slip("pattern", "C17", C17="=C8+C15")
    p.slip("error", "E12", E12="#N/A")
    p.slip("text", "B6", B6="640 ")
    p.slip("links", "E4", E4="=[1]Tickets!B2", value=1210)


def spending_log(p):
    n = p.r.randint(18, 45)
    e = n + 1
    p.on("Log")
    p.lay("A1", "Paid on|For|Kind|Amount|Checked")
    d = date(2026, 1, 3)
    for r in range(2, e + 1):
        d += timedelta(days=p.r.randrange(1, 9))
        p.type(f"A{r}", d)
        p.type(f"B{r}", p.r.choice(["Paint", "Timber", "Fuel", "Stamps", "Gloves", "Screws", "Lunch for volunteers", "Bus fares"]))
        p.type(f"C{r}", p.r.choice(["Materials", "Travel", "Office"]))
        p.type(f"D{r}", round(p.r.uniform(3, 240), 2))
        p.type(f"E{r}", p.r.choice(["yes", "no"]))
    p.on("By kind")
    p.lay("A1", "Kind|Spent|Share\nMaterials\nTravel\nOffice\nTotal")
    p.fill("B2:B4", f"=SUMIF(Log!$C$2:$C${e},A2,Log!$D$2:$D${e})")
    p.type("B5", "=SUM(B2:B4)")
    p.fill("C2:C4", "=B2/$B$5", "0%")
    p.lay("A7", "All entries\nDifference")
    p.type("B7", f"=SUM(Log!D2:D{e})")
    p.type("B8", "=ROUND(B7-B5,2)")
    p.on("Log")
    p.slip("dates", "A5 A9", A5="28/01/2026", A9="17/02/2026")
    p.slip("dates", "A6 A12 A15", A6="02/14/2026", A12="25/02/2026", A15="3/3/2026")
    p.slip("text", "D7", D7="19.99")
    p.slip("text", "D10 D11", D10="1,020.00", D11="45")
    p.on("By kind")
    p.slip("total", "B7", B7=f"=SUM(Log!D2:D{e - 2})")
    p.slip("total", "B5", B5="=SUM(B2:B3)")
    p.slip("stale", "B3", freeze=("B3", 1))
    p.slip("typed", "B3", B3=120)


def recipe_costs(p):
    n = p.r.randint(6, 10)
    e = n + 4
    p.on("Batch")
    p.lay("A1", "Loaves in a batch|40")
    p.lay("A4", "Ingredient|Grams|Price a kilo|Waste|Cost|Share of cost")
    for i, x in enumerate(p.r.sample("Rye flour,White flour,Salt,Yeast,Butter,Seeds,Honey,Milk powder,Malt,Oil".split(","), n)):
        r = i + 5
        p.type(f"A{r}", x)
        p.type(f"B{r}", p.r.randrange(50, 9000, 10))
        p.type(f"C{r}", round(p.r.uniform(.8, 14), 2))
        p.type(f"D{r}", p.r.choice([.01, .02, .03, .05]))
    p.fill(f"E5:E{e}", "=B5/1000*C5/(1-D5)", "0.00")
    p.type(f"A{e + 1}", "Batch cost")
    p.type(f"E{e + 1}", f"=SUM(E5:E{e})", "0.00")
    p.fill(f"F5:F{e}", f"=E5/E${e + 1}", "0.0%")
    p.lay(f"A{e + 2}", "Cost a loaf\nPrice a loaf\nMargin")
    p.type(f"E{e + 2}", f"=E{e + 1}/B1", "0.00")
    p.type(f"E{e + 3}", 3.5, "0.00")
    p.type(f"E{e + 4}", f"=(E{e + 3}-E{e + 2})/E{e + 3}", "0%")
    p.slip("units", "D7", D7=3)
    p.slip("typed", "E8", E8=6.25)
    p.slip("pattern", "E7", E7="=B7*C7/(1-D7)")
    p.slip("total", f"E{e + 1}", **{f"E{e + 1}": f"=SUM(E6:E{e})"})
    p.slip("error", f"E{e + 2}", **{f"E{e + 2}": f"=E{e + 1}/C1"})
    p.slip("text", "E6", E6="12.40")
    p.slip("stale", f"E{e + 4}", freeze=(f"E{e + 4}", .9))


LAYOUTS = [sideways_budget, subscriptions, workshop_stock, stacked_weeks, loan_across, quote_sheet, project_costs, fair_accounts, spending_log, recipe_costs]


def make(p, check, sheet, cells, change):
    """Make one mistake in the sheet and write it in the key."""
    m, change = p.m, dict(change)
    change.pop("always", None)
    value = change.pop("value", None)
    if "hide" in change:
        what, n = change.pop("hide")
        m.sheets[sheet][what].add(n)
    if "freeze" in change:
        a, v = change.pop("freeze")
        m.freeze(sheet, *rc(a), v)
    if change.pop("scramble", False):
        for i, (a, b) in enumerate([("Plumber", 255), ("Carpenter", 210), ("Painter", 180), ("Electrician", 260)]):
            p.type(f"A{i + 2}", a, sheet="Rates")
            p.type(f"B{i + 2}", b, sheet="Rates")
    for a, v in change.items():
        v, fmt = v if isinstance(v, tuple) else (v, (m.cells.get((sheet, *rc(a.split("!")[-1]))) or [None] * 4)[3])
        if value is not None:
            m.link("records/last_year.xlsx")
            m.put(sheet, *rc(a), f=v, calc=lambda: value, fmt=fmt)
        elif v == "#N/A":
            m.put(sheet, *rc(a), v)
        else:
            other, _, a = a.rpartition("!")
            p.type(a, v, fmt, sheet=other or sheet)
    m.planted(check, sheet, [rc(a) for a in cells])


def finish(p):
    """Make up to four of the mistakes the layout allows, never two in the same cell."""
    r, used = p.r, set()
    want = r.choice([0, 1, 2, 2, 3, 3, 4])
    for check, sheet, cells, change in sorted(r.sample(p.slips, len(p.slips)), key=lambda s: "always" not in s[3]):
        touched = {(sheet, a) for a in cells} | {(sheet, a) for a in change if re.fullmatch(r"[A-Z]+\d+", a)}
        if "always" in change:
            make(p, check, sheet, cells, change)
        elif want and not touched & used:
            make(p, check, sheet, cells, change)
            used |= touched
            want -= 1
    return p.m


def workbooks(count=100, seed=2026):
    for i in range(count):
        layout = LAYOUTS[i % len(LAYOUTS)]
        p = Pad(f"unseen_{i + 1:02d}_{layout.__name__}", random.Random(seed * 100 + i))
        layout(p)
        yield finish(p)
