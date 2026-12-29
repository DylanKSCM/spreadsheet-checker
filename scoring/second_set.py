"""A second unseen set, with six new layouts. Written after the fixes that followed the first unseen run."""
import random
from datetime import date

from .unseen_set import MONTHS, Pad, finish


def rent_roll(p):
    """Two tables side by side, and a list with gaps where units stand empty."""
    n = p.r.randint(9, 16)
    e = n + 3
    p.on("Units")
    p.lay("A1", "Rent roll")
    p.lay("A3", "Unit|Floor area|Rent a month|Rent a year|Deposit||Charge|Amount")
    for r in range(4, e + 1):
        p.type(f"A{r}", f"Unit {r - 3}")
        p.type(f"B{r}", p.r.randrange(40, 160))
        p.type(f"C{r}", p.r.randrange(500, 1900, 25))
        p.type(f"E{r}", p.r.randrange(500, 1900, 25))
    p.fill(f"D4:D{e}", "=C4*12")
    empty = p.r.randint(6, e - 3)
    for c in (3, 5):
        p.m.cells.pop(("Units", empty, c))
    p.type(f"D{empty}", 0)                           # nothing to work out for an empty unit
    p.lay("G4", "Water|800\nGarden|1200\nLift|2400\nLighting|650")
    p.type("G8", "Total")
    p.type("H8", "=SUM(H4:H7)")
    p.type(f"A{e + 1}", "Total")
    for c in "BCDE":
        p.type(f"{c}{e + 1}", f"=SUM({c}4:{c}{e})")
    p.type(f"A{e + 3}", "Rent less charges")
    p.type(f"D{e + 3}", f"=D{e + 1}-H8")
    ok = [r for r in range(5, e) if abs(r - empty) > 1]
    a, b = p.r.sample(ok, 2)
    p.slip("total", "H8", H8="=SUM(H4:H6)")
    p.slip("total", f"D{e + 1}", **{f"D{e + 1}": f"=SUM(D4:D{e - 1})"})
    p.slip("typed", f"D{a}", **{f"D{a}": 9100})
    p.slip("pattern", f"D{b}", **{f"D{b}": f"=C{b}*52"})
    p.slip("text", "C4", C4="$1,150")
    p.slip("hidden", f"D{b}", hide=("rows", b))


def wear_and_tear(p):
    """Machines lose value year by year. Years are headings, and each machine starts in a different year."""
    n = p.r.randint(6, 10)
    p.on("Machines")
    p.lay("A1", "Machine|Bought for|Years|" + "|".join(str(y) for y in range(2024, 2032)) + "|Written off|Left")
    for i in range(n):
        r = i + 2
        p.type(f"A{r}", p.r.choice(["Saw", "Lathe", "Press", "Oven", "Mixer", "Drill"]) + f" {i + 1}")
        p.type(f"B{r}", p.r.randrange(2000, 40000, 100))
        p.type(f"C{r}", 8)
    p.fill(f"D2:K{n + 1}", "=ROUND($B2/$C2,0)")
    p.fill(f"L2:L{n + 1}", "=SUM(D2:K2)")
    p.fill(f"M2:M{n + 1}", "=B2-L2")
    t = n + 2
    p.type(f"A{t}", "Total")
    p.fill(f"B{t}", f"=SUM(B2:B{n + 1})")
    p.fill(f"D{t}:M{t}", f"=SUM(D2:D{n + 1})")
    p.slip("typed", "F4", F4=1000)
    p.slip("typed", f"G{t}", **{f"G{t}": 9000})
    p.slip("pattern", "H5", H5="=ROUND($B5/$C4,0)")
    p.slip("total", "L3", L3="=SUM(D3:J3)")
    p.slip("total", f"M{t}", **{f"M{t}": f"=SUM(M3:M{n + 1})"})
    p.slip("total", f"B{t}", **{f"B{t}": f"=SUM(B2:B{n})"})
    p.slip("stale", "M4", freeze=("M4", 123456))
    p.slip("error", "C3", C3="#N/A")


def shop_days(p):
    """Daily takings with week-on-week change, a rolling average, and closed days left blank."""
    n = p.r.choice([28, 42])
    e = n + 2
    p.on("Takings")
    p.lay("A2", "Date|Cash|Card|Takings|Change on last week|Last 7 days|Visitors|Each visitor")
    p.some(f"B3:B{e}", 100, 500)
    p.some(f"C3:C{e}", 300, 1500)
    p.some(f"G3:G{e}", 40, 200)
    for i in range(n):
        p.type(f"A{i + 3}", date.fromordinal(date(2026, 2, 2).toordinal() + i))
    p.fill(f"D3:D{e}", "=B3+C3")
    p.fill(f"E10:E{e}", "=D10/D3-1", "0%")
    p.fill(f"F9:F{e}", "=SUM(D3:D9)")
    p.fill(f"H3:H{e}", "=D3/G3", "0.00")
    p.type(f"A{e + 2}", "Total")
    for c in "BCDG":
        p.type(f"{c}{e + 2}", f"=SUM({c}3:{c}{e})")
    p.type(f"H{e + 2}", f"=D{e + 2}/G{e + 2}", "0.00")
    p.lay(f"A{e + 3}", "Best day\nWeakest day")
    p.type(f"D{e + 3}", f"=MAX(D3:D{e})")
    p.type(f"D{e + 4}", f"=MIN(D3:D{e})")
    p.slip("typed", "D14", D14=888)
    p.slip("pattern", "D17", D17="=B17-C17")
    p.slip("pattern", "F20", F20="=SUM(D16:D20)")
    p.slip("pattern", "E18", E18="=D18/D12-1")
    p.slip("total", f"D{e + 2}", **{f"D{e + 2}": f"=SUM(D3:D{e - 1})"})
    p.slip("total", f"C{e + 2}", **{f"C{e + 2}": f"=SUM(C4:C{e})"})
    p.slip("text", "G6", G6="85")
    p.slip("stale", "H8", freeze=("H8", 99))
    p.slip("dates", "A7 A8", A7="Feb 6, 2026", A8="Feb 7, 2026")


def tariff(p):
    """Delivery bands read with a nearest match that is right, and a VAT-like rate in one cell."""
    n = p.r.randint(10, 20)
    e = n + 1
    p.on("Bands")
    p.lay("A1", "Kilos from|Price\n0|4\n5|7\n20|12\n50|25")
    p.lay("D1", "Fuel surcharge")
    p.type("E1", .06, "0%")
    p.on("Parcels")
    p.lay("A1", "Parcel|Kilos|Price|Surcharge|To pay|Paid already|Still due|Remarks")
    for r in range(2, e + 1):
        p.type(f"A{r}", 7000 + r)
        p.type(f"B{r}", p.r.randrange(1, 70))
        p.type(f"F{r}", p.r.choice([0, 0, 5]))
    p.fill(f"C2:C{e}", "=VLOOKUP(B2,Bands!$A$2:$B$5,2,TRUE)")
    p.fill(f"D2:D{e}", "=C2*Bands!$E$1", "0.00")
    p.fill(f"E2:E{e}", "=C2+D2", "0.00")
    p.fill(f"G2:G{e}", "=E2-F2", "0.00")
    p.type("C6", 10)
    p.type("H6", "Fixed price agreed with the customer")
    p.type(f"A{e + 1}", "Total")
    p.fill(f"C{e + 1}:G{e + 1}", f"=SUM(C2:C{e})", "0.00")
    p.slip("lookup", " ".join(f"C{r}" for r in range(2, e + 1)), **{"Bands!A3": 50, "Bands!B3": 25, "Bands!A5": 5, "Bands!B5": 7})
    p.slip("typed", "D9", D9=1.1)
    p.slip("typed", f"G{e}", **{f"G{e}": 3})
    p.slip("pattern", "G4", G4="=E4+F4")
    p.slip("total", f"G{e + 1}", **{f"G{e + 1}": f"=SUM(G2:G{e - 2})"})
    p.slip("constant", " ".join(f"D{r}" for r in range(2, e + 1)), **{f"D{r}": f"=C{r}*0.055" for r in range(2, e + 1)})
    p.slip("hidden", " ".join(f"F{r}" for r in range(2, e + 1)), hide=("cols", 6))


def three_year_plan(p):
    """Half-year and year totals between the months, and a hidden sheet of assumptions."""
    p.on("Workings", hidden=True)
    p.lay("A1", "Growth|0.02\nWages share|0.35\nNotes|none")
    p.on("Plan")
    months = [m[:3] for m in MONTHS]
    p.lay("B2", "|".join(months[:6]) + "|First half|" + "|".join(months[6:]) + "|Second half|Year")
    p.lay("A3", "Income\nMaterials\nWages\nOther\nCosts\nResult\nHeadcount")
    p.some("B3", 20000, 50000, 500)
    p.some("B4", 4000, 9000, 100)
    p.some("B6", 500, 3000, 50)
    for area in ("C3:G3", "C4:G4", "C6:G6", "J3:N3", "J4:N4", "J6:N6"):
        a = area.split(":")[0]
        p.fill(area, f"={chr(ord(a[0]) - 1)}{a[1:]}*(1+Workings!$B$1)")
    for r in (3, 4, 6):
        p.type(f"I{r}", f"=G{r}*(1+Workings!$B$1)")
    for area in ("B5:G5", "I5:N5"):
        a = area.split(":")[0]
        p.fill(area, f"={a[0]}3*Workings!$B$2")
    for area in ("B7:G7", "I7:N7"):
        a = area[0]
        p.fill(area, f"=SUM({a}4:{a}6)")
    for r in (3, 4, 5, 6, 7):
        p.type(f"H{r}", f"=SUM(B{r}:G{r})")
        p.type(f"O{r}", f"=SUM(I{r}:N{r})")
        p.type(f"P{r}", f"=H{r}+O{r}")
    p.fill("B8:P8", "=B3-B7")
    p.some("B9:G9", 5, 9)
    p.some("I9:N9", 5, 9)
    p.on("Workings").slip("hidden", "B1 B2", always=True)
    p.on("Plan")
    p.slip("typed", "K4", K4=9900)
    p.slip("typed", "E8", E8=12000)
    p.slip("pattern", "L5", L5="=L4*Workings!$B$2")
    p.slip("total", "H6", H6="=SUM(C6:G6)")
    p.slip("total", "M7", M7="=SUM(M4:M5)")
    p.slip("total", "P7", P7="=H7+N7+O7")
    p.slip("stale", "D7", freeze=("D7", 1))
    p.slip("links", "B4", B4="=[1]Materials!C2", value=5200)


def class_costs(p):
    """Courses in blocks, each with its own heading row, and shares that add to 100%."""
    p.on("Courses")
    p.lay("A1", "Course|Places|Fee|Income|Room cost|Tutor cost|Left over|Share")
    r, tops = 2, []
    for block in ("Autumn", "Spring", "Summer"):
        p.type(f"A{r}", block)
        a = r + 1
        for i, c in enumerate(p.r.sample(["Pottery", "Drawing", "Sewing", "Singing", "Baking", "Welding", "Weaving"], p.r.randint(4, 6))):
            q = a + i
            p.lay(f"A{q}", c)
            p.some(f"B{q}", 6, 20)
            p.some(f"C{q}", 40, 220, 5)
            p.some(f"E{q}:F{q}", 100, 700, 10)
        b = a + i
        p.fill(f"D{a}:D{b}", f"=B{a}*C{a}")
        p.fill(f"G{a}:G{b}", f"=D{a}-SUM(E{a}:F{a})")
        p.type(f"A{b + 1}", f"{block} total")
        for c in "BDEFG":
            p.type(f"{c}{b + 1}", f"=SUM({c}{a}:{c}{b})")
        tops.append((a, b))
        r = b + 3
    for a, b in tops:                       # the share formula reads its own block's total
        p.fill(f"H{a}:H{b}", f"=G{a}/G${b + 1}", "0%")
    p.type(f"A{r}", "Whole year")
    for c in "BDEFG":
        p.type(f"{c}{r}", "=" + "+".join(f"{c}{b + 1}" for _, b in tops))
    (a, b), (c, d) = tops[0], tops[1]
    p.slip("typed", f"D{a + 1}", **{f"D{a + 1}": 1500})
    p.slip("typed", f"G{d}", **{f"G{d}": 75})
    p.slip("pattern", f"G{c + 1}", **{f"G{c + 1}": f"=D{c + 1}-E{c + 1}"})
    p.slip("total", f"E{b + 1}", **{f"E{b + 1}": f"=SUM(E{a + 1}:E{b})"})
    p.slip("total", f"D{r}", **{f"D{r}": f"=D{tops[0][1] + 1}+D{tops[2][1] + 1}"})
    p.slip("total", f"F{r}", **{f"F{r}": f"=SUM(F2:F{r - 1})"})
    p.slip("text", f"B{d}", **{f"B{d}": "11"})
    p.slip("error", f"G{a}", **{f"G{a}": f"=D{a}-E{a}/J{a}"})


LAYOUTS = [rent_roll, wear_and_tear, shop_days, tariff, three_year_plan, class_costs]


def workbooks(count=60, seed=4100):
    for i in range(count):
        r = random.Random(seed * 100 + i)
        layout = LAYOUTS[i % len(LAYOUTS)]
        p = Pad(f"second_{i + 1:02d}_{layout.__name__}", r)
        layout(p)
        yield finish(p)
