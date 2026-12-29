"""The workbooks the checks were tuned on: seven kinds of layout, with planted mistakes and look-alikes that are fine."""
import random
from datetime import date, timedelta

from openpyxl.utils import get_column_letter as letter

from .maker import Bad, Made, ref

MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
DEPTS = {"Staff": ["Salaries", "Overtime", "Training", "Benefits"], "Premises": ["Rent", "Power", "Water", "Cleaning", "Repairs"],
         "Selling": ["Advertising", "Trade fairs", "Samples", "Travel"], "Systems": ["Software", "Hosting", "Laptops"]}
GOODS = "Oak shelf,Pine shelf,Brass hook,Steel hook,Felt pad,Door stop,Lamp base,Lamp shade,Wall clock,Tea tray,Bread bin,Coat rail,Boot rack,Key box,Towel ring,Soap dish".split(",")


def budget(m, g):
    s, a = m.sheet("Budget"), m.sheet("Assumptions")
    m.row(a, 1, 1, ["Assumption", "Value"])
    m.row(a, 2, 1, ["Monthly growth", round(g.uniform(.005, .03), 3)], fmt="0.0%")
    m.row(a, 3, 1, ["Tax rate", .2], fmt="0%")
    m.row(s, 1, 1, ["Company budget"])
    m.row(s, 3, 1, ["Line"] + MONTHS + ["Total"])
    r, subs, body, cols = 4, [], [], range(2, 14)
    for d in g.sample(list(DEPTS), 3):
        m.put(s, r, 1, d)
        top = r + 1
        for name in DEPTS[d]:
            r += 1
            m.put(s, r, 1, name)
            m.put(s, r, 2, g.randrange(400, 9000, 50))
            for c in cols[1:]:
                m.put(s, r, c, f=f"={ref(r, c - 1)}*(1+Assumptions!$B$2)", calc=lambda r=r, c=c: m.v(s, r, c - 1) * (1 + m.v(a, 2, 2)))
                body.append((r, c))
            m.total(s, r, 14, r, 2, r, 13)
        r += 1
        m.put(s, r, 1, f"{d} total")
        for c in range(2, 15):
            m.total(s, r, c, top, c, r - 1, c)
        subs.append((r, top, r - 1))
        r += 2 if g.random() < .5 else 1
    m.put(s, r, 1, "Grand total")
    for c in range(2, 15):
        m.put(s, r, c, f="=" + "+".join(ref(q[0], c) for q in subs), calc=lambda c=c: sum(m.v(s, q[0], c) for q in subs))
    m.put(s, r + 1, 1, "Memo: head office share, not included")
    for c in cols:
        m.put(s, r + 1, c, 500)
    m.put(s, r + 2, 1, "Tax")
    for c in range(2, 15):
        m.put(s, r + 2, c, f=f"={ref(r, c)}*Assumptions!$B$3", calc=lambda c=c: m.v(s, r, c) * m.v(a, 3, 2))
    q = subs[0]
    return dict(s=s, region=body, inputs=[(k, 2) for k in range(q[1], q[2] + 1)], total=[((k[0], c), k[1], k[2], c) for k in subs for c in (4, 7, 14)],
                alt=lambda r, c: (f"={ref(r, c - 1)}*(1+Assumptions!$B$3)", lambda: m.v(s, r, c - 1) * (1 + m.v(a, 3, 2))), subs=(s, subs, r))


def stock(m, g):
    s, t = m.sheet("Stock"), m.sheet("Bands")
    m.row(t, 1, 1, ["From units", "Band"])
    for i, (n, b) in enumerate([(0, "Low"), (50, "Normal"), (200, "High"), (600, "Too high")]):
        m.row(t, i + 2, 1, [n, b])
    m.row(s, 1, 1, ["Code", "Item", "Counted on", "Units", "Unit cost", "Value", "Band"])
    n = g.randint(9, 16)
    for i, item in enumerate(g.sample(GOODS, n)):
        r = i + 2
        m.row(s, r, 1, [f"{i * 37 + 104:05d}", item, date(2026, 3, 1) + timedelta(days=g.randrange(28)), g.randrange(5, 900), round(g.uniform(2, 60), 2)])
        m.put(s, r, 6, f=f"=D{r}*E{r}", calc=lambda r=r: m.v(s, r, 4) * m.v(s, r, 5), fmt="#,##0.00")
        m.put(s, r, 7, f=f"=VLOOKUP(D{r},Bands!$A$2:$B$5,2)", calc=lambda r=r: [b for a, b in ((0, "Low"), (50, "Normal"), (200, "High"), (600, "Too high")) if m.v(s, r, 4) >= a][-1])
    r = n + 2
    if g.random() < .5:
        m.put(s, r, 2, "Freight")
        m.put(s, r, 6, 120.0)
        r += 1
    m.put(s, r, 2, "Total")
    m.total(s, r, 4, 2, 4, r - 1, 4)
    m.total(s, r, 6, 2, 6, r - 1, 6)
    return dict(s=s, region=[(k, 6) for k in range(3, n + 1)], inputs=[(k, 4) for k in range(3, n + 1)], total=[((r, 6), 2, r - 1, 6)], dates=[(k, 3) for k in range(2, n + 2)],
                alt=lambda r, c: (f"=D{r}*E{r - 1}", lambda: m.v(s, r, 4) * m.v(s, r - 1, 5)), lookup=(t, [(k, 7) for k in range(2, n + 2)]), hide=(s, 2 + n // 2))


def timesheet(m, g):
    s = m.sheet("Week 14")
    m.row(s, 2, 1, ["Role", "Rate"] + "Mon Tue Wed Thu Fri Sat Sun".split() + ["Hours", "Pay"])
    n = g.randint(6, 12)
    for i in range(n):
        r = i + 3
        m.row(s, r, 1, [f"Baker {i + 1}", g.randrange(14, 30)])
        for c in range(3, 10):
            m.put(s, r, c, g.choice([0, 4, 6, 7.5, 8]))
        m.total(s, r, 10, r, 3, r, 9)
        m.put(s, r, 11, f=f"=B{r}*J{r}", calc=lambda r=r: m.v(s, r, 2) * m.v(s, r, 10))
    r = n + 4
    m.put(s, r, 1, "Total")
    for c in range(3, 12):
        m.total(s, r, c, 3, c, n + 2, c)
    m.put(s, r + 1, 1, "Average pay")
    m.put(s, r + 1, 11, f=f"=AVERAGE(K3:K{n + 2})", calc=lambda: m.add(s, 3, 11, n + 2, 11) / n)
    return dict(s=s, region=[(k, 11) for k in range(4, n + 2)], inputs=[(k, 5) for k in range(3, n + 3)], total=[((r, c), 3, n + 2, c) for c in (4, 8, 11)],
                alt=lambda r, c: (f"=B{r}*I{r}", lambda: m.v(s, r, 2) * m.v(s, r, 9)), hide=(s, 5))


def loan(m, g):
    s = m.sheet("Loan")
    m.row(s, 1, 1, ["Amount", None, g.randrange(20000, 90000, 1000)])
    m.row(s, 2, 1, ["Yearly rate", None, .06], fmt="0.0%")
    m.row(s, 3, 1, ["Payment", None, g.randrange(900, 1800, 25)])
    m.row(s, 5, 1, ["No.", "Due", "Opening", "Interest", "Repaid", "Closing"])
    n = g.randint(14, 30)
    for i in range(n):
        r = i + 6
        m.row(s, r, 1, [i + 1, date(2026 + i // 12, i % 12 + 1, 15)])
        m.put(s, r, 3, f="=C1" if not i else f"=F{r - 1}", calc=lambda r=r, i=i: m.v(s, r - 1, 6) if i else m.v(s, 1, 3))
        m.put(s, r, 4, f=f"=C{r}*$C$2/12", calc=lambda r=r: m.v(s, r, 3) * m.v(s, 2, 3) / 12)
        m.put(s, r, 5, f=f"=$C$3-D{r}", calc=lambda r=r: m.v(s, 3, 3) - m.v(s, r, 4))
        m.put(s, r, 6, f=f"=C{r}-E{r}", calc=lambda r=r: m.v(s, r, 3) - m.v(s, r, 5))
    r = n + 6
    m.put(s, r, 1, "Total")
    m.total(s, r, 4, 6, 4, r - 1, 4)
    m.total(s, r, 5, 6, 5, r - 1, 5)
    return dict(s=s, region=[(k, 4) for k in range(8, r - 2)], total=[((r, 4), 6, r - 1, 4), ((r, 5), 6, r - 1, 5)], dates=[(k, 2) for k in range(6, r)],
                alt=lambda r, c: (f"=C{r - 1}*$C$2/12", lambda: m.v(s, r - 1, 3) * m.v(s, 2, 3) / 12))


def prices(m, g):
    s = m.sheet("Price list")
    m.row(s, 1, 1, ["Item", "Cost", "Markup", "Price", "Units sold", "Sales", "Kilograms", "Pounds"])
    n = g.randint(8, 15)
    for i, item in enumerate(g.sample(GOODS, n)):
        r = i + 2
        m.row(s, r, 1, [item, round(g.uniform(3, 80), 2)])
        m.put(s, r, 3, g.choice([.3, .35, .4, .45, 1.2]), fmt="0%")
        m.put(s, r, 4, f=f"=ROUND(B{r}*(1+C{r}),2)", calc=lambda r=r: round(m.v(s, r, 2) * (1 + m.v(s, r, 3)) + 1e-9, 2))
        m.put(s, r, 5, g.randrange(10, 400))
        m.put(s, r, 6, f=f"=D{r}*E{r}", calc=lambda r=r: m.v(s, r, 4) * m.v(s, r, 5))
        m.put(s, r, 7, g.randrange(1, 20))
        m.put(s, r, 8, f=f"=G{r}*2.2046", calc=lambda r=r: m.v(s, r, 7) * 2.2046)
    r = n + 3
    m.put(s, r, 1, "Total")
    m.total(s, r, 5, 2, 5, n + 1, 5)
    m.total(s, r, 6, 2, 6, n + 1, 6)
    return dict(s=s, region=[(k, 6) for k in range(3, n + 1)], inputs=[(k, 5) for k in range(3, n + 1)], total=[((r, 6), 2, n + 1, 6)], percents=[(k, 3) for k in range(2, n + 2)],
                alt=lambda r, c: (f"=B{r}*E{r}", lambda: m.v(s, r, 2) * m.v(s, r, 5)), hide=(s, 4))


def cash(m, g):
    """Opening balance above the movements, actual months then forecast months, and a rate that changes in July."""
    s = m.sheet("Cash flow")
    m.row(s, 1, 1, ["", *MONTHS, "Year"])
    names = ["Opening balance", "Sales", "Other income", "Wages", "Materials", "Movement", "Closing balance"]
    for i, n in enumerate(names):
        m.put(s, i + 2, 1, n)
    start = g.randrange(5000, 20000, 500)
    for c in range(2, 14):
        m.put(s, 2, c, start) if c == 2 else m.put(s, 2, c, f=f"={ref(8, c - 1)}", calc=lambda c=c: m.v(s, 8, c - 1))
        for r, size in ((3, 9000), (4, 800), (5, -4000), (6, -2500)):
            if c < 5:
                m.put(s, r, c, size + g.randrange(-300, 300))
            else:
                k = 1.02 if c < 8 else 1.035
                m.put(s, r, c, f=f"={ref(r, c - 1)}*{k}", calc=lambda r=r, c=c, k=k: m.v(s, r, c - 1) * k)
        m.total(s, 7, c, 3, c, 6, c)
        m.put(s, 8, c, f=f"={ref(2, c)}+{ref(7, c)}", calc=lambda c=c: m.v(s, 2, c) + m.v(s, 7, c))
    for r in range(3, 8):
        m.total(s, r, 14, r, 2, r, 13)
    # The rates are typed into 12 and 24 formulas, which is worth saying
    m.planted("constant", s, [(r, c) for r in range(3, 7) for c in range(5, 8)])
    m.planted("constant", s, [(r, c) for r in range(3, 7) for c in range(8, 14)])
    return dict(s=s, region=[(r, c) for r in (3, 5) for c in range(9, 13)], total=[((7, c), 3, 6, c) for c in (4, 9)],
                alt=lambda r, c: (f"={ref(r + 1, c - 1)}*1.035", lambda: m.v(s, r + 1, c - 1) * 1.035))


def versus(m, g):
    """Plan, actual and difference side by side, with quarter totals, and a summary that reads whole columns."""
    s, t = m.sheet("Plan and actual"), m.sheet("Summary")
    m.row(s, 1, 1, ["Item"] + [f"{q} {k}" for q in ("Q1", "Q2", "Q3", "Q4") for k in ("plan", "actual", "difference")])
    n = g.randint(6, 12)
    for i, item in enumerate(g.sample(GOODS, n)):
        r = i + 2
        m.put(s, r, 1, item)
        for c in range(2, 14, 3):
            m.put(s, r, c, g.randrange(100, 900))
            m.put(s, r, c + 1, g.randrange(100, 900))
            m.put(s, r, c + 2, f=f"={ref(r, c + 1)}-{ref(r, c)}", calc=lambda r=r, c=c: m.v(s, r, c + 1) - m.v(s, r, c))
    m.row(t, 1, 1, ["Quarter", "Plan", "Actual", "Share of year", "Year so far"])
    for i in range(4):
        r = i + 2
        m.put(t, r, 1, f"Q{i + 1}")
        for c in (2, 3):
            k = 2 + 3 * i + c - 2
            m.put(t, r, c, f=f"=SUM('Plan and actual'!{letter(k)}:{letter(k)})", calc=lambda k=k: m.add(s, 2, k, n + 1, k))
        m.put(t, r, 4, f=f"=C{r}/C$6", calc=lambda r=r: m.v(t, r, 3) / m.v(t, 6, 3), fmt="0%")
        m.total(t, r, 5, 2, 3, r, 3)
    m.put(t, 6, 1, "Total")
    m.total(t, 6, 2, 2, 2, 5, 2)
    m.total(t, 6, 3, 2, 3, 5, 3)
    return dict(s=s, region=[(r, c) for r in range(3, n + 1) for c in (4, 7, 10)], inputs=[(r, c) for r in range(3, n + 1) for c in (2, 6, 9)], total=[],
                alt=lambda r, c: (f"={ref(r, c - 1)}-{ref(r + 1, c - 2)}", lambda: m.v(s, r, c - 1) - m.v(s, r + 1, c - 2)), hide=(s, 4))


def plant(m, x, g, kind):
    s = x["s"]

    def pick(name):
        """A cell nothing else was planted in."""
        spot = g.choice([p for p in x[name] if p not in x["used"]])
        x["used"].add(spot)
        return spot
    if kind in ("typed", "noted"):
        r, c = pick("region")
        note = kind == "noted"
        m.put(s, r, c, round(m.v(s, r, c) * 1.13), note="Agreed with the owner, do not change" if note else None)
        m.fine.append((s, r, c)) if note else m.planted("typed", s, [(r, c)])
    elif kind == "pattern":
        r, c = pick("region")
        f, calc = x["alt"](r, c)
        m.put(s, r, c, f=f, calc=calc)
        m.planted("pattern", s, [(r, c)])
    elif kind == "total" and x["total"]:
        (r, c), a, b, col = g.choice(x["total"])
        a, b = (a + 1, b) if g.random() < .4 else (a, b - 1)
        m.total(s, r, c, a, col, b, col)
        m.planted("total", s, [(r, c)])
    elif kind == "twice" and "subs" in x:
        _, subs, r = x["subs"]
        for c in range(2, 15):
            m.total(s, r, c, 5, c, r - 1, c)
        m.planted("total", s, [(r, c) for c in range(2, 15)])
    elif kind == "text" and "inputs" in x:
        r, c = pick("inputs")
        m.put(s, r, c, str(m.raw(s, r, c)))
        m.planted("text", s, [(r, c)])
    elif kind == "error":
        r, c = pick("region")
        m.put(s, r, c, f=f"={ref(r, c - 1)}/{ref(r, 40)}", calc=lambda: 1 / 0)
        m.planted("error", s, [(r, c)])
        m.planted("pattern", s, [(r, c)], "optional")
    elif kind == "stale":
        r, c = pick("region")
        m.freeze(s, r, c, m.v(s, r, c) * .9)
        m.planted("stale", s, [(r, c)])
    elif kind == "link" and "inputs" in x:
        r, c = pick("inputs")
        v = m.raw(s, r, c)
        m.put(s, r, c, f=f"=[{m.link('plans/last_plan.xlsx')}]Plan!B7", calc=lambda: v)
        m.planted("links", s, [(r, c)])
    elif kind == "hidden" and "hide" in x:
        m.sheets[s]["rows"].add(x["hide"][1])
        m.planted("hidden", s, [(x["hide"][1], c) for c in range(1, 15)])
    elif kind == "dates" and "dates" in x:
        spots = g.sample(x["dates"], 2)
        for r, c in spots:
            m.put(s, r, c, f"{m.raw(s, r, c):%d/%m/%Y}")
        m.planted("dates", s, spots)
    elif kind == "lookup" and "lookup" in x:
        t, spots = x["lookup"]
        m.row(t, 3, 1, [200, "High"])
        m.row(t, 4, 1, [50, "Normal"])
        m.planted("lookup", s, spots)
    elif kind == "units" and "percents" in x:
        r, c = g.choice(x["percents"])
        m.put(s, r, c, 35, fmt="0%")
        m.planted("units", s, [(r, c)])
    elif kind == "constant":
        spots = [p for p in x["region"] if m.cells[(s, *p)][1]]
        for r, c in spots:
            f, calc = m.cells[s, r, c][1:3]
            m.put(s, r, c, f=f"=({f[1:]})*1.175", calc=lambda calc=calc: calc() * 1.175)
        m.planted("constant", s, spots)


# An error spreads to everything after it, so it's planted last
KINDS = ["constant", "typed", "noted", "pattern", "total", "twice", "text", "stale", "link", "hidden", "dates", "lookup", "units", "error"]


def workbooks(count=70, seed=11):
    for i in range(count):
        g = random.Random(seed * 1000 + i)
        make = [budget, stock, timesheet, loan, prices, cash, versus][i % 7]
        m = Made(f"tune_{i + 1:02d}_{make.__name__}")
        x = make(m, g)
        x["used"] = set()
        for kind in sorted(g.sample(KINDS, 0 if i % 6 == 5 else g.randint(2, 4)), key=KINDS.index):
            plant(m, x, g, kind)
        yield m
