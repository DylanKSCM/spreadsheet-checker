#!/usr/bin/env python3
"""Write the two demo workbooks in samples/: a made-up company budget with planted mistakes, and the same budget without them."""
import random
import sys
from datetime import date
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE))
from scoring.unseen_set import MONTHS, Pad    # noqa: E402

COSTS = {"Workshop": ["Timber", "Fittings", "Finishes", "Tool hire"], "Premises": ["Rent", "Power", "Insurance", "Repairs"], "Selling": ["Advertising", "Trade fairs", "Delivery"]}


def company(name):
    p = Pad(name, random.Random(5))
    p.on("Assumptions")
    p.lay("A1", "Assumption|Value|Set on")
    for i, (n, v, f) in enumerate([("Sales growth each month", .015, "0.0%"), ("Cost growth each month", .01, "0.0%"), ("Payroll tax rate", .12, "0%"), ("Tax rate", .19, "0%")]):
        p.type(f"A{i + 2}", n)
        p.type(f"B{i + 2}", v, f)
        p.type(f"C{i + 2}", date(2026, 1, 5 + i))
    p.lay("A8", "Product|Discount\nBench|0.05\nDesk|0.1\nShelf|0.02\nStool|0.08\nTable|0.12")
    p.on("Sales")
    p.lay("A1", "Sales by product")
    p.lay("A3", "Product|Discount|" + "|".join(m[:3] for m in MONTHS) + "|Year")
    p.lay("A4", "Table\nDesk\nShelf\nStool\nBench")
    p.fill("B4:B8", "=VLOOKUP(A4,Assumptions!$A$9:$B$13,2,FALSE)", "0%")
    p.some("C4:C8", 9000, 34000, 100)
    p.fill("D4:N8", "=C4*(1+Assumptions!$B$2)", "#,##0")
    p.fill("O4:O8", "=SUM(C4:N4)", "#,##0")
    p.type("A9", "Total")
    p.fill("C9:O9", "=SUM(C4:C8)", "#,##0")
    p.on("Costs")
    p.lay("A1", "Costs by department")
    p.lay("A3", "Cost|" + "|".join(m[:3] for m in MONTHS) + "|Year")
    r, subs = 4, []
    for dept, lines in COSTS.items():
        p.type(f"A{r}", dept)
        for i, n in enumerate(lines):
            p.type(f"A{r + 1 + i}", n)
        a, b = r + 1, r + len(lines)
        p.some(f"B{a}:B{b}", 400, 3800, 20)
        p.fill(f"C{a}:M{b}", f"=B{a}*(1+Assumptions!$B$3)", "#,##0")
        p.fill(f"N{a}:N{b}", f"=SUM(B{a}:M{a})", "#,##0")
        p.type(f"A{b + 1}", f"{dept} total")
        p.fill(f"B{b + 1}:N{b + 1}", f"=SUM(B{a}:B{b})", "#,##0")
        subs.append(b + 1)
        r = b + 3
    p.type(f"A{r}", "All costs")
    p.fill(f"B{r}:N{r}", "=" + "+".join(f"B{q}" for q in subs), "#,##0")
    p.all_costs = r
    p.on("Staff")
    p.lay("A1", "Role|People|Yearly pay|Pay cost|Payroll tax|Total cost")
    p.lay("A2", "Joiner|6|34000\nFinisher|3|31000\nDriver|2|29000\nDesigner|2|41000\nOffice|3|30000\nApprentice|2|19000")
    p.fill("D2:D7", "=B2*C2", "#,##0")
    p.fill("E2:E7", "=D2*Assumptions!$B$4", "#,##0")
    p.fill("F2:F7", "=D2+E2", "#,##0")
    p.type("A9", "Total")
    p.type("B9", "=SUM(B2:B7)")
    p.fill("D9:F9", "=SUM(D2:D7)", "#,##0")
    p.on("Summary")
    p.lay("A1", "Year summary\n\nSales\nCosts\nStaff\nProfit before tax\nTax\nProfit\nProfit share of sales")
    for a, f in {"B3": "=Sales!O9", "B4": f"=Costs!N{r}", "B5": "=Staff!F9", "B6": "=B3-B4-B5", "B7": "=MAX(B6,0)*Assumptions!B5", "B8": "=B6-B7"}.items():
        p.type(a, f, "#,##0")
    p.type("B9", "=B8/B3", "0%")
    return p


def main():
    out = HERE / "samples"
    out.mkdir(exist_ok=True)
    company("company_budget_clean").m.save(out / "company_budget_clean.xlsx")
    p = company("company_budget")
    put = lambda s, a, v, *k, **kw: p.type(a, v, *k, sheet=s, **kw)
    put("Sales", "G5", 9500, "#,##0")                                        # typed over the growth formula
    put("Sales", "J7", 15000, "#,##0", note="Large order confirmed for August")   # the same, but on purpose
    put("Sales", "O9", "=SUM(O4:O7)", "#,##0")                               # misses the last product
    for r in range(4, 9):                                                    # nearest match, on a list that isn't sorted
        put("Sales", f"B{r}", f"=VLOOKUP(A{r},Assumptions!$A$9:$B$13,2)", "0%")
    for r, (n, v) in enumerate([("Table", .12), ("Desk", .1), ("Shelf", .02), ("Stool", 8), ("Bench", .05)], 9):   # and 8 beside 0.1
        put("Assumptions", f"A{r}", n)
        put("Assumptions", f"B{r}", v)
    put("Assumptions", "A8", "Product")
    put("Assumptions", "B8", "Discount rate")
    put("Assumptions", "C3", "14/01/2026")
    put("Costs", "B7", "2,150")                                              # text, so the total skips it
    put("Costs", "F12", "=E12*(1+Assumptions!$B$2)", "#,##0")                # the wrong growth rate
    p.m.sheets["Costs"]["rows"].add(20)
    p.m.link("plans/power_contract.xlsx")
    p.m.put("Costs", 12, 2, f="=[1]Prices!C4", calc=lambda: 1240)
    for r in range(2, 8):
        put("Staff", f"E{r}", f"=D{r}*0.12", "#,##0")                        # the rate typed into every row
    put("Summary", "A11", "Sales for each new product")
    put("Summary", "A12", "New products planned")
    put("Summary", "B11", "=B3/B12", "#,##0")                                # nothing in B12
    p.m.freeze("Summary", 8, 2, 402500)                                      # saved without recalculating
    p.m.save(out / "company_budget.xlsx")
    print(f"Wrote {out}")


if __name__ == "__main__":
    main()
