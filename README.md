# Spreadsheet Checker

Reads an Excel workbook people rely on, such as a budget or a price list, and lists the likely mistakes in it: which cell, what looks wrong, why it matters and what to look at. It only reads the workbook and never changes it.

![The page for a budget with planted mistakes: seven to check first, listed with a small picture of the cells around each one](docs/report.png)

The companies and numbers here are all made up.

## Try it

Needs Python 3.9 or later, and `pip install openpyxl`.

```
python run.py
```

It checks two made-up budgets, one with mistakes and one without, and tells you which pages to open. For your own:

```
python run.py budget.xlsx
```

You get one page and one list (`.csv`). Everything stays on your computer.

## How it works

1. **Read** every filled cell, with its formula and the result Excel last saved.
2. **Compare** each formula with its neighbours in a form that ignores copying, so `=B2*C2` in row 2 and `=B3*C3` in row 3 count as the same.
3. **Trace** which cells feed which, through to the final numbers that nothing else uses.
4. **Rank** by how much each finding could change those numbers.

If a note beside a cell says it's deliberate, the finding moves to "Probably on purpose".

## What it checks

| Check | Example |
|---|---|
| Typed number among formulas | 9,500 typed over a growth formula |
| Formula that breaks the pattern | One month uses the wrong rate |
| Total that misses or repeats rows | The last product isn't in the sum, or a subtotal is added twice |
| Number stored as text | "2,150" that SUM skips |
| Error value | Where it starts, and how far it spreads |
| Lookup that can pick the wrong row | Nearest match on a list that isn't sorted |
| Saved result doesn't match its formula | The file was saved without recalculating |
| Different units in one column | 8 beside 0.1, or euros added to dollars |
| Date stored as text | Including day and month in mixed order |
| Depends on another workbook | Named, never opened |
| Hidden cells that count | A hidden row still in a visible total |
| Same number typed into many formulas | A tax rate in six or more formulas |

Saved results are only checked for formulas made of + − × ÷ ^ %, comparisons, and SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, SUMPRODUCT, ABS, INT, ROUND, ROUNDUP, ROUNDDOWN, IF, AND, OR, NOT and IFERROR. The page says how many that covered.

## How well it does

It was tuned on 70 made-up workbooks, then scored on two sets it hadn't seen. Each was scored once before anything was fixed for it:

| Unseen set | Planted mistakes caught | False alarms per workbook | Caught after fixes |
|---|---|---|---|
| First: 100 workbooks, 10 layouts | **198 of 223** | **0.53** | 215, no false alarms |
| Second: 60 workbooks, 6 new layouts | **131 of 137** | **0.35** | 134, one false alarm |

**Go by the bold columns.** The last one is flattering, because by then the checks had been fixed for those very workbooks.

Both first runs together, by check:

| Check | Caught | False alarms per workbook |
|---|---|---|
| Total that misses or repeats rows | 82 of 92 | 0.26 |
| Typed number among formulas | 70 of 75 | 0.06 |
| Formula that breaks the pattern | 42 of 50 | 0.14 |
| Number stored as text | 31 of 32 | 0 |
| Saved result doesn't match | 25 of 27 | 0 |
| Same number in many formulas | 21 of 21 | 0 |
| Hidden cells that count | 18 of 18 | 0 |
| Different units in one column | 11 of 14 | 0 |
| Error value | 13 of 13 | 0 |
| Lookup, text date, other workbook | 8 of 8, 4 of 6, 4 of 4 | 0 |

- **False alarms come in bunches.** In the second set, 20 of the 21 came from one layout, where income sits right above a total of costs. If your layout is one it misreads, expect several at once.
- Nearly all the false alarms were marked "check first", so the ranking doesn't filter them out.
- Some misses were the scoring's fault: the right cell was found but listed under another heading, or two planted mistakes were reported as one. They still count as misses above. The scoring was corrected after the first set, so the last column isn't quite like for like.

**What flatters these numbers:** the same AI wrote the checks and the test workbooks. The unseen sets use a different style and their own calculator, but the same idea of what a mistake looks like. The sheets are small and tidy, and each has at most a handful of mistakes. No real company's workbook has been tried. Copies of the two sample budgets opened and saved by Excel itself were read correctly.

The full first runs, with every miss and false alarm: [first](docs/first_unseen_run.txt), [second](docs/second_unseen_run.txt).

```
python tests/run_all.py                49 tests, about 25 seconds
python scoring/score.py --show         the second set, with every miss (also: first, tuning)
python tests/browser_check.py          optional: opens the pages in Chrome (needs Playwright)
```

## Limits

- **A clean page isn't proof.** It can't tell that a price is wrong if it's a plausible number in the right place.
- It needs at least three matching formulas nearby to see a pattern.
- 5 beside 0.05 is only questioned if the heading or the format says it's a percentage.
- Saved results are needed for most checks. A file made by other software may have none until Excel opens and saves it. The page says so.
- References built from text (`INDIRECT`, `OFFSET`) can't be traced, so what depends on them is undercounted.
- Rows folded under a + button aren't called hidden. Pivot tables, charts and conditional formatting aren't checked.
- It refuses password-protected files, old `.xls` files, anything over 60 MB or that unpacks to more than 250 MB, and more than 400,000 filled cells. Empty formatted cells don't count. 150,000 cells took about 11 seconds.
- Macros are never run, and other workbooks are never opened.

---

The page's look comes from the [Single-File Dashboard Kit](https://github.com/DylanKSCM/single-file-dashboard-kit), copied into `checker/page/kit`.

*Built by Dylan Krpan. Everything here is made up.*
