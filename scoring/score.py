#!/usr/bin/env python3
"""Score the checks on made-up workbooks with known mistakes.

    python scoring/score.py             the second unseen set
    python scoring/score.py first       the first unseen set (since used to fix things)
    python scoring/score.py tuning      the set the checks were tuned on
    add --show to list every miss and false alarm
"""
import argparse
import sys
import tempfile
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from checker.book import load                 # noqa: E402
from checker.checks import CHECKS, look       # noqa: E402
from scoring import second_set, tuning_set, unseen_set    # noqa: E402

SETS = {"tuning": tuning_set.workbooks, "first": unseen_set.workbooks, "second": second_set.workbooks}


def one(job):
    """Check one workbook and compare with its key: (name, caught, missed, false alarms, noted by mistake)."""
    which, i, keep = job
    m = next(x for n, x in enumerate(SETS[which]()) if n == i)
    with tempfile.TemporaryDirectory() as t:
        path = Path(keep or t) / f"{m.name}.xlsx"
        m.save(path)
        found, _ = look(load(path))
    used, caught, missed = [], [], []
    for check, sheet, spots, about in m.key:
        hits = [f for f in found if f.check == check and not f.noted and any(x.sheet == sheet and x.at in spots for x in f.cells)]
        used += hits
        if hits:
            caught.append((check, hits[0].level))
        elif about != "optional":
            missed.append((check, f"{sheet}!{sorted(spots)[0]}"))
    alarms = [(f.check, f"{f.sheet}!{f.where}: {f.what[:150]}", f.level) for f in found if not f.noted and f not in used]
    return m.name, caught, missed, alarms, len(m.key)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("which", nargs="?", choices=list(SETS), default="second")
    ap.add_argument("--show", action="store_true")
    ap.add_argument("--keep", type=Path, help="a folder to save the workbooks in")
    a = ap.parse_args()
    which = a.which
    n = sum(1 for _ in SETS[which]())
    with ProcessPoolExecutor(3) as pool:
        rows = list(pool.map(one, [(which, i, a.keep) for i in range(n)], chunksize=4))
    caught, missed, alarms = (Counter(x[0] for r in rows for x in r[k]) for k in (1, 2, 3))
    print(f"{n} workbooks, {which} set\n\n{'Check':<42}{'Planted':>8}{'Caught':>8}{'False alarms':>14}{'per workbook':>14}")
    for k in CHECKS:
        print(f"{CHECKS[k][0]:<42}{caught[k] + missed[k]:>8}{caught[k]:>8}{alarms[k]:>14}{alarms[k] / n:>14.2f}")
    c, w, f = sum(caught.values()), sum(missed.values()), sum(alarms.values())
    print(f"{'All':<42}{c + w:>8}{c:>8}{f:>14}{f / n:>14.2f}")
    print(f"\nWorkbooks with no planted mistake: {sum(not r[4] for r in rows)}, of which {sum(not r[4] and not r[3] for r in rows)} came back empty.")
    print(f"False alarms marked “check first”: {sum(x[2] == 3 for r in rows for x in r[3])}")
    if a.show:
        for r in rows:
            for x in r[2]:
                print(f"MISSED  {r[0]}  {x[0]}  {x[1]}")
            for x in r[3]:
                print(f"FALSE   {r[0]}  {x[0]}  {x[1]}")


if __name__ == "__main__":
    main()
