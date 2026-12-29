#!/usr/bin/env python3
"""List the likely mistakes in an Excel workbook. The workbook is only read, never changed.

    python run.py                    a demo on two made-up budgets: one with mistakes, one without
    python run.py FILE.xlsx [more]   your own
"""
import argparse
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
try:
    from checker import report
    from checker.book import Stop, load
    from checker.checks import look
except ModuleNotFoundError as e:
    if e.name != "openpyxl":
        raise
    sys.exit("This needs openpyxl to read Excel files. Run: pip install openpyxl")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="*", type=Path)
    ap.add_argument("--out", type=Path, default=HERE / "output", help="folder for the page and the list (default: output/)")
    a = ap.parse_args(argv)
    if len({p.stem.lower() for p in a.files}) < len(a.files):
        print("Stopped: two of the files have the same name. Check them one at a time, so neither result replaces the other.")
        return 2
    files = a.files or sorted((HERE / "samples").glob("*.xlsx"))
    pages, failed = [], False
    for p in files:
        start = time.time()
        try:
            book = load(p)
            found, c = look(book)
            page, _ = report.write(book, found, c, a.out)
        except Stop as why:
            print(f"{p.name}: stopped. {why}")
            failed = True
            continue
        except PermissionError:
            print(f"{p.name}: stopped. The results couldn't be saved. Close the last report if it's open in Excel.")
            failed = True
            continue
        n = [sum(f.level == k and not f.noted for f in found) for k in (3, 2, 1)]
        print(f"{p.name}: {n[0]} to check first, {n[1]} worth a look, {n[2]} good to know ({time.time() - start:.1f} s)")
        pages.append(page)
    if pages:
        print("\nOpen:\n" + "\n".join(f"  {p}" for p in pages) + f"\nThe same findings are in a .csv next to {'each page' if len(pages) > 1 else 'it'}.")
    return 2 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
