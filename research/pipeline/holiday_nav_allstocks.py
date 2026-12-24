"""Daily closes from the "All stocks prices HH" Morningstar export, for the holiday NAV.

This export sits in the same Drive folder as the Holiday NAV workbook
("All stocks prices HH (1).xlsx", 77 MB), and Parag Parikh Flexi Cap is to be
priced from this file, not from the Price sheet inside the workbook.
The two are the same kind of file -- Morningstar daily closes, one row per
(security, exchange), one column per calendar day -- but exported on
different days, and a Morningstar export restates every close before a
split, bonus or demerger to the share as it is ON THE EXPORT DATE. This one
was exported 23-Sep-2026; the workbook's Price sheet earlier. A company that
split or issued bonus shares between the two exports therefore shows a
different 2023 price in each, and checked line by line against the holdings
file the workbook's sheet looked wrong. Returns come out the same from either
(the holiday NAV holds disclosed VALUE, and shares = value / day-0 price), but
the prices on the sheet should be the ones the manager checks against.

Layout, which differs from the workbook's Price sheet:
  * TWO sheets, Sheet1 = 1-Jan-2023 .. 31-Aug-2025 and Sheet2 = 31-Aug-2025 ..
    22-Sep-2026, with the same header shape (Group/Investment, ISIN, Exchange,
    IPO Date, 'Daily Closing Price dd/mm/yyyy' ...). The day is read from each
    column's LABEL: there is no serial-date row under the header here.
  * Each sheet lists its own set of rows in its own order (20 Microns is NSE
    then BSE on Sheet1, BSE then NSE on Sheet2), so rows are matched by ISIN
    and exchange, never by position.

One exchange per ISIN, NSE first, then BSE, then whatever the export gives --
and the SAME exchange on both sheets wherever both have it, so a series never
jumps between NSE's and BSE's close at the sheet boundary.

Output: datadump/holiday-nav/prices-allstocks.csv.gz  isin,date,close,exchange
(gitignored like prices.csv.gz; rebuilt from the Drive file in ~10 minutes).

Run:  python pipeline/holiday_nav_allstocks.py "All stocks prices HH (1).xlsx"
"""
import argparse
import datetime as dt
import gzip
import os
import re
import sys
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from holiday_nav_extract import EXCHANGE_RANK, OUT_DIR, iter_sheet   # noqa: E402

OUT = os.path.join(OUT_DIR, "prices-allstocks.csv.gz")
LABEL = re.compile(r"Daily Closing Price (\d{2})/(\d{2})/(\d{4})")


def read_sheet(path, sheet):
    """{(isin, exchange): {date: close}} for one sheet."""
    isin_col = exch_col = None
    dates = {}
    out = {}
    for _, cells in iter_sheet(path, sheet):
        if isin_col is None:
            if "ISIN" in cells.values():
                for ci, v in cells.items():
                    if v == "ISIN":
                        isin_col = ci
                    elif v == "Exchange":
                        exch_col = ci
                    elif isinstance(v, str) and LABEL.match(v):
                        dd, mm, yyyy = LABEL.match(v).groups()
                        dates[ci] = dt.date(int(yyyy), int(mm), int(dd))
            continue
        isin = cells.get(isin_col)
        if not isinstance(isin, str) or not isin.strip():
            continue                     # a group label ('Unclassified')
        exch = cells.get(exch_col) or ""
        closes = {dates[ci]: v for ci, v in cells.items()
                  if ci in dates and isinstance(v, float) and v > 0}
        if closes:
            out.setdefault((isin.strip(), exch), {}).update(closes)
    return out


def merge(sheets):
    """{isin: (exchange, {date: close})}: the best-ranked exchange that has
    closes, the same one across sheets where it can be."""
    by_isin = defaultdict(lambda: defaultdict(dict))
    for s in sheets:
        for (isin, exch), closes in s.items():
            by_isin[isin][exch].update(closes)
    out = {}
    for isin, exchs in by_isin.items():
        exch = min(exchs, key=lambda e: (EXCHANGE_RANK.get(e, 9), -len(exchs[e])))
        closes = dict(exchs[exch])
        # a day the chosen exchange has no close but another does (NSE halted,
        # BSE traded) is filled from the next best, never overwriting
        for e in sorted(exchs, key=lambda e: EXCHANGE_RANK.get(e, 9)):
            for d, c in exchs[e].items():
                closes.setdefault(d, c)
        out[isin] = (exch, closes)
    return out


def write(prices, path=OUT):
    with gzip.open(path, "wt", newline="", encoding="utf-8") as fh:
        fh.write("isin,date,close,exchange\n")
        for isin in sorted(prices):
            exch, closes = prices[isin]
            for d in sorted(closes):
                fh.write(f"{isin},{d.isoformat()},{closes[d]},{exch}\n")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("xlsx")
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args(argv)
    sheets = [read_sheet(a.xlsx, s) for s in ("Sheet1", "Sheet2")]
    prices = merge(sheets)
    write(prices, a.out)
    days = {d for _, c in prices.values() for d in c}
    print(f"{len(prices)} ISINs, {min(days)} .. {max(days)} -> {os.path.relpath(a.out)}",
          file=sys.stderr)


if __name__ == "__main__":
    main()
