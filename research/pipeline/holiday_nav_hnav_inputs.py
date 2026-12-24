"""Prices and dividends from "Holiday NAV Prices.xlsx" / "Holiday NAV Dividend.xlsx".

The manager's two files (Drive, Oct-2026) that the holiday NAV is now run on,
in place of the "All stocks prices HH" export and dividend.xlsx. Both are one
sheet, one row per security, one column per day:

  Price     row 10 = an Excel date serial per column (no label row), data from
            row 12: name, ISIN, exchange ('NSE', 'BSE', 'NasdaqGS', 'Tokyo' ...),
            then the close. Overseas shares are in rupees, at the SAME day's
            close abroad. Indian closes are restated for every split and bonus
            up to the export date (Reliance's 31-Mar-2023 close reads 1,165.525,
            half NSE's 2,331.05, because of the 1:1 bonus of Oct-2024) -- but NOT
            for demergers (Reliance is not cut on 20-Jul-2023 for Jio Financial,
            and Jio Financial has no price until it listed on 21-Aug-2023).
            Hindustan Construction is also restated for its two rights issues
            (x0.808 / x0.842 against NSE before Mar-2024 / Dec-2025); that is
            the one name where the file is adjusted for something that is not a
            split or bonus, and it is used as the file has it.
  Dividend  row 10 = the ex-date serial per column, data from row 11: name,
            ISIN, then Rs per share AS DECLARED on that ex-date (Reliance's
            Rs 9 of Aug-2023, not the Rs 4.50 dividend.xlsx restated it to).
            Overseas dividends in rupees -- and those ARE restated for splits
            (Suzuki's Mar-2023 dividend reads Rs 7.76, a quarter of the yen
            amount before its 1:4 split of Mar-2024), matching the file's
            Suzuki prices, which are restated the same way.

So the engine (holiday_nav.load_inputs, prices="hnav") multiplies every
Indian close back up by the splits and bonuses still to come, which turns it
into NSE's actual close -- checked for every holding of both funds on every
day: they agree to the paisa except Hindustan Construction (rights, above) --
and the share counts then follow the corporate actions at their ratios, as
they do on NSE closes. Nothing in this script adjusts anything; it only reads.

When a name is listed more than once (NSE and BSE rows), NSE's row is kept,
then BSE's, then the first the file gives.

Output, next to the other inputs:
  prices-hnav.csv.gz    isin,date,close,exchange   (gitignored: 26 MB)
  dividends-hnav.csv    isin,ex_date,amount,company

Run:  python pipeline/holiday_nav_hnav_inputs.py "Holiday NAV Prices.xlsx" "Holiday NAV Dividend.xlsx"
"""
import argparse
import gzip
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from holiday_nav_extract import OUT_DIR, excel_date, iter_sheet   # noqa: E402

PRICES_OUT = os.path.join(OUT_DIR, "prices-hnav.csv.gz")
DIVIDENDS_OUT = os.path.join(OUT_DIR, "dividends-hnav.csv")
RANK = {"NSE": 0, "BSE": 1}
NAME, ISIN, EXCH = 0, 1, 2


def read(path, sheet, exchange_col=True):
    """{isin: (name, exchange, {date: value})}, one row per ISIN.

    The date row is the first row with more than a hundred numbers in it --
    the serials -- so a title or a blank row above it does not matter.
    Blank cells ('' in the export) and zeros are no value."""
    dates = None
    best = {}
    for _, cells in iter_sheet(path, sheet):
        if dates is None:
            serials = {ci: v for ci, v in cells.items() if isinstance(v, float)}
            if len(serials) > 100:
                dates = {ci: excel_date(v) for ci, v in serials.items()}
            continue
        isin = cells.get(ISIN)
        if not isinstance(isin, str) or not isin.strip():
            continue
        isin = isin.strip()
        exch = str(cells.get(EXCH, "")).strip() if exchange_col else ""
        values = {dates[ci]: v for ci, v in cells.items()
                  if ci in dates and isinstance(v, float) and v > 0}
        if not values:
            continue
        rank = RANK.get(exch, 9)
        if isin in best and best[isin][0] <= rank:
            continue
        best[isin] = (rank, str(cells.get(NAME, "")).strip(), exch, values)
    if dates is None:
        raise ValueError(f"no row of date serials in {path} [{sheet}]")
    return {isin: (nm, ex, v) for isin, (_, nm, ex, v) in best.items()}


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("prices_xlsx")
    ap.add_argument("dividends_xlsx")
    a = ap.parse_args(argv)

    prices = read(a.prices_xlsx, "Price")
    with gzip.open(PRICES_OUT, "wt", newline="", encoding="utf-8") as fh:
        fh.write("isin,date,close,exchange\n")
        for isin in sorted(prices):
            _, exch, closes = prices[isin]
            for d in sorted(closes):
                fh.write(f"{isin},{d.isoformat()},{closes[d]!r},{exch}\n")
    days = {d for _, _, c in prices.values() for d in c}
    print(f"prices: {len(prices)} ISINs, {min(days)} .. {max(days)} -> "
          f"{os.path.relpath(PRICES_OUT)}", file=sys.stderr)

    # the reader the tile's dividend uploads go through (holiday_nav_batch.
    # extract_dividends): the file replaces the ex-dates it covers and keeps
    # the rest, so a hand run here cannot drop dividends uploaded since, and
    # the full file gives exactly what read() wrote here until Oct-2026
    # (14,960 rows, checked)
    import holiday_nav_batch
    holiday_nav_batch.extract_dividends(a.dividends_xlsx)


if __name__ == "__main__":
    main()
