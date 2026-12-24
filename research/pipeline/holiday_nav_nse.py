"""Actual NSE closes for every Indian holding of the funds the holiday NAV runs.

The Morningstar export the manager's workbook prices from is ADJUSTED: every
close before a split, bonus or demerger is restated to the share as it is
today. Bajaj Finance closed at Rs 5,616.80 on 31-Mar-2023; the export says
561.68, because a 1:2 split and a 4:1 bonus in 2025 since made each 2023
share ten. Returns come out right that way, but the prices on the sheet are
not prices anyone traded at, and checked against an exchange file every name
with a corporate action looks wrong. This reads what NSE itself published:
its daily bhavcopy, one file a trading day, the close of every listed share.

ISIN FIRST, SYMBOL SECOND. The holdings files carry each company's CURRENT
ISIN, and a split or face-value change gives a share a new one (Bajaj
Finance: INE296A01024 until 2025, INE296A01032 after). So each holding is
matched by its ISIN where NSE lists it, and on days it does not, by the NSE
symbol that ISIN trades under in the latest file it appears in. Shares in
other series than EQ (BE, BZ ...) count: a stock moved to trade-for-trade is
still the same share.

Output: datadump/holiday-nav/nse-closes.csv  isin,date,close,symbol
The bhavcopy zips are cached in research/.nse-bhavcopy-cache/ (ignored).

Run:  python pipeline/holiday_nav_nse.py --start 2023-03-31 --end 2026-07-31
"""
import argparse
import concurrent.futures as cf
import csv
import datetime as dt
import io
import os
import sys
import time
import urllib.error
import urllib.request
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import holiday_nav as h                                       # noqa: E402

ARCHIVE = "https://nsearchives.nseindia.com/content"
CACHE = os.path.join(os.path.dirname(HERE), ".nse-bhavcopy-cache")
NEW_FORMAT = dt.date(2024, 7, 8)          # NSE's UDiFF bhavcopy replaced the old one here
OUT = os.path.join(h.DATA, "nse-closes.csv")
FUNDS = ["Parag Parikh Flexi Cap Fund-Reg(G)", "HDFC Flexi Cap Fund(G)"]


def bhav_name(d):
    if d >= NEW_FORMAT:
        return f"BhavCopy_NSE_CM_0_0_0_{d:%Y%m%d}_F_0000.csv.zip", f"{ARCHIVE}/cm"
    mon = d.strftime("%b").upper()
    return f"cm{d:%d}{mon}{d.year}bhav.csv.zip", f"{ARCHIVE}/historical/EQUITIES/{d.year}/{mon}"


def fetch(d, tries=4):
    """Path of the day's bhavcopy, or None on an exchange holiday (404)."""
    fn, base = bhav_name(d)
    path = os.path.join(CACHE, fn)
    if os.path.exists(path):
        return path
    for i in range(tries):
        try:
            req = urllib.request.Request(f"{base}/{fn}", headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=60) as r:
                data = r.read()
            with open(path + ".part", "wb") as fh:
                fh.write(data)
            os.replace(path + ".part", path)
            return path
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
            time.sleep(2 ** i)
        except Exception:                                     # noqa: BLE001
            time.sleep(2 ** i)
    raise RuntimeError(f"could not fetch NSE bhavcopy for {d}")


def rows(path):
    """(isin, symbol, series, close) for every share in one bhavcopy."""
    z = zipfile.ZipFile(path)
    text = z.read(z.namelist()[0]).decode("utf-8", "replace")
    for r in csv.DictReader(io.StringIO(text)):
        if "ClsPric" in r:                                    # UDiFF, from Jul-2024
            yield r["ISIN"].strip(), r["TckrSymb"].strip(), r["SctySrs"].strip(), float(r["ClsPric"])
        else:
            yield r["ISIN"].strip(), r["SYMBOL"].strip(), r["SERIES"].strip(), float(r["CLOSE"])


SERIES_RANK = {"EQ": 0, "BE": 1, "BZ": 2, "SM": 3, "ST": 4}


def build(isins, start, end, workers=8):
    os.makedirs(CACHE, exist_ok=True)
    days = [start + dt.timedelta(days=i) for i in range((end - start).days + 1)]
    days = [d for d in days if d.weekday() < 5]
    with cf.ThreadPoolExecutor(workers) as ex:
        paths = dict(zip(days, ex.map(fetch, days)))
    trading = [d for d in days if paths[d]]

    by_isin, by_sym = {}, {}
    for d in trading:
        day_isin, day_sym = {}, {}
        for isin, sym, ser, close in rows(paths[d]):
            if ser not in SERIES_RANK:
                continue
            rank = SERIES_RANK[ser]
            if isin in isins and (isin not in day_isin or rank < day_isin[isin][0]):
                day_isin[isin] = (rank, close, sym)
            if sym not in day_sym or rank < day_sym[sym][0]:
                day_sym[sym] = (rank, close, isin)
        by_isin[d], by_sym[d] = day_isin, day_sym

    symbol = {}                               # each ISIN's symbol, from the latest day it trades
    for d in reversed(trading):
        for isin, (_, _, sym) in by_isin[d].items():
            symbol.setdefault(isin, sym)

    out = {}
    for isin in isins:
        series = {}
        for d in trading:
            if isin in by_isin[d]:
                series[d] = (by_isin[d][isin][1], by_isin[d][isin][2])
            elif isin in symbol and symbol[isin] in by_sym[d]:
                series[d] = (by_sym[d][symbol[isin]][1], symbol[isin])
        if series:
            out[isin] = series
    return out, trading


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--start", default="2023-03-31")
    ap.add_argument("--end", default="2026-07-31")
    a = ap.parse_args(argv)
    start, end = dt.date.fromisoformat(a.start), dt.date.fromisoformat(a.end)
    isins = set()
    for f in FUNDS:
        for ln in h.load_holdings(os.path.join(h.DATA, "portfolio hn.xlsx"), f, start):
            if ln.isin and ln.isin.startswith("IN"):
                isins.add(ln.isin)
    out, trading = build(isins, start, end)
    with open(OUT, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["isin", "date", "close", "symbol"])
        for isin in sorted(out):
            for d in sorted(out[isin]):
                w.writerow([isin, d.isoformat(), out[isin][d][0], out[isin][d][1]])
    missing = sorted(isins - set(out))
    print(f"{len(trading)} trading days; {len(out)} of {len(isins)} ISINs found on NSE"
          f"{'; not found: ' + ', '.join(missing) if missing else ''} -> {os.path.relpath(OUT)}",
          file=sys.stderr)


if __name__ == "__main__":
    main()
