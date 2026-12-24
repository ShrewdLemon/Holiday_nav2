"""A fund's NAV and flow series for the days the manager's workbook does not cover.

The IT run in the manager's workbook gives HDFC Flexi Cap a DAILY flow series,
but only for 1-Apr-2024 to 31-Dec-2025. A run from 31-Mar-2023 to 31-Jul-2026
needs the rest, and the rest is built here from what we do have:

  NAV   AMFI's daily NAV (api.mfapi.in, the same source fetch_nav.py falls back
        to), for EVERY day, and it replaces the workbook's where both exist.
        It agrees with the IT run's HDFC Flexi 'Actual NAV' to the paisa on all
        433 days the two share; the workbook's Parag Parikh NAV sheet is off on
        two (26-Dec-2024, and 31-Mar-2025, a year-end), and AMFI is the
        official figure.
  flow  MONTHLY, from month-end AUM (datadump/legacy/aumHistory.json):
            flow(m) = AUM(m) - AUM(m-1) x NAV(m) / NAV(m-1)
        -- the money that came in beyond what last month's AUM grew to at this
        month's NAV -- booked on the month's last NAV day. That is the
        manager's own Process sheet's assumption ("the monthly net flows are
        incorporated only on the last day of the month"), used here only where
        no daily figure exists.

WHY MONTHLY FLOWS ARE GOOD ENOUGH. The holiday NAV does not depend on flows:
new money buys the same mix at today's prices and gets units at today's NAV,
so it moves AUM and units together and leaves the NAV where it was. Flows
reach the NAV only second-hand -- whole-share rounding, and the fee is charged
on a bigger or smaller fund the same percentage either way. Getting a month's
flow on the wrong day moves the holiday NAV by rounding, not by returns.

A month with no AUM yet published (Jun- and Jul-2026 as of this writing) gets
no flow, and says so.

Output: datadump/holiday-nav/fund-series-extra.csv, same columns as
fund-series.csv plus flow_source. holiday_nav.load_series reads it AFTER
fund-series.csv and only for dates that file does not have, so the daily IT
series always wins where it exists, and holiday_nav_extract.py (which owns
fund-series.csv and rewrites it whole) never erases this.

Run:  python pipeline/holiday_nav_series.py --fund "HDFC Flexi Cap Fund(G)" \\
          --start 2023-03-31 --end 2026-07-31
"""
import argparse
import csv
import datetime as dt
import json
import os
import sys
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import holiday_nav as h                                       # noqa: E402

LEGACY = os.path.join(os.path.dirname(HERE), "datadump", "legacy")
EXTRA = os.path.join(h.DATA, "fund-series-extra.csv")
COLS = ["fund", "date", "nav", "aum", "flow", "reference_holiday_nav", "flow_source"]


def amfi_nav(isin, cache=None):
    """{date: NAV} for the scheme with this growth ISIN, via api.mfapi.in."""
    codes = json.load(open(os.path.join(LEGACY, "mfapiCodes.json"), encoding="utf-8"))
    code = codes[isin]
    if cache and os.path.exists(cache):
        raw = json.load(open(cache, encoding="utf-8"))
    else:
        with urllib.request.urlopen(f"https://api.mfapi.in/mf/{code}", timeout=60) as r:
            raw = json.load(r)
        if cache:
            json.dump(raw, open(cache, "w", encoding="utf-8"))
    if raw["meta"].get("isin_growth") != isin:
        raise ValueError(f"mfapi {code} is {raw['meta'].get('isin_growth')}, not {isin}")
    return {dt.datetime.strptime(x["date"], "%d-%m-%Y").date(): float(x["nav"])
            for x in raw["data"]}


def month_end_aum(fund):
    """({(y, m): AUM Cr}, isin) from the legacy month-end AUM history."""
    f = json.load(open(os.path.join(LEGACY, "aumHistory.json"), encoding="utf-8"))["funds"][fund]
    return {(p[0] // 100, p[0] % 100): p[1] for p in f["points"]}, f["isin"]


def build(fund, start, end, cache=None):
    aum, isin = month_end_aum(fund)
    nav = amfi_nav(isin, cache)
    have, _ = h.load_series(os.path.join(h.DATA, "fund-series.csv"), fund) \
        if _has_fund(fund) else ({}, {})
    days = sorted(d for d in nav if start <= d <= end)

    # last NAV day of each month, and that day's NAV: month m's flow lands there
    last = {}
    for d in sorted(nav):
        last[(d.year, d.month)] = d
    daily_months = {(d.year, d.month) for d, x in have.items() if x.flow not in (None, 0.0)}

    rows, notes = [], []
    for d in days:
        if d in have:
            # the daily series has this day's flow; AMFI's NAV is still the
            # official one and replaces the workbook's (Parag Parikh's had
            # 31-Mar-2025 as 78.8834 against AMFI's 78.9232 -- a year-end)
            rows.append({"fund": fund, "date": d.isoformat(), "nav": nav[d], "aum": "",
                         "flow": "", "reference_holiday_nav": "", "flow_source": "NAV only"})
            continue
        ym = (d.year, d.month)
        flow, src = 0.0, ""
        if d == last.get(ym) and d != start and ym not in daily_months:
            prev = (ym[0] - (ym[1] == 1), 12 if ym[1] == 1 else ym[1] - 1)
            if ym in aum and prev in aum and prev in last:
                flow = aum[ym] - aum[prev] * nav[d] / nav[last[prev]]
                src = "monthly, from month-end AUM"
            else:
                src = "none: month-end AUM not published"
                notes.append(f"{ym[0]}-{ym[1]:02d}: no month-end AUM, no flow booked")
        rows.append({"fund": fund, "date": d.isoformat(), "nav": nav[d],
                     "aum": aum.get(ym) if d == last.get(ym) else "",
                     "flow": flow, "reference_holiday_nav": "", "flow_source": src})
    return rows, notes


def _has_fund(fund):
    path = os.path.join(h.DATA, "fund-series.csv")
    if not os.path.exists(path):
        return False
    with open(path, newline="", encoding="utf-8") as fh:
        return any(r["fund"] == fund for r in csv.DictReader(fh))


def write(rows, fund, path=EXTRA):
    """Replace this fund's rows in the extra file, keep everyone else's."""
    keep = []
    if os.path.exists(path):
        with open(path, newline="", encoding="utf-8") as fh:
            keep = [r for r in csv.DictReader(fh) if r["fund"] != fund]
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=COLS)
        w.writeheader()
        for r in sorted(keep + rows, key=lambda r: (r["fund"], r["date"])):
            w.writerow({k: r.get(k, "") for k in COLS})


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--fund", default="HDFC Flexi Cap Fund(G)")
    ap.add_argument("--start", default="2023-03-31")
    ap.add_argument("--end", default="2026-07-31")
    ap.add_argument("--cache", default=None, help="keep/read the mfapi JSON here")
    a = ap.parse_args(argv)
    rows, notes = build(a.fund, dt.date.fromisoformat(a.start),
                        dt.date.fromisoformat(a.end), a.cache)
    write(rows, a.fund)
    for n in notes:
        print("note:", n, file=sys.stderr)
    booked = [r for r in rows if r["flow_source"].startswith("monthly")]
    print(f"{len(rows)} days written for {a.fund}, {len(booked)} monthly flows booked "
          f"-> {os.path.relpath(EXTRA)}", file=sys.stderr)


if __name__ == "__main__":
    main()
