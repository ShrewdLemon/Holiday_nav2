"""Prices the Morningstar export does not carry: overseas shares, and a merged name.

Parag Parikh Flexi Cap held 17.3% of itself abroad on 31-Mar-2023 (Microsoft,
Alphabet, Amazon, Meta, Suzuki) and 8.1% in HDFC Ltd, and the price export the
manager's workbook was built on has none of them: it is Indian listings only,
and HDFC Ltd stopped trading in July 2023, before the export was taken. Run on
the export alone, a quarter of the fund would be "left out and spread over the
rest" by the day-0 rules -- a different portfolio, not the one that was frozen.

What this writes, next to the other inputs in datadump/holiday-nav/:

  prices-extra.csv     isin,date,close (Rs). Read by holiday_nav.load_prices
                       for ISINs the export does not have.
  dividends-extra.csv  isin,yyyymm,amount (Rs per share), same rule.
  isin-fixes.csv       name,isin: lines the holdings file gives no ISIN
                       (Meta, Suzuki), so they can be priced at all.
  corporate-actions.csv  every split, bonus, demerger and merger of a day-0
                       holding (CORPORATE ACTIONS below), read by
                       holiday_nav.load_corporate_actions; demerged companies'
                       prices go into prices-extra.csv.

OVERSEAS. Yahoo Finance daily closes, in the listing currency, times that
day's rate to the rupee (INR=X, JPYINR=X). A US close happens after Indian
markets shut, so Indian funds value US shares at the PREVIOUS US close; the
US close of day t is therefore dated t+1 here, and holiday_nav's "last close on
or before" carries it to the next Indian working day. Tokyo closes before
Mumbai opens, so a Japanese close keeps its own date. Yahoo's closes are
split-adjusted (Suzuki's 4-for-1 of 2024 is in them); the engine anchors each
holding on its disclosed VALUE, so the basis does not matter as long as
dividends are on the same one -- Yahoo's are. Dividends are GROSS: the fund
receives them net of the foreign withholding tax, so this slightly flatters the
holiday fund (US yields here are under 1%; at 25% withholding, a few basis
points a year on a 17% sleeve).

HDFC LTD. Merged into HDFC Bank on 1-Jul-2023, 42 HDFC Bank shares for every
25 HDFC Ltd. Until its last trading day (12-Jul-2023) it is priced at its OWN
NSE close, read by ISIN (INE001A01036) from NSE's daily bhavcopy -- the
exchange's own record, which agrees with the Morningstar "All stocks" file the
manager uses (Rs 2,625.50 on 31-Mar-2023, 2,628.95 on 3-Apr). After that,
doing nothing with HDFC Ltd means holding the HDFC Bank shares it became, so
the series continues as HDFC Bank's close x 42/25 -- times 2 more, because the
export's HDFC Bank series is restated for the 1:1 bonus of Aug-2025 (Rs
804.775 on 31-Mar-2023, the day NSE closed it at Rs 1,609.55). HDFC Ltd traded
2.9% under that conversion value on day 0 and 0.7% under it on its last day,
so the step from one to the other on 13-Jul-2023 is that last 0.7%, the
arbitrage closing as the new shares arrived. An earlier version of this file
had no source for HDFC Ltd's own closes and valued it as HDFC Bank from day 1,
putting the whole 2.9% on 3-Apr-2023; these closes replace that.

HDFC Ltd's own dividend -- Rs 44 a share, ex 16-May-2023 (NSE corporate
actions) -- is paid in; it is not in the Morningstar dividend data, which no
longer carries the company. HDFC Bank's follow from after the merger.

CORPORATE ACTIONS. The run holds REAL shares at the ACTUAL NSE close
(nse-closes.csv), so every split, bonus, demerger and merger of a day-0
holding is a change in the share count at the ratio it was done in,
written to corporate-actions.csv and applied by holiday_nav.run():
  split / bonus   shares x the multiplier (SPLITS_BONUSES)
  demerger        the new company's shares = parent shares x the ratio;
                  the parent's own shares do not change (DEMERGERS)
  merger          the new company's shares = old shares x the ratio, and
                  the old company's go to 0 (SUCCESSORS)
A price file restated for later corporate actions (Morningstar's) does not
fit this rule -- its share counts are not the fund's -- which is why the run
is priced from NSE's own closes. A demerged company is priced here, in
prices-extra.csv:

  * from the ex-date until it lists, at the value the exchange gave it: the
    parent's last close before the ex-date less the price NSE's special
    pre-open session discovered for the parent on the ex-date (the bhavcopy's
    OPEN that day), per new share. That is how Indian funds carry a demerged
    company before it trades (Reliance: 2,841.85 - 2,580.00 = 261.85 a Jio
    Financial share). It is NOT the gap the Morningstar adjustment implies
    (218.82 for Jio Financial): Morningstar used its own reference price.
  * from its first trading day, at its own NSE close (EQ, or BE in the
    trade-for-trade days new listings start in).

Run:  python pipeline/holiday_nav_supplements.py --start 2023-03-01 --end 2026-08-10
"""
import argparse
import csv
import datetime as dt
import gzip
import io
import json
import os
import sys
import time
import urllib.error
import urllib.request
import zipfile
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import holiday_nav as h                                       # noqa: E402

# isin -> (Yahoo symbol, currency, closes after Indian markets?)
OVERSEAS = {
    "US5949181045": ("MSFT", "USD", True),       # Microsoft
    "US02079K3059": ("GOOGL", "USD", True),      # Alphabet A
    "US0231351067": ("AMZN", "USD", True),       # Amazon
    "US30303M1027": ("META", "USD", True),       # Meta Platforms A
    "JP3397200001": ("7269.T", "JPY", False),    # Suzuki Motor
}
FX = {"USD": "INR=X", "JPY": "JPYINR=X"}

# lines the holdings file sends without an ISIN
ISIN_FIXES = {
    "Meta Platforms Registered Shares A": "US30303M1027",
    "Suzuki Motor Corporation": "JP3397200001",
}

# merged away: (old isin, new isin, new shares per old share in the export's
# basis, last month the old company paid its own dividends, the old company's
# own closes we do know)
SUCCESSORS = [
    # HDFC Ltd -> HDFC Bank: (old, new, new shares per old in the export's
    # basis, last day the old one traded, its own dividends {(y, m): Rs})
    ("INE001A01036", "INE040A01034", 42 / 25 * 2, dt.date(2023, 7, 12), {(2023, 5): 44.0}),
]
# the scheme's own ratio (SUCCESSORS' third column is it in the price file's
# basis, kept for the record) and names, for corporate-actions.csv
MERGER_RATIO = {"INE001A01036": 42 / 25}
MERGER_NAMES = {"INE001A01036": ("Housing Development Finance Corporation Ltd", "HDFC Bank Ltd")}
MERGER_TEXT = {"INE001A01036": "42 HDFC Bank shares for every 25 held"}

CA_COLS = ["isin", "company", "action", "ex_date", "announced", "multiplier", "new_isin", "new_company",
           "new_per_old", "parent_close_before", "parent_price_discovered", "new_value_until_listing",
           "listed"]

# Splits and bonuses of the two funds' day-0 holdings, 31-Mar-2023 to
# Oct-2026, from NSE's corporate-action records (index=equities). Each is a
# share-count multiplier on its ex-date: a split from Rs a to Rs b face value
# is x a/b, a bonus of x for every y held is x (1 + x/y). Checked against the
# Morningstar export: its closes over NSE's step by exactly 1/multiplier on
# each of these ex-dates, and on no other day except the four demergers below
# and one-day date slips (all names together, 15/16-Jan-2024, 18/19-Mar-2025,
# 2/5-May-2025). Hindustan Construction's rights issues (Mar-2024, Dec-2025)
# are not share-count changes and are not here.
# (isin, company, NSE ex-date, as announced, multiplier)
SPLITS_BONUSES = [
    ("INE752E01010", "Power Grid Corporation of India Ltd", dt.date(2023, 9, 12), "Bonus 1:3", 4 / 3),
    ("INE066F01020", "Hindustan Aeronautics Ltd", dt.date(2023, 9, 28), "Split Rs 10 to Rs 5", 2.0),
    ("INE171Z01026", "Bharat Dynamics Ltd", dt.date(2024, 5, 24), "Split Rs 10 to Rs 5", 2.0),
    ("INE338I01027", "Motilal Oswal Financial Services Ltd", dt.date(2024, 6, 10), "Bonus 3:1", 4.0),
    ("INE029A01011", "Bharat Petroleum Corporation Ltd", dt.date(2024, 6, 21), "Bonus 1:1", 2.0),
    ("INE094A01015", "Hindustan Petroleum Corporation Ltd", dt.date(2024, 6, 21), "Bonus 1:2", 1.5),
    ("INE736A01011", "Central Depository Services (India) Ltd", dt.date(2024, 8, 23), "Bonus 1:1", 2.0),
    ("INE089A01031", "Dr. Reddy's Laboratories Ltd", dt.date(2024, 10, 28), "Split Rs 5 to Re 1", 5.0),
    ("INE002A01018", "Reliance Industries Ltd", dt.date(2024, 10, 28), "Bonus 1:1", 2.0),
    ("INE584A01023", "NMDC Ltd", dt.date(2024, 12, 27), "Bonus 2:1", 3.0),
    # held by Parag Parikh on 31-Mar-2024 (the two-year run)
    ("INE203G01027", "Indraprastha Gas Ltd", dt.date(2025, 1, 31), "Bonus 1:1", 2.0),
    ("INE296A01032", "Bajaj Finance Ltd", dt.date(2025, 6, 16), "Split Rs 2 to Re 1", 2.0),
    ("INE296A01032", "Bajaj Finance Ltd", dt.date(2025, 6, 16), "Bonus 4:1", 5.0),
    ("INE208A01029", "Ashok Leyland Ltd", dt.date(2025, 7, 16), "Bonus 1:1", 2.0),
    ("INE040A01034", "HDFC Bank Ltd", dt.date(2025, 8, 26), "Bonus 1:1", 2.0),
    ("INE508G01029", "Time Technoplast Ltd", dt.date(2025, 9, 23), "Bonus 1:1", 2.0),
    ("INE258A01024", "BEML Ltd", dt.date(2025, 11, 3), "Split Rs 10 to Rs 5", 2.0),
    ("INE745G01043", "Multi Commodity Exchange of India Ltd", dt.date(2026, 1, 2), "Split Rs 10 to Rs 2", 5.0),
    ("INE237A01036", "Kotak Mahindra Bank Ltd", dt.date(2026, 1, 14), "Split Rs 5 to Re 1", 5.0),
    ("INE0J1Y01017", "Life Insurance Corporation of India", dt.date(2026, 5, 29), "Bonus 1:1", 2.0),
]

# demergers of day-0 holdings: (parent isin, parent, new company isin, new
# company, NSE ex-date, new shares per parent share)
DEMERGERS = [
    ("INE002A01018", "Reliance Industries Ltd", "INE758E01017", "Jio Financial Services Ltd",
     dt.date(2023, 7, 20), 1.0),
    ("INE154A01025", "ITC Ltd", "INE379A01028", "ITC Hotels Ltd", dt.date(2025, 1, 6), 0.1),
    ("INE155A01022", "Tata Motors Ltd (now Tata Motors Passenger Vehicles)", "INE1TAE01010",
     "Tata Motors Ltd (commercial vehicles; formerly TML Commercial Vehicles)",
     dt.date(2025, 10, 14), 1.0),
    ("INE030A01027", "Hindustan Unilever Ltd", "INE2KCE01013", "Kwality Wall's (India) Ltd",
     dt.date(2025, 12, 5), 1.0),
]

# merged into a company that had not listed yet, so build_mergers has no NSE
# close of the new company to look up on the day after the old one's last
# trade: (old isin, old company, record date = the day after its last trade,
# as announced, new isin, new company, new shares per old share, the new
# company's first trading day). Piramal Enterprises (held by Parag Parikh on
# 31-Mar-2024) merged into Piramal Finance, effective 16-Sep-2025
# (holiday_nav.MERGER_EFFECTIVE); PEL last traded 22-Sep, Piramal Finance
# first traded 7-Nov-2025, and until then the run values it at PEL's last
# close (holiday_nav.Inputs.standin; at nothing before Oct-2026).
UNLISTED_MERGERS = [
    ("INE140A01024", "Piramal Enterprises Ltd", dt.date(2025, 9, 23), "1 Piramal Finance share per share held",
     "INE202B01038", "Piramal Finance Ltd", 1.0, dt.date(2025, 11, 7)),
]

NSE_ARCHIVE = "https://nsearchives.nseindia.com/content/historical/EQUITIES"
CACHE = os.path.join(h.DATA, "..", "..", ".nse-bhavcopy-cache")


def yahoo(symbol, start, end, tries=3):
    """({date: close}, {date: dividend}) in the listing currency."""
    p1 = int(dt.datetime(start.year, start.month, start.day, tzinfo=dt.timezone.utc).timestamp())
    p2 = int(dt.datetime(end.year, end.month, end.day, tzinfo=dt.timezone.utc).timestamp())
    url = (f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}"
           f"?period1={p1}&period2={p2}&interval=1d&events=div")
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=60) as r:
                res = json.load(r)["chart"]["result"][0]
            break
        except Exception:                                     # noqa: BLE001
            if i == tries - 1:
                raise
            time.sleep(2 ** i)
    tz = dt.timedelta(seconds=res["meta"].get("gmtoffset", 0))
    day = lambda ts: (dt.datetime.fromtimestamp(ts, dt.timezone.utc) + tz).date()  # noqa: E731
    closes = {day(t): c for t, c in zip(res["timestamp"], res["indicators"]["quote"][0]["close"])
              if c is not None}
    divs = {day(int(t)): v["amount"] for t, v in res.get("events", {}).get("dividends", {}).items()}
    return closes, divs


def asof(series, d):
    ks = [k for k in series if k <= d]
    return series[max(ks)] if ks else None


def nse_closes(isin, start, end, cache=CACHE, tries=3):
    """{date: NSE close} for one ISIN (EQ series) from NSE's daily bhavcopy.

    One zip a trading day; a weekday with no file is an exchange holiday. The
    files are kept in `cache` so a rebuild does not ask NSE for them again.
    """
    import io
    import zipfile
    os.makedirs(cache, exist_ok=True)
    out, d = {}, start
    while d <= end:
        if d.weekday() < 5:
            mon = d.strftime("%b").upper()
            fn = os.path.join(cache, f"cm{d:%d}{mon}{d.year}bhav.csv.zip")
            if not os.path.exists(fn):
                url = f"{NSE_ARCHIVE}/{d.year}/{mon}/{os.path.basename(fn)}"
                for i in range(tries):
                    try:
                        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
                        with urllib.request.urlopen(req, timeout=60) as r:
                            data = r.read()
                        open(fn, "wb").write(data)
                        break
                    except urllib.error.HTTPError as e:
                        if e.code == 404:            # a holiday: no file
                            data = None
                            break
                        time.sleep(2 ** i)
                    except Exception:                 # noqa: BLE001
                        time.sleep(2 ** i)
            if os.path.exists(fn):
                z = zipfile.ZipFile(fn)
                for r in csv.DictReader(io.StringIO(z.read(z.namelist()[0]).decode())):
                    if r["ISIN"] == isin and r["SERIES"] == "EQ":
                        out[d] = float(r["CLOSE"])
        d += dt.timedelta(days=1)
    return out


def build(start, end):
    prices, divs = {}, defaultdict(dict)
    rates = {cur: yahoo(sym, start - dt.timedelta(days=10), end)[0] for cur, sym in FX.items()}
    for isin, (sym, cur, after_india) in OVERSEAS.items():
        closes, dv = yahoo(sym, start - dt.timedelta(days=10), end)
        shift = dt.timedelta(days=1 if after_india else 0)
        prices[isin] = {d + shift: c * asof(rates[cur], d) for d, c in closes.items()
                        if asof(rates[cur], d)}
        for d, amt in dv.items():
            ym = (d.year, d.month)
            divs[isin][ym] = divs[isin].get(ym, 0.0) + amt * asof(rates[cur], d)

    for old, new, ratio, last_day, own_divs in SUCCESSORS:
        own = nse_closes(old, start, last_day)
        if not own or max(own) != last_day:
            raise RuntimeError(f"{old}: NSE closes missing up to {last_day}")
        # its own close while it traded; after that the run holds the new
        # company's shares instead (corporate-actions.csv, holiday_nav.CorporateAction)
        prices[old] = own
        divs[old].update(own_divs)
    return prices, divs


def build_mergers():
    """[merger rows for corporate-actions.csv] for SUCCESSORS: the first working day after the old
    company's last trade, the scheme's ratio, and the new company's NSE close
    that day (kept for reference; the run uses only the ratio)."""
    rows = []
    for old, new, ratio, last_day, _ in SUCCESSORS:
        d = last_day + dt.timedelta(days=1)
        while not _bhav_rows(d):
            d += dt.timedelta(days=1)
        got = [r for r in _bhav_rows(d) if r["isin"] == new and r["series"] == "EQ"]
        if not got:
            raise RuntimeError(f"{new}: no NSE close on {d}")
        rows.append(dict(old_isin=old, old_company=MERGER_NAMES[old][0], new_isin=new,
                         new_company=MERGER_NAMES[old][1], last_trading_day=last_day.isoformat(),
                         effective=d.isoformat(), new_per_old=MERGER_RATIO[old],
                         new_close_on_effective=got[0]["close"]))
    return rows


MERGER_COLS = ["old_isin", "old_company", "new_isin", "new_company", "last_trading_day",
               "effective", "new_per_old", "new_close_on_effective"]


def _bhav_rows(day):
    """NSE's bhavcopy for `day` as dicts with isin, series, open, close and
    prevclose (both of NSE's file formats), or [] on an exchange holiday."""
    import holiday_nav_nse as nse
    path = nse.fetch(day)
    if not path:
        return []
    z = zipfile.ZipFile(path)
    out = []
    for r in csv.DictReader(io.StringIO(z.read(z.namelist()[0]).decode("utf-8", "replace"))):
        if "ClsPric" in r:
            out.append(dict(isin=r["ISIN"].strip(), series=r["SctySrs"].strip(),
                            open=float(r["OpnPric"]), close=float(r["ClsPric"]),
                            prevclose=float(r["PrvsClsgPric"])))
        else:
            out.append(dict(isin=r["ISIN"].strip(), series=r["SERIES"].strip(),
                            open=float(r["OPEN"]), close=float(r["CLOSE"]),
                            prevclose=float(r["PREVCLOSE"])))
    return out


def build_demergers(end):
    """({new company isin: {date: Rs}}, [demerger rows for corporate-actions.csv]) -- see DEMERGERS."""
    prices, rows = {}, []
    for parent, pname, child, cname, ex, ratio in DEMERGERS:
        mine = [r for r in _bhav_rows(ex) if r["isin"] == parent and r["series"] == "EQ"]
        if not mine:
            raise RuntimeError(f"{pname}: no NSE close on its ex-date {ex}")
        before, discovered, on_ex = mine[0]["prevclose"], mine[0]["open"], mine[0]["close"]
        carried = (before - discovered) / ratio
        series, listed = {}, None
        d = ex
        while d <= end:
            if d.weekday() < 5:
                got = [r for r in _bhav_rows(d) if r["isin"] == child and r["series"] in ("EQ", "BE")]
                if got:
                    listed = listed or d
                    series[d] = got[0]["close"]
                elif listed is None:
                    series[d] = carried
            d += dt.timedelta(days=1)
        if listed is None:
            raise RuntimeError(f"{cname} ({child}) has not listed on NSE by {end}")
        prices[child] = series
        rows.append(dict(parent_isin=parent, parent=pname, new_isin=child, new_company=cname,
                         ex_date=ex.isoformat(), new_per_old=ratio, parent_close_before=before,
                         parent_price_discovered=discovered, parent_close_on_ex=on_ex,
                         new_value_until_listing=round(carried, 6), listed=listed.isoformat()))
    return prices, rows


DEMERGER_COLS = ["parent_isin", "parent", "new_isin", "new_company", "ex_date", "new_per_old",
                 "parent_close_before", "parent_price_discovered", "parent_close_on_ex",
                 "new_value_until_listing", "listed"]


def write(prices, divs):
    with open(os.path.join(h.DATA, "prices-extra.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["isin", "date", "close"])
        for isin in sorted(prices):
            for d in sorted(prices[isin]):
                w.writerow([isin, d.isoformat(), round(prices[isin][d], 6)])
    with open(os.path.join(h.DATA, "dividends-extra.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["isin", "yyyymm", "amount"])
        for isin in sorted(divs):
            for ym in sorted(divs[isin]):
                w.writerow([isin, ym[0] * 100 + ym[1], round(divs[isin][ym], 6)])
    with open(os.path.join(h.DATA, "isin-fixes.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["name", "isin"])
        for name, isin in sorted(ISIN_FIXES.items()):
            w.writerow([name, isin])


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--start", default="2023-03-01")
    ap.add_argument("--end", default="2026-08-10")
    a = ap.parse_args(argv)
    prices, divs = build(dt.date.fromisoformat(a.start), dt.date.fromisoformat(a.end))
    more, demergers = build_demergers(dt.date.fromisoformat(a.end))
    prices.update(more)
    write(prices, divs)
    rows = []
    for isin, co, ex, text, m in SPLITS_BONUSES:
        rows.append(dict(isin=isin, company=co, action="Split" if text.startswith("Split") else "Bonus",
                         ex_date=ex.isoformat(), announced=text, multiplier=round(m, 10)))
    for r in demergers:
        rows.append(dict(isin=r["parent_isin"], company=r["parent"], action="Demerger", ex_date=r["ex_date"],
                         announced=(f"1 {r['new_company']} share for every {1 / r['new_per_old']:g} held"
                                    if r["new_per_old"] < 1 else
                                    f"{r['new_per_old']:g} {r['new_company']} share per share held"),
                         new_isin=r["new_isin"], new_company=r["new_company"], new_per_old=r["new_per_old"],
                         parent_close_before=r["parent_close_before"],
                         parent_price_discovered=r["parent_price_discovered"],
                         new_value_until_listing=r["new_value_until_listing"], listed=r["listed"]))
    for r in build_mergers():
        rows.append(dict(isin=r["old_isin"], company=r["old_company"], action="Merger", ex_date=r["effective"],
                         announced=f"{MERGER_TEXT[r['old_isin']]}", new_isin=r["new_isin"],
                         new_company=r["new_company"], new_per_old=r["new_per_old"]))
    for old, oname, rec, text, new, nname, ratio, listed in UNLISTED_MERGERS:
        rows.append(dict(isin=old, company=oname, action="Merger", ex_date=rec.isoformat(), announced=text,
                         new_isin=new, new_company=nname, new_per_old=ratio, listed=listed.isoformat()))
    rows.sort(key=lambda r: (r["ex_date"], r["company"]))
    with open(os.path.join(h.DATA, "corporate-actions.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=CA_COLS)
        w.writeheader()
        for r in rows:
            w.writerow({k: r.get(k, "") for k in CA_COLS})
    for r in demergers:
        print(f"{r['parent']} -> {r['new_company']}: ex {r['ex_date']}, {r['new_per_old']} per share, "
              f"carried at {r['new_value_until_listing']:.2f} until it listed on {r['listed']}",
              file=sys.stderr)
    for isin in sorted(prices):
        ds = sorted(prices[isin])
        print(f"{isin}: {len(ds)} closes {ds[0]} .. {ds[-1]}, "
              f"{len(divs.get(isin, {}))} dividend month(s)", file=sys.stderr)


if __name__ == "__main__":
    main()
