"""The Holiday NAV tile's fetched inputs, layered on the batch's Book.

Asked for, Oct-2026: a Holiday NAV tile on the workstation that works the
holiday NAV out every night for every fund. The prices, the flows and the
holdings keep coming from the user (the files the manager's batch reads, sent
again as they are refreshed: holiday_nav_site.py ingest). Three inputs are
fetched instead, because they are public and the user asked for them to be:

  NAVs                AMFI's NAV history report (one request covers every
                      fund for up to a month), from LIVE_FROM. The flows
                      file's own NAVs are AMFI's to the paisa where both have
                      a day -- 4,416 of 4,416 Oct-2026 fund-days the batch's
                      column picks -- except its tail: on 15-Oct-2026 it
                      disagrees for 490 of 492 funds (an export taken before
                      AMFI had them all), so from LIVE_FROM AMFI's figure wins.
  corporate actions   NSE's daily corporate-actions file, bc<ddmmyyyy>.csv in
                      the PR archive on nsearchives (the host the workstation's
                      evening jobs already fetch from a GitHub runner; www.
                      nseindia.com is blocked from data centres). Nothing is
                      PAID from it. Mergers, demergers and capital reductions
                      are only FLAGGED (flags), because NSE gives the date and
                      not the new shares per share, and the merger sheet is
                      where a ratio has to be written down; and the archive's
                      days are the market days past the calendar file. A split
                      or a bonus is neither: the price file is the adjusted
                      Morningstar export, already restated for them, so
                      applying one again would double the shares. Dividends
                      were paid from it until Oct-2026, when the desk asked for
                      them to come only from the dividend file it uploads
                      ("Holiday NAV Dividend.xlsx", holiday_nav_site.py ingest):
                      NSE's file lists a dividend as text to be parsed
                      ("INTDVSPDVRS 7.50 & 86.50"), misses the overseas and
                      BSE-only shares the manager's file has, and a figure the
                      page shows should be one the desk can point to in its
                      own file.
  TER                 research/datadump/ter/ter.jsonl, the AMFI TER store the
                      nightly research refresh keeps (fetch_ter.py), for months
                      after the expense file's last; and for a fund the expense
                      file does not have at all, its whole history from AMFI's
                      monthly TER filings (fetch_ter_history, into the batch's
                      EXPENSE_AMFI).

LIVE_FROM is the cut: on and before 30-Sep-2026 every input is exactly what the
batch has read since Oct-2026, so every figure checked against the manager's
workbooks stays where it was. holiday_nav_site.py fetches into LIVE (committed:
the rebuild on the runner is stateless, so the repo is where fetched days live)
and calls apply() on a freshly loaded Book.

Run:  python pipeline/holiday_nav_live.py fetch      (holiday_nav_site.py fetch calls the same)
"""
import collections
import csv
import dataclasses
import datetime as dt
import gzip
import io
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import holiday_nav as h                                       # noqa: E402

LIVE_FROM = dt.date(2026, 10, 1)
LIVE = os.path.join(h.DATA, "live")
NAV_CSV = os.path.join(LIVE, "amfi-nav.csv")                  # isin,date,nav
CA_DIR = os.path.join(LIVE, "nse-ca")                         # <date>.csv: that day's bc file, as NSE wrote it
SYMBOLS = os.path.join(LIVE, "nse-symbols.csv")               # symbol,series,isin,last_seen
NSE_DAYS = os.path.join(LIVE, "nse-days.csv")                 # date,status: ok | shut
TER_STORE = os.path.join(h.DATA, "..", "ter", "ter.jsonl")
PORTFOLIOS = os.path.join(h.DATA, "batch", "portfolios-nov.csv.gz")

NAVHIST = "https://portal.amfiindia.com/DownloadNAVHistoryReport_Po.aspx"
PR = "https://nsearchives.nseindia.com/archives/equities/bhavcopy/pr/PR{:%d%m%y}.zip"
BHAV = "https://nsearchives.nseindia.com/content/cm/BhavCopy_NSE_CM_0_0_0_{:%Y%m%d}_F_0000.csv.zip"
# The headers market/fetch.py has fetched nsearchives with from GitHub's runners
# every evening since Sep-2026. Without a browser User-Agent the host answers
# with an HTTP/2 INTERNAL_ERROR rather than a status.
NSE_HEADERS = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
                             "(KHTML, like Gecko) Chrome/128.0 Safari/537.36",
               "Referer": "https://www.nseindia.com/"}
AMFI_HEADERS = {"User-Agent": "ara-mf-research/1.0"}
# A 404 for a weekday younger than this may be a file NSE has not put up yet
# (the PR archive lands about 16:45 IST); older, the market was shut.
SHUT_AFTER_DAYS = 3
NAV_REFETCH_DAYS = 7          # AMFI fills a late AMC in days later; ask again for the last week each night
NAV_WINDOW_DAYS = 30          # the history report serves a range; keep each request to a month
STOPPED_AFTER_DAYS = 30       # a fund this far behind the newest NAV has stopped publishing (fetch_navs)
PAUSE = 1.0                   # seconds between requests to NSE
# Shares and units: equity (main board, trade-for-trade, SME) and REITs/InvITs,
# whose distributions the manager's dividend file carries (Embassy REIT's Rs 2.23
# on 3-Feb-2023 is in it). Not debt, not ETFs, not the NCD series that fill
# most of a bc file.
SERIES = {"EQ", "BE", "BZ", "SM", "ST", "SZ", "RR", "IV"}
FLAG = re.compile(r"DEMERG|AMALGAM|ARRANGEMENT|CAPITAL\s*REDUCTION|MERGER", re.I)


# --------------------------------------------------------------------------
# fetching (into LIVE)
# --------------------------------------------------------------------------

class Refused(Exception):
    """A source answered with something other than the file or a clean 404."""


def _get(url, headers, tries=3, timeout=60):
    req = urllib.request.Request(url, headers=headers)
    for attempt in range(tries):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
            if e.code >= 500 and attempt < tries - 1:
                time.sleep(2 * (attempt + 1))
                continue
            raise Refused(f"{url}: HTTP {e.code}") from e
        except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
            if attempt < tries - 1:
                time.sleep(2 * (attempt + 1))
                continue
            raise Refused(f"{url}: {e}") from e
    raise Refused(url)


def fund_isins():
    """The scheme ISINs the batch can run (the Sept portfolios' funds), and
    the ISIN each one's NAV is published under where that differs."""
    import holiday_nav_batch as b
    out = set()
    with gzip.open(PORTFOLIOS, "rt", newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            out.add(r["scheme_isin"])
    return out | {b.SCHEME_ALIASES[i] for i in out if i in b.SCHEME_ALIASES}


def _amfi_rows(text):
    """(isins, date, nav) from AMFI's history report, read by column NAME.
    The same reading as daily_update.columns/_rows (whose docstring has the
    story of AMFI inserting columns under a positional parser), repeated here
    because importing daily_update drags in yfinance and the index fetchers,
    which a run that only wants NAVs has no use for."""
    cols = None
    for line in text.splitlines():
        parts = line.split(";")
        if cols is None:
            names = [c.strip().lower() for c in parts]
            if "scheme code" in names[0]:
                def find(*subs):
                    return next((i for i, n in enumerate(names) if all(s in n for s in subs)), None)
                cols = {"code": find("scheme code"), "isin1": find("isin", "growth"),
                        "isin2": find("isin", "reinvest"), "nav": find("net asset value"), "date": find("date")}
                if cols["nav"] is None or cols["date"] is None:
                    raise Refused("AMFI history report: no NAV or date column in its header")
            continue
        if len(parts) <= max(v for v in cols.values() if v is not None) or not parts[cols["code"]].strip().isdigit():
            continue
        try:
            nav = float(parts[cols["nav"]])
            d = dt.datetime.strptime(parts[cols["date"]].strip(), "%d-%b-%Y").date()
        except ValueError:
            continue
        if nav > 0:
            yield {parts[cols[k]].strip() for k in ("isin1", "isin2") if cols[k] is not None} - {"", "-"}, d, nav


def read_navs(path=None):
    """{isin: {date: nav}} as fetched."""
    path = path or NAV_CSV
    out = collections.defaultdict(dict)
    if os.path.exists(path):
        for r in csv.DictReader(open(path, newline="", encoding="utf-8")):
            out[r["isin"]][dt.date.fromisoformat(r["date"])] = float(r["nav"])
    return out


def fetch_navs(today=None, isins=None, get=_get):
    """AMFI's NAVs for the batch's funds from LIVE_FROM to today -> NAV_CSV.
    The last NAV_REFETCH_DAYS are asked for again every night and replace what
    was there: a fund AMFI had not got by the first run is filled in by a
    later one, and a NAV AMFI corrects is corrected here."""
    today = today or dt.date.today()
    isins = isins or fund_isins()
    have = read_navs()
    # From the EARLIEST of each fund's own last NAV, not the newest of any: a
    # fund a portfolio upload brings in has none yet, and starting from
    # everyone else's last week would leave it without its October for good.
    # A fund AMFI does not know at all would hold the start at LIVE_FROM every
    # night, so only funds AMFI has answered for at least once, or that are
    # new since the last fetch (not in `have` and not marked as asked), count.
    # A fund whose NAVs stopped (merged away, wound up) would hold the start at
    # its last day for ever, so a last NAV a month behind the newest is left out.
    asked = _asked()
    lasts = [max(have[i]) if have.get(i) else None for i in isins if have.get(i) or i not in asked]
    newest = max((x for x in lasts if x), default=None)
    lasts = [x for x in lasts if x is None or (newest - x).days <= STOPPED_AFTER_DAYS]
    start = LIVE_FROM if not lasts or None in lasts else \
        max(LIVE_FROM, min(lasts) - dt.timedelta(days=NAV_REFETCH_DAYS))
    got, whole = 0, True
    while start <= today:
        stop = min(today, start + dt.timedelta(days=NAV_WINDOW_DAYS - 1))
        url = f"{NAVHIST}?frmdt={start:%d-%b-%Y}&todt={stop:%d-%b-%Y}"
        body = get(url, AMFI_HEADERS, timeout=180)
        n = 0
        if body:
            for ids, d, nav in _amfi_rows(body.decode("utf-8", "replace")):
                n += 1
                for i in ids & isins:
                    have[i][d] = nav
                    got += 1
        # a window AMFI answered with nothing (a 404, an empty or error page) is
        # one this run did not really ask: nobody counts as asked after it
        whole = whole and n > 0
        start = stop + dt.timedelta(days=1)
    os.makedirs(LIVE, exist_ok=True)
    if whole:
        _asked(asked | set(isins))
    rows = sorted((d, i, v) for i, s in have.items() for d, v in s.items())
    with open(NAV_CSV, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["isin", "date", "nav"])
        w.writerows([i, d.isoformat(), repr(v)] for d, i, v in rows)
    print(f"AMFI NAVs: {got:,} read, {len(rows):,} held to {rows[-1][0] if rows else '-'} -> "
          f"{os.path.relpath(NAV_CSV)}", file=sys.stderr)


def _asked(save=None):
    """The fund ISINs AMFI has been asked about since LIVE_FROM (NAV_ASKED),
    read, or written when `save` is given."""
    path = os.path.join(LIVE, "amfi-asked.txt")
    if save is not None:
        with open(path, "w", encoding="utf-8") as fh:
            fh.write("".join(f"{i}\n" for i in sorted(save)))
        return save
    return set(open(path, encoding="utf-8").read().split()) if os.path.exists(path) else set()


def read_days(path=None):
    path = path or NSE_DAYS
    if not os.path.exists(path):
        return {}
    with open(path, newline="", encoding="utf-8") as fh:
        return {dt.date.fromisoformat(r["date"]): r["status"] for r in csv.DictReader(fh)}


def read_symbols(path=None):
    """{(symbol, series): (isin, last seen)}."""
    path = path or SYMBOLS
    if not os.path.exists(path):
        return {}
    with open(path, newline="", encoding="utf-8") as fh:
        return {(r["symbol"], r["series"]): (r["isin"], r["last_seen"]) for r in csv.DictReader(fh)}


def _member(blob, want):
    """The one member of a zip whose lower-cased name is `want`, as text;
    raises Refused when the body is not the zip asked for (NSE answers a
    refused request with an HTML page and a 200)."""
    if not blob or blob[:2] != b"PK":
        raise Refused(f"{want}: not a zip")
    z = zipfile.ZipFile(io.BytesIO(blob))
    name = next((n for n in z.namelist() if n.lower() == want), None)
    if name is None:
        raise Refused(f"{want} not in {z.namelist()[:8]}")
    return z.read(name).decode("utf-8", "replace")


def fetch_nse(today=None, get=_get, pause=PAUSE):
    """For every weekday from LIVE_FROM to today not yet seen: the day's
    corporate-actions file (CA_DIR/<date>.csv) and, from that day's
    bhavcopy, which ISIN each symbol traded under (SYMBOLS). A bc file lists
    the day's ex-dates and about a week ahead, so one a day covers every
    ex-date; the bhavcopy is what turns a bc row's symbol into the ISIN the
    holdings carry (the bc file has no ISIN)."""
    today = today or dt.date.today()
    days, syms = read_days(), read_symbols()
    os.makedirs(CA_DIR, exist_ok=True)
    d, fetched = LIVE_FROM, 0
    while d <= today:
        if d.weekday() < 5 and d not in days:
            blob = get(PR.format(d), NSE_HEADERS)
            if blob is None:
                if (today - d).days > SHUT_AFTER_DAYS:
                    days[d] = "shut"
            else:
                text = _member(blob, f"bc{d:%d%m%Y}.csv")
                with open(os.path.join(CA_DIR, f"{d.isoformat()}.csv"), "w", newline="", encoding="utf-8") as fh:
                    fh.write(text if text.endswith("\n") else text + "\n")
                bhav = get(BHAV.format(d), NSE_HEADERS)
                if bhav is not None:
                    for r in csv.DictReader(io.StringIO(_member(bhav, f"bhavcopy_nse_cm_0_0_0_{d:%Y%m%d}_f_0000.csv"))):
                        key = (r["TckrSymb"].strip(), r["SctySrs"].strip())
                        if key[1] in SERIES and r["ISIN"].strip():
                            syms[key] = (r["ISIN"].strip(), d.isoformat())
                days[d] = "ok"
                fetched += 1
            time.sleep(pause)
        d += dt.timedelta(days=1)
    with open(NSE_DAYS, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["date", "status"])
        w.writerows([k.isoformat(), v] for k, v in sorted(days.items()))
    with open(SYMBOLS, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["symbol", "series", "isin", "last_seen"])
        w.writerows([s, sr, i, seen] for (s, sr), (i, seen) in sorted(syms.items()))
    print(f"NSE: {fetched} new day(s); {sum(v == 'ok' for v in days.values())} trading days from {LIVE_FROM}, "
          f"{len(syms):,} symbols -> {os.path.relpath(LIVE)}", file=sys.stderr)


def _expense_covered():
    """The scheme ISINs and names the ACE expense file has a month for: what
    inputs_for finds a fund's expense ratio by (ISIN, else name)."""
    import holiday_nav_batch as b
    isins, names = set(), set()
    if os.path.exists(b.EXPENSE):
        for r in csv.DictReader(open(b.EXPENSE, newline="", encoding="utf-8")):
            isins.add(r["scheme_isin"])
            names.add(r["scheme"])
    return isins, names


def read_ter_history(path=None):
    """[row] of EXPENSE_AMFI (scheme_isin, scheme, month, expense_ratio_pct,
    amfi_name), or [] before the first fetch."""
    import holiday_nav_batch as b
    path = path or b.EXPENSE_AMFI
    return list(csv.DictReader(open(path, newline="", encoding="utf-8"))) if os.path.exists(path) else []


def _month_end_ters(rows):
    """{AMFI scheme name: its last row of the month}: AMFI files a row a scheme
    a business day, so the last is the TER in force at the month end -- the
    figure ter_months takes from the TER store."""
    out = {}
    for r in sorted(rows, key=lambda r: r.get("TER_Date") or ""):
        out[r.get("Scheme_Name") or ""] = r
    return out


def _follow(funds, months, rows_of):
    """{scheme ISIN: [(month, AMFI name, R_TER)]}, newest month first, for the
    funds of one AMC and category (`funds`: [(ISIN, today's name normalised)]),
    following each back through the names it has had.

    AMFI's TER filings carry a fund's name of the day and no ISIN, so a
    renamed fund is under another name before the rename: ABSL Large & Mid
    Cap is "Aditya Birla Sun Life Equity Advantage Fund" to 27-Jun-2025, Kotak
    Large Cap is Kotak Bluechip to 29-Jun-2025, UTI Large Cap is UTI
    Mastershare to 19-Oct-2023, Sundaram Value is Sundaram Diversified Equity
    to 11-Sep-2025. Matching each month on today's name alone finds such a
    fund's TER only from the rename on, and the run stops at the first month
    before it with "no expense ratio" (a ratio carries forward, never back).

    So the walk goes from the newest month back, and in each month finds the
    name the fund ends it under, then the name it starts it under:
      * it ends the month under the name it started the month after under; or
        (the newest month) under today's name or its one near spelling; or,
        renamed on a month's first day, under the one name that is there and
        gone the month after -- once the group's other funds have theirs, and
        where more than one is, the one whose last TER is the fund's first TER
        of the month after;
      * it starts the month under another name if it was renamed during it:
        AMFI then files the old name to the day before and the new one from
        the day -- the one name, not taken, whose last filing is in the week
        before the fund's first under its month-end name (a fund the batch
        runs has filed all along, so a name that begins mid-month is a
        rename, not a launch).
    Anything else -- no name, or two alike -- ends that fund's walk there
    rather than guess: its earlier months are left out, and a run starting
    before them stops with "no expense ratio", which the page lists. The
    group's funds are walked together so that two of them cannot both take
    one old name."""
    from fetch_ter import norm
    import difflib
    out = {i: [] for i, _ in funds}
    start = {i: None for i, _ in funds}                  # the name the fund starts the month after under
    live = [i for i, _ in funds]
    key = dict(funds)
    later = None
    for month in months:
        rows = sorted(rows_of(month), key=lambda r: r.get("TER_Date") or "")
        first, last = {}, {}
        for r in rows:
            n = r.get("Scheme_Name") or ""
            first.setdefault(n, r)
            last[n] = r
        keys = {norm(n): n for n in last}
        taken, hit = set(), {}
        for i in live:
            k = key[i] if start[i] is None else norm(start[i])
            if k in keys and keys[k] not in taken:
                hit[i] = keys[k]
                taken.add(keys[k])
        for i in live:
            if i in hit:
                continue
            free = {k: n for k, n in keys.items() if n not in taken}
            if start[i] is None:
                near = difflib.get_close_matches(key[i], list(free), n=2, cutoff=0.9)
                cand = [free[near[0]]] if len(near) == 1 else []
            else:
                cand = [n for k, n in free.items() if k not in later]
                if len(cand) > 1:
                    was = out[i][-1][3]
                    cand = [n for n in cand if (last[n].get("R_TER"), last[n].get("D_TER"))
                            == (was.get("R_TER"), was.get("D_TER"))]
            if len(cand) == 1:
                hit[i] = cand[0]
                taken.add(cand[0])
        began = {}
        for i, n in hit.items():
            d0 = (first[n].get("TER_Date") or "")[:10]
            if d0 <= (rows[0].get("TER_Date") or "")[:10]:
                began[i] = first[n]                       # filed from the month's first filing day: no rename in it
                continue
            lo = (dt.date.fromisoformat(d0) - dt.timedelta(days=7)).isoformat()
            cand = [p for p in last if p not in taken and lo <= (last[p].get("TER_Date") or "")[:10] < d0]
            if len(cand) > 1:
                cand = [p for p in cand if (last[p].get("R_TER"), last[p].get("D_TER"))
                        == (first[n].get("R_TER"), first[n].get("D_TER"))]
            if len(cand) == 1:
                taken.add(cand[0])
            began[i] = first[cand[0]] if len(cand) == 1 else first[n]
        for i in list(live):
            try:
                ter = round(float(last[hit[i]]["R_TER"]), 2)
            except (KeyError, TypeError, ValueError):
                live.remove(i)
                continue
            out[i].append((month, hit[i], ter, began[i]))
            start[i] = began[i].get("Scheme_Name") or hit[i]
        if not live:
            break
        later = set(keys)
    return {i: [(m, n, t) for m, n, t, _ in ms] for i, ms in out.items()}


def fetch_ter_history(today=None, workers=4):
    """AMFI's TER filings -> EXPENSE_AMFI, for every fund the Sept portfolios
    hold that the ACE expense file has no month for: the regular plan's TER
    on each month's last day, rounded to 2 decimals, from the expense file's
    first month to END's. Asked for, Oct-2026: the 16 funds of
    "portfolio_remaining_1.xlsx" (SBI Large & Midcap of the model portfolio
    among them) came with no expense ratio, and the TER store (TER_STORE) starts
    Aug-2026; without this they would not run at all. The same rule as
    ter_months, which matches the ACE figure exactly for 327 of 491 funds and to
    0.015 for 479. A fund once fetched is not fetched again (the history does
    not change; months after END come from the TER store, as for every fund).

    By AMC and category, a month a request: ~13 requests a month for the 16
    funds, against ~5 pages a category for every AMC at once."""
    import concurrent.futures
    import threading
    import requests
    import fetch_ter as ft
    import holiday_nav_batch as b
    isins, names = _expense_covered()
    have = {r["scheme_isin"] for r in read_ter_history()}
    want = {}
    with gzip.open(PORTFOLIOS, "rt", newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            i = r["scheme_isin"]
            if i not in isins and r["scheme"] not in names and i not in have:
                want[i] = r["scheme"]
    if not want:
        print("TER history: every fund has an expense ratio", file=sys.stderr)
        return 0
    s = requests.Session()
    uni, ids = ft.amfi_universe(s), ft.category_ids(s)
    groups = collections.defaultdict(list)
    for i in sorted(want):
        rec = uni.get(i)
        if rec is None or not ids.get(rec["cat"]):
            print(f"TER history: {i} {want[i]}: not in AMFI's list of funds; left without one", file=sys.stderr)
            continue
        groups[(rec["mf"], ids[rec["cat"]])].append((i, ft.norm(rec["name"])))
    (y, m), (y1, m1) = b.EXPENSE_FROM, (b.END.year, b.END.month)
    months = []
    while (y1, m1) >= (y, m):
        months.append(f"{m1:02d}-{y1}")
        y1, m1 = (y1, m1 - 1) if m1 > 1 else (y1 - 1, 12)
    local = threading.local()

    def group(key):
        mf, cat = key
        cache = {}

        def rows_of(month):
            if month not in cache:
                if not hasattr(local, "s"):
                    local.s = requests.Session()
                cache[month], page = [], 1
                while True:
                    d = ft.get(local.s, "populate-te-rdata-revised", MF_ID=mf, Month=month, strCat=cat,
                               strType=-1, page=page, pageSize=ft.PAGE)
                    cache[month] += d.get("data") or []
                    if page >= ((d.get("meta") or {}).get("pageCount") or 0):
                        break
                    page += 1
            return cache[month]
        return _follow(groups[key], months, rows_of)

    found = {}
    with concurrent.futures.ThreadPoolExecutor(workers) as ex:
        for got in ex.map(group, list(groups)):
            found.update(got)
    rows = read_ter_history()
    for isin, ms in sorted(found.items()):
        if not ms:
            print(f"TER history: {isin} {want[isin]}: AMFI has no TER under its name", file=sys.stderr)
            continue
        renamed = sorted({n for _, n, _ in ms})
        print(f"TER history: {isin} {want[isin]}: {len(ms)} months, {ms[-1][0]} on"
              + (f" (as {', '.join(renamed)})" if len(renamed) > 1 else ""), file=sys.stderr)
        for month, n, t in ms:
            mm, yy = month.split("-")
            rows.append(dict(scheme_isin=isin, scheme=want[isin], month=f"{yy}{mm}", expense_ratio_pct=t, amfi_name=n))
    rows.sort(key=lambda r: (r["scheme_isin"], str(r["month"])))
    tmp = b.EXPENSE_AMFI + ".part"
    with open(tmp, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=["scheme_isin", "scheme", "month", "expense_ratio_pct", "amfi_name"])
        w.writeheader()
        w.writerows(rows)
    os.replace(tmp, b.EXPENSE_AMFI)
    return sum(1 for ms in found.values() if ms)


def fetch_all(today=None):
    """Every source, each on its own: AMFI or NSE being down for a night must
    not stop the build, which then runs on what was fetched before (the page
    says how far each input runs). Returns the sources that failed; the
    caller warns, and the next run asks again for every day still missing."""
    failed = []
    for name, fn in (("AMFI NAVs", fetch_navs), ("NSE corporate actions", fetch_nse),
                     ("AMFI TER history", fetch_ter_history)):
        try:
            fn(today)
        except Exception as e:                       # noqa: BLE001 -- a truncated zip, a renamed column: all of it
            # is "not fetched tonight", and none of it may stop the build
            print(f"{name}: not fetched this run ({type(e).__name__}: {e})", file=sys.stderr)
            failed.append(name)
    return failed


# --------------------------------------------------------------------------
# reading what was fetched
# --------------------------------------------------------------------------

def _ex(s):
    s = (s or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%b-%Y", "%d-%m-%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def ca_rows():
    """Every distinct (series, symbol, company, ex-date, purpose) in CA_DIR.
    The same row is in a week of files; it counts once."""
    seen = {}
    if not os.path.isdir(CA_DIR):
        return []
    for name in sorted(os.listdir(CA_DIR)):
        if not name.endswith(".csv"):
            continue
        for r in csv.DictReader(open(os.path.join(CA_DIR, name), newline="", encoding="utf-8", errors="replace")):
            series = (r.get("SERIES") or "").strip()
            ex = _ex(r.get("EX_DT"))
            if series not in SERIES or ex is None:
                continue
            key = (series, (r.get("SYMBOL") or "").strip(), ex, " ".join((r.get("PURPOSE") or "").split()).upper())
            seen.setdefault(key, (r.get("SECURITY") or "").strip())
    return [dict(series=s, symbol=sym, company=co, ex=ex, purpose=p) for (s, sym, ex, p), co in sorted(seen.items())]


def ter_months(path=None, today=None):
    """{scheme ISIN: {(y, m): % a year}}: the regular plan's TER in force on
    each month's last day (on today, for this month), rounded to 2 decimals
    as the expense file's figures are. That rule matches the manager's ACE MF
    figure exactly for 327 of 491 funds in Sep-2026 and to 0.015 for 479; a
    fund whose TER moved mid-month is where the two differ, and by a few bp a
    year."""
    today, path = today or dt.date.today(), path or TER_STORE
    if not os.path.exists(path):
        return {}
    by = collections.defaultdict(list)
    for line in open(path, encoding="utf-8"):
        try:
            r = json.loads(line)
            ter = float((r.get("reg") or {}).get("ter"))
            by[r["isin"]].append((dt.date.fromisoformat(r["d"]), ter))
        except (ValueError, TypeError, KeyError):
            continue
    out = {}
    for isin, rs in by.items():
        rs.sort()
        months = {}
        y, m = rs[0][0].year, rs[0][0].month
        while (y, m) <= (today.year, today.month):
            nxt = dt.date(y + (m == 12), m % 12 + 1, 1)
            end = min(nxt - dt.timedelta(days=1), today)
            vals = [t for d, t in rs if d <= end]
            if vals:
                months[(y, m)] = round(vals[-1], 2)
            y, m = nxt.year, nxt.month
        out[isin] = months
    return out


# --------------------------------------------------------------------------
# onto the Book
# --------------------------------------------------------------------------

@dataclasses.dataclass
class Layered:
    """What apply() put on the Book, for the page's one line on its sources
    and for the log."""
    navs_to: dt.date | None = None
    nav_days_added: int = 0
    market_days_added: int = 0
    ter_months_added: int = 0
    ca_to: dt.date | None = None
    flags: list = dataclasses.field(default_factory=list)     # [{isin, company, ex, purpose}]


def apply(book, today=None):
    """Put the fetched inputs on a Book loaded by holiday_nav_batch.load_book,
    in place. Nothing dated before LIVE_FROM changes."""
    import holiday_nav_batch as b
    out = Layered()

    # NAVs: AMFI's from LIVE_FROM. A day the flows file has keeps its flow
    navs = read_navs()
    for isin, s in book.series.items():
        amfi = navs.get(isin) or navs.get(b.SCHEME_ALIASES.get(isin, ""), {})
        for d, nav in amfi.items():
            if d < LIVE_FROM:
                continue
            if d in s:
                s[d] = dataclasses.replace(s[d], nav=nav)
            else:
                s[d] = h.Day(nav=nav, flow=0.0)
                out.nav_days_added += 1
    out.navs_to = max((max(v) for v in navs.values() if v), default=None)

    # market days past the calendar file: the days NSE published a PR archive
    days = read_days()
    last_md = max(book.market_days)
    new = {d for d, st in days.items() if st == "ok" and d > last_md}
    if new:
        book.market_days = frozenset(book.market_days | new)
        out.market_days_added = len(new)

    # NSE's corporate actions: read for the flags below only. No dividend is
    # paid from them (the module docstring); book.dividends is the uploaded
    # dividend file's, as load_book read it.
    rows = ca_rows()
    out.ca_to = max((dt.date.fromisoformat(n[:10]) for n in os.listdir(CA_DIR) if n.endswith(".csv")),
                    default=None) if os.path.isdir(CA_DIR) else None

    # TER for the months after the expense file's last, fund by fund
    for isin, months in ter_months(today=today).items():
        er = book.expense.get(isin)
        if er is None:
            continue
        last = max(er)
        for ym, v in months.items():
            if ym > last:
                er[ym] = v
                out.ter_months_added += 1

    # mergers and demergers NSE lists that the merger sheet does not have:
    # flagged for the page, never applied
    # The merger sheet's "effective" date is the scheme's appointed date, often
    # weeks or months off the ex-date (Tata Motors: 1-Oct-2025 in the sheet,
    # ex 14-Oct-2025), so a row for the same company within four months is
    # taken to be the same action.
    syms = read_symbols()
    sheet = collections.defaultdict(list)
    for m in book.mergers:
        try:
            sheet[m["old_isin"]].append(dt.date.fromisoformat(m["effective"][:10]))
        except ValueError:
            continue
    for r in rows:
        if r["ex"] < LIVE_FROM or not FLAG.search(r["purpose"]):
            continue
        hit = syms.get((r["symbol"], r["series"])) or syms.get((r["symbol"], "EQ"))
        if not hit:
            continue
        isin = hit[0]
        if any(abs((e - r["ex"]).days) <= 120 for e in sheet.get(isin, ())):
            continue
        # once, not once for each series it is listed under -- and NSE names the
        # company differently by series (MRPL under BE, "Mang. Ref & Petochem
        # Ltd." under EQ), so the name is not part of what makes it the same
        if not any((f["isin"], f["ex"], f["purpose"]) == (isin, r["ex"], r["purpose"]) for f in out.flags):
            out.flags.append(dict(isin=isin, company=r["company"], ex=r["ex"], purpose=r["purpose"]))
            # never applied, but a share waiting on it is not rebased for
            # going a month without a close (holiday_nav_batch.pending_actions)
            book.pending.setdefault(isin, []).append(r["ex"])
    return out


def price_end(book, lookback=40):
    """The last day the price file has Indian closes for: the latest date on
    which at least half as many INE shares have a close as on the busiest day
    of the last `lookback` days. Not simply the newest close: the NSE fill
    file runs a few companies a week past the price file's end, and a run
    taken to that day would hold every other share at a carried close --
    the flat holiday NAV the end date exists to prevent."""
    last = max(d for i, d in book.last_close.items() if i.startswith("INE"))
    count = collections.Counter()
    for isin, d in book.last_close.items():
        if not isin.startswith("INE") or (last - d).days > lookback:
            continue
        ds, _ = book.prices._d[isin]
        for x in ds[-lookback:]:
            if (last - x).days <= lookback:
                count[x] += 1
    busiest = max(count.values())
    return max(d for d, n in count.items() if n >= 0.5 * busiest)


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("cmd", choices=["fetch", "navs", "nse", "ter"])
    a = ap.parse_args(argv)
    {"fetch": fetch_all, "navs": fetch_navs, "nse": fetch_nse, "ter": fetch_ter_history}[a.cmd]()


if __name__ == "__main__":
    main()
