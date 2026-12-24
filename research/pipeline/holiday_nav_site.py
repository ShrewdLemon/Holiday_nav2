"""The Holiday NAV tile's nightly build: every fund's holiday NAV, as JSON.

Asked for, Oct-2026: a tile on the workstation, beside MF Audit, that shows
the holiday NAV of the model portfolio's funds by default, lets the reader pick
any other fund and see its Summary sheet, exports that Summary to Excel, and
builds the full working file only when asked; computed every night. The page
is holidaynav/web; .github/workflows/holiday-nav.yml runs this:

  fetch           AMFI's NAVs and NSE's corporate actions into
                  datadump/holiday-nav/live/ (holiday_nav_live.py)
  ingest          the files the user uploaded on the tile, read into the
                  batch's inputs (prices, dividends, NAVs and flows,
                  portfolios, the manager's flows, the merger sheet). The
                  dividends come only from here since Oct-2026.
  build --out D   the batch (holiday_nav_batch.compute) for every fund and
                  period to the last day the price file covers, written as
                  D/index.json and D/funds/<ISIN>.json (holidaynav/README.md
                  has the shapes). Exit 4, and nothing written, when every
                  input and every line of the engine is what the last
                  published build was made from: the site already shows it.
  mark-published  record the build in D as published (live/published.json),
                  run by the workflow only after the upload succeeded, so a
                  failed upload is retried by the next run rather than skipped
                  as "unchanged".

The calculation is the batch's, unchanged: the manager's method as it stands
(holiday_nav_batch.inputs_for). What this adds is only the end date -- the last
day the uploaded price file has Indian closes for (holiday_nav_live.price_end),
not a fixed 30-Sep-2026 -- and the fetched inputs from 1-Oct-2026
(holiday_nav_live.apply). A run is recomputed from day 0 every night, never
appended to: a late NAV, a corrected price file or a merger ratio added to
the sheet then corrects every day it touches.
"""
import argparse
import collections
import csv
import datetime as dt
import gzip
import hashlib
import json
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import holiday_nav as h                                       # noqa: E402
import holiday_nav_batch as b                                 # noqa: E402
import holiday_nav_bundle as hb                               # noqa: E402
import holiday_nav_live as live                               # noqa: E402

ROOT = os.path.dirname(HERE)
MODEL_XLSX = os.path.join(ROOT, "datadump", "Model Port data.xlsx")
MODEL_SHEET = "With Shift "
PUBLISHED = os.path.join(live.LIVE, "published.json")
# 2 (Oct-2026): periods are "2023-2026" and the years in it, each named by its
# key; daily is keyed by period, not by portfolio sheet (two periods share one)
VERSION = 2
# What is published is NOT rounded. The page shows NAVs to 4 decimals and
# percentages to 2, as the batch's CSV and the desk's workbook do; rounding
# here first (to 6, until Oct-2026) made it round twice, and 13.884749667...
# went 13.88475 -> "13.8848" where the batch's Summary shows 13.8847 -- 2,944
# of the 604,726 day-table holiday NAVs up to 30-Sep-2026 read differently at
# the 4th decimal. json.dump writes each float's shortest exact form.
NAV_DP = FRAC_DP = None
EXIT_UNCHANGED = 4

# Every file a build reads, and the code that reads it: the fingerprint
# (fingerprint()) that lets a run with nothing new skip the build and the
# upload. The engine's own files are in it, so a change to the method shows up
# on the site the night it is pushed.
INPUTS = [b.PRICES_HELD, b.NSE_FILL, b.MARKET_DAYS, b.DIVIDENDS, b.EXPENSE, b.EXPENSE_AMFI,
          b.PORTFOLIOS, b.SERIES, b.SERIES_EXTRA, b.MANAGER_FLOWS, b.MERGERS, b.EX_DATES,
          os.path.join(h.DATA, "corporate-actions.csv"), os.path.join(h.DATA, "Day 0 Adjustements for Holiday NAV 1.xlsx"),
          os.path.join(h.DATA, "isin-fixes.csv"), MODEL_XLSX, live.TER_STORE, live.NAV_CSV, live.SYMBOLS,
          live.NSE_DAYS, os.path.join(live.LIVE, "ingested.json")]
ENGINE = ["holiday_nav.py", "holiday_nav_csv.py", "holiday_nav_batch.py", "holiday_nav_working_xlsx.py",
          "holiday_nav_bundle.py"]
# every module the figures or the working file come from: the engine the page
# loads (publish_engine) and the two that feed it
CODE = [os.path.join(HERE, f) for f in ENGINE + ["holiday_nav_live.py", "holiday_nav_site.py"]]
SAY_UP, SAY_DOWN = b.SAY_UP, b.SAY_DOWN


def model_funds(path=MODEL_XLSX):
    """[(ISIN, name, weight as a fraction)] of the model portfolio as it
    stands: the latest rebalance in the sheet build_model.py reads (the
    shifted one, dated when each rebalance was put in). Read here rather than
    imported from build_model, which pulls in the whole research export."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    blocks = collections.defaultdict(list)
    for row in wb[MODEL_SHEET].iter_rows(values_only=True):
        try:
            name, isin, d, w = row[1], row[2], row[3], row[4]
        except IndexError:
            continue
        if not isin or not d or str(name).strip() == "Scheme Name":
            continue
        blocks[str(d)[:10]].append((str(isin).strip(), str(name).strip(), float(w) / 100.0))
    last = max(blocks)
    return last, blocks[last]


def fingerprint(paths=INPUTS + CODE, ca_dir=live.CA_DIR):
    hs = hashlib.sha256()
    files = list(paths)
    if os.path.isdir(ca_dir):
        files += [os.path.join(ca_dir, n) for n in sorted(os.listdir(ca_dir))]
    for p in files:
        hs.update(os.path.relpath(p, ROOT).encode())
        if os.path.exists(p):
            with open(p, "rb") as fh:
                for chunk in iter(lambda: fh.read(1 << 20), b""):
                    hs.update(chunk)
        else:
            hs.update(b"-missing-")
    return hs.hexdigest()


def _r(x, dp=None):
    return None if x is None else (float(x) if dp is None else round(float(x), dp))


def label(key):
    """A period's name on the page: its key, "2023-2026" (holiday_nav_batch.
    periods_of). Fixed to its years, never to its length: until Oct-2026 the
    page said "From Sept'23" because the batch's "3 years" would have turned
    into "4 years" as the end date moved, and 2023-2026 and 2023-2024 now
    start from the same portfolio, so the portfolio alone no longer names one."""
    return key


def period_json(key, res, acts, notes, flags_for):
    scheme, day0, rows, split, check = res
    keep, cash, no_price, by_rule, total = split
    r0, rl = rows[0], rows[-1]
    a = rl["actual_nav"] / r0["actual_nav"] - 1
    hg = rl["holiday_nav"] / r0["holiday_nav"] - 1
    extra = flags_for(day0, rl["date"])
    if extra:
        check = "; ".join([c for c in (check,) if c] + extra)
    return dict(key=key, sheet=b.PERIOD[key].sheet, label=label(key), day0=day0.isoformat(), last=rl["date"].isoformat(),
                days=len(rows) - 1, nav0=_r(r0["actual_nav"], NAV_DP), nav=_r(rl["actual_nav"], NAV_DP),
                hnav=_r(rl["holiday_nav"], NAV_DP), actual=_r(a, FRAC_DP), holiday=_r(hg, FRAC_DP),
                edge=_r(a - hg, FRAC_DP), check=check or "",
                split=dict(cash=_r(cash / total, FRAC_DP) if total else 0.0,
                           noPrice=_r(no_price / total, FRAC_DP) if total else 0.0,
                           byRule=_r(by_rule / total, FRAC_DP) if total else 0.0),
                notes=list(notes),
                actions=[dict(action=x["action"], isin=x["isin"], new=x["new"], newName=x["new_name"],
                              date=x["ex"], runDay=x["run_day"], newPerOld=x["new_per_old"]) for x in acts])


def fund_json(isin, name, items, end, generated, flags_for):
    """One fund's Summary sheet as data (the contract in holidaynav/README.md).
    The title, the notes and the years come from holiday_nav_batch.summary_grid
    itself, so the page's Summary and its Excel export are the batch's Summary
    CSV, row for row."""
    order = [p.key for p in b.PERIODS]
    items = sorted(items, key=lambda x: order.index(x[0]))
    periods = [period_json(key, res, acts, notes,
                           lambda d0, last, s=b.PERIOD[key].sheet: flags_for(isin, s, d0, last))
               for key, res, acts, notes in items]
    grid = b.summary_grid(name, [(label(k), res[1], res[2], b.cut_of(k, end)) for k, res, _, _ in items])
    y0 = 6 + len(items)
    years, row = [], y0 + 2
    key_of = {label(k): k for k, _, _, _ in items}
    while row in grid and grid[row].get(2) and grid[row].get(3) is not None:
        g = grid[row]
        k = key_of[g[1]]
        years.append(dict(key=k, sheet=b.PERIOD[k].sheet, label=g[1], year=g[2], **{"from": g[3].isoformat()},
                          to=g[4].isoformat(), actual=_r(g[5], FRAC_DP), holiday=_r(g[6], FRAC_DP),
                          edge=_r(g[7], FRAC_DP)))
        row += 1
    # by period, not by portfolio: 2023-2026 and 2023-2024 share Sept'23's
    daily = {k: dict(d=[r["date"].isoformat() for r in res[2]],
                     h=[_r(r["holiday_nav"], NAV_DP) for r in res[2]],
                     a=[_r(r["actual_nav"], NAV_DP) for r in res[2]]) for k, res, _, _ in items}
    return dict(version=VERSION, isin=isin, name=name, end=max(p["last"] for p in periods), generated=generated,
                title=grid[1][1], note=grid[2][1], periods=periods, years=years, yearsNote=grid[row][1],
                daily=daily)


# What index.json carries of a period: enough for the lists, keyed by `key`.
# The page keys every column, chart and day table on it (summary.js periodId);
# without it the page falls back to the portfolio sheet, under which 2023-2026
# and 2023-2024 collide and one period's edge shows in the other's column.
INDEX_PERIOD = ("key", "sheet", "label", "day0", "last", "days", "nav0", "nav", "hnav", "actual", "holiday",
                "edge", "check")


def index_entry(fj, weight):
    """One fund's row of index.json funds, from its fund JSON."""
    entry = dict(isin=fj["isin"], name=fj["name"], model=fj["isin"] in weight,
                 periods=[{k: p[k] for k in INDEX_PERIOD} for p in fj["periods"]])
    if fj["isin"] in weight:
        entry["weight"] = weight[fj["isin"]]
    return entry


def not_run_entry(isin, name, key, notes):
    """One fund-period that could not be run, for index.json notRun."""
    return dict(isin=isin, name=name, key=key, sheet=b.PERIOD[key].sheet, label=label(key),
                why=plain_why(notes, isin, key))


_BUNDLE_BOOK = None


def _bundle_one(job):
    """One fund's bundle, or None. A fund whose inputs will not make a bundle
    -- a holding with a share count the batch cannot read, in a period that
    did not run -- loses its working file and nothing else: one bad cell in
    one upload must not stop every other fund's figures from being published.
    hb.write puts the file in place only once it is whole."""
    isin, end, folder, generated = job
    try:
        bd = hb.dump(_BUNDLE_BOOK, isin, end)
        if bd is None:
            return None
        bd["generated"] = generated
        hb.write(bd, os.path.join(folder, f"{isin}.json.gz"))
    except Exception as e:                                    # noqa: BLE001
        print(f"{isin}: no working-file bundle ({type(e).__name__}: {e})", file=sys.stderr)
        return None
    return isin


def write_bundles(book, isins, end, folder, jobs=2, generated=""):
    """data/inputs/<ISIN>.json.gz: what the page needs to build each fund's
    working file in the reader's browser (holiday_nav_bundle). Forked, as the
    batch is, so the workers share the parent's Book."""
    global _BUNDLE_BOOK
    _BUNDLE_BOOK = book
    todo = [(i, end, folder, generated) for i in isins]
    if jobs > 1:
        import multiprocessing as mp
        with mp.get_context("fork").Pool(jobs) as pool:
            return [i for i in pool.map(_bundle_one, todo, chunksize=8) if i]
    return [i for i in map(_bundle_one, todo) if i]


def plain_why(notes, isin="", period=""):
    """Why a period did not run, in words the page can show. The batch's own
    reasons (LookupError: 'no Sept'24 portfolio', 'not in the NAV / flows
    file') are already plain and keep their words; anything else is a fault in
    the data or the engine, which the page names as such while the log keeps
    the exception for the desk."""
    text = "; ".join(notes)
    if text.startswith("LookupError: "):
        return text[len("LookupError: "):]
    print(f"{isin} {period}: not run ({text})", file=sys.stderr)
    return "its figures could not be worked out from the files as they are; the nightly's log has the detail"


def publish_engine(folder, generated):
    """The engine's modules beside the bundles (data/engine/), for the page's
    working-file worker. Published BY THE NIGHTLY, with the bundles it wrote,
    and not by the page's deploy: a push that changes the engine would
    otherwise put new code in front of last night's bundles for the hours
    until the next run, and a bundle and the code reading it must be of one
    build. The modules are compiled once here, so a file that would not even
    import in the browser fails the build instead."""
    os.makedirs(folder, exist_ok=True)
    for f in ENGINE:
        dst = os.path.join(folder, f)
        shutil.copy2(os.path.join(HERE, f), dst)
        with open(dst, encoding="utf-8") as fh:
            compile(fh.read(), dst, "exec")             # a SyntaxError here, not in a reader's browser
    # The build these modules are of. Every bundle carries the same stamp
    # (write_bundles), and the page restarts its worker when this one changes:
    # a tab left open across a publish must not read tonight's bundles with
    # yesterday's code, nor a half-published set (hb.build refuses a bundle
    # whose stamp is not the engine's).
    with open(os.path.join(folder, "build.json"), "w", encoding="utf-8") as fh:
        json.dump(dict(generated=generated), fh)


def build(out, jobs=2, funds=None, force=False, today=None):
    """Write out/index.json and out/funds/*.json; EXIT_UNCHANGED if there is
    nothing new since the last publish (and not `force`)."""
    fp = fingerprint()
    if not force and not funds and os.path.exists(PUBLISHED):
        if json.load(open(PUBLISHED, encoding="utf-8")).get("fingerprint") == fp:
            print("inputs and engine unchanged since the last publish; nothing to build", file=sys.stderr)
            return EXIT_UNCHANGED
    book = b.load_book()
    lay = live.apply(book, today=today)
    end = live.price_end(book)
    print(f"live: NAVs to {lay.navs_to} (+{lay.nav_days_added} days), +{lay.market_days_added} market days, "
          f"+{lay.ter_months_added} TER months, {len(lay.flags)} flags; "
          f"price file to {end}", file=sys.stderr)
    results = b.compute(book=book, funds=funds, jobs=jobs, end=end)
    generated = dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")

    # a merger or demerger NSE lists for a company a period holds, inside the
    # period, that the merger sheet has no row for: its value is lost on the
    # ex-date until the sheet has the ratio (holiday_nav_live.apply)
    flags_by = collections.defaultdict(list)
    for f in lay.flags:
        flags_by[f["isin"]].append(f)

    def flags_for(isin, sheet, day0, last):
        held = {r["isin"] or book.fixes.get(r["name"]) for r in book.portfolios.get((sheet, isin), [])}
        return [f"{f['company']}: NSE lists a {f['purpose'].lower()} on {f['ex']:%d-%b-%Y} that the merger "
                f"sheet has no ratio for, so nothing is credited for it yet"
                for i in held if i for f in flags_by.get(i, []) if day0 < f["ex"] <= last]

    by_fund, not_run = collections.defaultdict(list), []
    for (isin, key), res, acts, notes in results:
        sheet = b.PERIOD[key].sheet
        name = book.portfolios[(sheet, isin)][0]["scheme"]
        if res is None:
            not_run.append(not_run_entry(isin, name, key, notes))
            continue
        by_fund[(isin, name)].append((key, res, acts, notes))

    as_of, model = model_funds()
    weight = {i: w for i, _, w in model}
    names = {}
    tmp = out + ".tmp"
    shutil.rmtree(tmp, ignore_errors=True)
    os.makedirs(os.path.join(tmp, "funds"))
    index_funds = []
    for (isin, name), items in sorted(by_fund.items(), key=lambda kv: kv[0][1].lower()):
        names[isin] = name
        fj = fund_json(isin, name, items, end, generated, flags_for)
        with open(os.path.join(tmp, "funds", f"{isin}.json"), "w", encoding="utf-8") as fh:
            json.dump(fj, fh, separators=(",", ":"))
        index_funds.append(index_entry(fj, weight))
    os.makedirs(os.path.join(tmp, "inputs"))
    bundled = write_bundles(book, sorted(names), end, os.path.join(tmp, "inputs"), jobs, generated)
    publish_engine(os.path.join(tmp, "engine"), generated)
    not_covered = [dict(isin=i, name=n, weight=w, why=("not in the portfolio file, so it has no day-0 holdings"
                                            if not any(k[1] == i for k in book.portfolios)
                                            else "no period could be run"))
                   for i, n, w in model if i not in names]
    # the earlier of the two flows sources' last days: most funds (422 of 492)
    # take the manager's Flows sheet, which ends first, and "taken as zero
    # after" must not promise a flow the page does not have
    mf = [d for d in (book.manager_flows_until, book.flows_until) if d]
    terms = [max(er) for er in book.expense.values() if er]
    # the dividend file's last ex-date: the only source of dividends (the nightly
    # no longer pays NSE's), so the page says how far it runs
    div_to = max((max(v) for v in book.dividends.values() if v), default=None)
    # the latest last day of any period (30-Sep-2026 while every period is
    # complete), not the price file's: the page's "figures to" reads this
    last = max((p["last"] for f in index_funds for p in f["periods"]), default=end.isoformat())
    index = dict(version=VERSION, generated=generated, end=last,
                 sources=dict(prices=end.isoformat(), navs=lay.navs_to.isoformat() if lay.navs_to else None,
                              dividends=div_to.isoformat() if div_to else None,
                              flows=min(mf).isoformat() if mf else None,
                              ter=(f"{max(terms)[0]}-{max(terms)[1]:02d}" if terms else None),
                              corporateActions=lay.ca_to.isoformat() if lay.ca_to else None),
                 model=dict(asOf=as_of, funds=[i for i, _, _ in model]),
                 # both switched on with the tile itself: the page, the upload route
                 # and Pyodide arrive with the one ./scripts/deploy.sh (runbook 7g),
                 # and the page says so plainly if either is not answering
                 features=dict(workingFile=bool(bundled), uploads=True),
                 funds=index_funds, notCovered=not_covered,
                 # as many as the Inputs card lists (auth/src/hnavuploads.mjs LIST_N), each
                 # with the key the card matches the inbox's list on
                 uploads=[{k: e.get(k) for k in ("key", "kind", "name", "size", "uploaded", "by", "status", "detail")}
                          for e in read_ledger()[-50:]][::-1],
                 notRun=sorted(not_run, key=lambda r: (r["name"].lower(), [p.key for p in b.PERIODS].index(r["key"]))))
    with open(os.path.join(tmp, "index.json"), "w", encoding="utf-8") as fh:
        json.dump(index, fh, separators=(",", ":"))
    with open(os.path.join(tmp, "build.json"), "w", encoding="utf-8") as fh:
        json.dump(dict(fingerprint=fp, generated=generated, end=end.isoformat(), funds=len(index_funds)), fh)
    shutil.rmtree(out, ignore_errors=True)
    os.replace(tmp, out)
    print(f"{len(bundled)} working-file bundles", file=sys.stderr)
    print(f"{len(index_funds)} funds, {sum(len(f['periods']) for f in index_funds)} periods to {end}; "
          f"{len(not_run)} not run; {len(not_covered)} model fund(s) not covered -> {os.path.relpath(out)}",
          file=sys.stderr)
    return 0


def mark_published(out):
    """Record out/build.json as what the site now shows (see the docstring)."""
    info = json.load(open(os.path.join(out, "build.json"), encoding="utf-8"))
    os.makedirs(live.LIVE, exist_ok=True)
    with open(PUBLISHED, "w", encoding="utf-8") as fh:
        json.dump(info, fh, indent=1)
        fh.write("\n")
    print(f"published: {info['funds']} funds to {info['end']}", file=sys.stderr)


INBOX = "pipeline-store/holiday-nav/inbox/"
# Who asked for each upload, written by the auth function before it signs the
# upload's URL (auth/src/hnavuploads.mjs): the same path under inbox-log/,
# plus .json. The URL is signed over the host alone, so S3 metadata could not
# carry it, and neither can the size be held to what the page declared --
# which is why ingest checks the size itself (MAX_BYTES).
INBOX_LOG = "pipeline-store/holiday-nav/inbox-log/"
MAX_BYTES = 300 * 1024 * 1024
LEDGER = os.path.join(live.LIVE, "ingested.json")


# What each input holds, measured the same way before and after an upload:
# the check refuses an upload that holds less than the file it would replace.
# A floor alone would have let an export cut short through -- a price file
# from July only still prices 500 companies, and every period that starts in
# 2023 or 2024 would lose its day 0. The numbers go into the ledger, so the
# page can say what a refused file was short of.

def _stats_prices():
    isins, first, last = set(), "9999", ""
    with gzip.open(b.PRICES_HELD, "rt", encoding="utf-8") as fh:
        next(fh)
        for line in fh:
            i, d = line.split(",", 2)[:2]
            isins.add(i)
            first, last = min(first, d), max(last, d)
    return dict(n=len(isins), first=first, last=last)


def _stats_series():
    cols, last = set(), ""
    for r in csv.DictReader(gzip.open(b.SERIES, "rt", newline="", encoding="utf-8")):
        cols.add(r["col"])
        if r["nav"]:
            float(r["nav"])                              # a "#N/A" cell fails here, not in tonight's build
            last = max(last, r["date"])
    return dict(n=len(cols), last=last)


def _stats_dividends():
    n, first, last = 0, "9999", ""
    for r in csv.DictReader(open(b.DIVIDENDS, newline="", encoding="utf-8")):
        float(r["amount"])
        dt.date.fromisoformat(r["ex_date"])
        n, first, last = n + 1, min(first, r["ex_date"]), max(last, r["ex_date"])
    return dict(n=n, first=first, last=last)


def _stats_portfolios():
    sheets = collections.Counter()
    for r in csv.DictReader(gzip.open(b.PORTFOLIOS, "rt", newline="", encoding="utf-8")):
        for k in ("shares", "mv", "aum", "weight"):
            if r[k]:
                float(r[k])                              # every number the batch will read is a number
        sheets[r["sheet"]] += 1
    return dict(n=sum(sheets.values()), **{s: sheets.get(s, 0) for s in b.SHEETS})


def _stats_flows():
    n, last = 0, ""
    for r in csv.DictReader(gzip.open(b.MANAGER_FLOWS, "rt", newline="", encoding="utf-8")):
        float(r["flow_cr"])
        n, last = n + 1, max(last, r["date"])
    return dict(n=n, last=last)


def _stats_mergers():
    return dict(n=sum(1 for _ in csv.DictReader(open(b.MERGERS, newline="", encoding="utf-8"))))


def _covers(new, old, floor, keys_at_least=("n",), not_later=("first",), not_earlier=("last",)):
    """(ok, why not): `new` holds at least what `old` did -- 98% of its count
    (a fund closing, a company delisting is allowed for), starting no later
    and running no shorter -- and at least the floor where there is no old."""
    if new.get("n", 0) < floor:
        return False, f"holds {new.get('n', 0):,}, fewer than {floor:,}"
    if old:
        for k in keys_at_least:
            if new.get(k, 0) < 0.98 * old.get(k, 0):
                return False, f"holds {new.get(k, 0):,} where the file in use holds {old.get(k, 0):,}"
        for k in not_later:
            if k in old and new.get(k, "9999") > old[k]:
                return False, f"starts on {new.get(k)}, after the file in use ({old[k]})"
        for k in not_earlier:
            if k in old and new.get(k, "") < old[k]:
                return False, f"ends on {new.get(k)}, before the file in use ({old[k]})"
    return True, ""


# kind -> (what it is, the files it rewrites, the reader, the measure, the
# floor, the per-sheet keys). A reader is the batch's own (holiday_nav_batch),
# the one the manager's files have gone through since Oct-2026.
KINDS = {
    "portfolios": ("the portfolio file (Portfolios Hn Nov.xlsx)", [b.PORTFOLIOS],
                   lambda p: b.extract_portfolios(p, keep_others=True), _stats_portfolios, 1000, ("n",) + tuple(b.SHEETS)),
    "mergers": ("the merger sheet (merger demerger final.xlsx)", [b.MERGERS, b.EX_DATES],
                lambda p: b.extract_mergers(p, None), _stats_mergers, 10, ("n",)),
    "navflows": ("the NAV, AUM and flows file (Equity_NAV_AUM_Netflow.xlsx)", [b.SERIES],
                 lambda p: b.extract_series(p), _stats_series, 300, ("n",)),
    "flows": ("the manager's flows (the Flows sheet of his workbook)", [b.MANAGER_FLOWS],
              lambda p: b.extract_manager_flows(p), _stats_flows, 100_000, ("n",)),
    "prices": ("the price file (Holiday NAV Prices.xlsx)", [b.PRICES, b.PRICES_HELD],
               lambda p: b.extract_prices(p), _stats_prices, 500, ("n",)),
    # the dividends' only source since Oct-2026 (the nightly no longer pays
    # NSE's: holiday_nav_live). Read into the span of ex-dates the file
    # covers, so _covers measures the whole file the runs read, not the upload
    "dividends": ("the dividend file (Holiday NAV Dividend.xlsx)", [b.DIVIDENDS],
                  lambda p: b.extract_dividends(p), _stats_dividends, 1000, ("n",)),
}
# The order they are read in, when several came in on one night: the
# portfolios first, because the manager's flows keep the portfolios' funds'
# columns (extract_manager_flows) and the price file is cut to the
# portfolios' and the merger sheet's companies (trim_prices); the prices last.
# The dividends depend on nothing and nothing on them.
ORDER = ["portfolios", "mergers", "navflows", "flows", "dividends", "prices"]
# ...and what has to be read again when one of them changes on a night the
# other did not come in: from the newest upload of it that was used, still in
# the inbox. Before any has been uploaded the inputs are the ones extracted
# from the manager's Drive files, which are not on the runner; the ledger then
# says the new companies are priced from the next price upload.
DEPENDS = {"portfolios": ["flows", "prices"], "mergers": ["prices"]}
# ...and the kinds whose upload is merged into the input rather than replacing
# it whole -- a dividend file replaces only the ex-dates it covers, a portfolio
# file of more funds only its funds -- so every upload of them is read, oldest
# first: two files of different weeks sent before one nightly both count. Of
# the others only the newest matters, and the rest are marked replaced.
MERGED = {"dividends", "portfolios"}
# _covers' first/last rules, by kind. A dividend upload replaces only its own
# dates and keeps the rest, so the file's first and last dividends move only
# when the upload takes one back -- a wrong dividend on the newest ex-date,
# corrected -- and refusing that would leave it there for good. Its own
# check (extract_dividends: not a tenth fewer for its dates) guards the span.
COVERS = {"dividends": dict(not_later=(), not_earlier=())}


def read_ledger():
    return json.load(open(LEDGER, encoding="utf-8")) if os.path.exists(LEDGER) else []


def _stamp():
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


class NotFetched(Exception):
    """The upload could not be downloaded: the store's fault, not the file's."""


def _read_one(client, bucket, kind, key, name, tmp):
    """Read the upload at `key` as `kind`, in place of the input it replaces;
    (ok, detail). On any failure every file it rewrote is put back as it was."""
    what, targets, reader, stats, floor, keys = KINDS[kind]
    src = os.path.join(tmp, os.path.basename(name) or "upload.xlsx")
    try:
        client.download_file(bucket, key, src)
    except Exception as e:                              # noqa: BLE001 -- tried again next run (ingest)
        raise NotFetched(f"{type(e).__name__}: {e}") from e
    keep = {t: os.path.join(tmp, f"keep-{i}") for i, t in enumerate(targets) if os.path.exists(t)}
    for t, k in keep.items():
        shutil.copy2(t, k)
    try:
        old = stats() if keep else None
    except Exception:                                   # noqa: BLE001 -- an unreadable old file measures as nothing
        old = None
    try:
        reader(src)
        new = stats()
        ok, why = _covers(new, old, floor, keys_at_least=keys, **COVERS.get(kind, {}))
        if ok:
            b.load_book()                               # the build's own reading of every input, end to end
    except b.Refused as e:                              # read, and refused on purpose: its own words
        ok, why, new = False, str(e).rstrip("."), {}
    except Exception as e:                              # noqa: BLE001
        ok, why, new = False, f"could not be read as {what}: {type(e).__name__}: {e}"[:300], {}
    if not ok:
        for t, k in keep.items():
            shutil.copy2(k, t)
        for t in targets:
            if t not in keep and os.path.exists(t):
                os.remove(t)
        return False, f"{why}; the earlier file is still used"
    return True, ", ".join(f"{k} {v:,}" if isinstance(v, int) else f"{k} {v}" for k, v in new.items())


def ingest(client=None, bucket=None):
    """The tile's uploads into the batch's inputs. Each upload is read by the
    batch's own reader for its input: a whole replacement for most, so of
    several of one kind since the last run the newest is read and the rest are
    marked as replaced by it; merged into it for the dividends and the
    portfolios (MERGED), so every one of those is read, oldest first. An upload whose file cannot be read, holds
    less than the file in use (_covers), or leaves the batch unable to load
    its inputs, is refused and the input stays as it was. Every upload ends up
    in LEDGER once -- except one that could not even be downloaded, which is
    left for the next run rather than refused for a fault that was not its."""
    bucket = bucket or os.environ.get("PIPELINE_STORE_BUCKET")
    if not bucket:
        print("no upload store configured (PIPELINE_STORE_BUCKET); no new uploads", file=sys.stderr)
        return 0
    if client is None:
        import boto3
        client = boto3.client("s3")
    ledger = read_ledger()
    done = {e["key"] for e in ledger}
    new, token = [], None
    while True:
        kw = dict(Bucket=bucket, Prefix=INBOX)
        if token:
            kw["ContinuationToken"] = token
        page = client.list_objects_v2(**kw)
        new += [o for o in page.get("Contents", []) if o["Key"] not in done]
        if not page.get("IsTruncated"):
            break
        token = page["NextContinuationToken"]
    if not new:
        print("no new uploads", file=sys.stderr)
        return 0
    by_kind = collections.defaultdict(list)
    for o in new:
        parts = o["Key"][len(INBOX):].split("/", 1)
        by_kind[parts[0] if len(parts) == 2 else ""].append(o)
    import tempfile
    used = []
    for kind in ORDER + sorted(k for k in by_kind if k not in ORDER):
        objs = sorted(by_kind.get(kind, []), key=lambda o: o["Key"])
        for o in objs:
            log = {}
            try:
                body = client.get_object(Bucket=bucket, Key=INBOX_LOG + o["Key"][len(INBOX):] + ".json")["Body"]
                log = json.loads(body.read())
            except Exception:                                 # noqa: BLE001 -- no log: "by" stays empty
                pass
            entry = dict(key=o["Key"], kind=kind,
                         name=log.get("name") or o["Key"].rsplit("/", 1)[-1].split("-", 2)[-1],
                         size=o["Size"], uploaded=o["LastModified"].isoformat() if hasattr(o["LastModified"], "isoformat")
                         else str(o["LastModified"]), by=log.get("by") or "", at=_stamp())
            if kind not in KINDS:
                entry.update(status="rejected", detail="not a kind of input the tile reads")
            elif o["Size"] > MAX_BYTES:
                entry.update(status="rejected", detail="larger than 300 MB")
            elif o is not objs[-1] and kind not in MERGED:
                entry.update(status="replaced", detail="a newer upload of the same file came in before it was read")
            elif kind in MERGED and any(e["kind"] == kind and e["status"] == "used" and e["key"] > o["Key"]
                                        for e in ledger):
                # an older file that arrived (or could be fetched) only after a
                # newer one was read: read now, it would undo the newer one's
                # corrections for the dates both cover
                entry.update(status="replaced", detail="a newer upload of the same file was read before it")
            else:
                with tempfile.TemporaryDirectory() as tmp:
                    try:
                        ok, detail = _read_one(client, bucket, kind, o["Key"], entry["name"], tmp)
                    except NotFetched as e:
                        print(f"upload {o['Key']}: not downloaded this run ({e}); the next run tries again",
                              file=sys.stderr)
                        if kind in MERGED:
                            # the newer ones wait too: read after it, in order, the next night
                            print(f"  and the later {kind} uploads wait for it", file=sys.stderr)
                            break
                        continue
                entry.update(status="used" if ok else "rejected", detail=detail)
                if ok:
                    used.append(kind)
            print(f"upload {entry['key']}: {entry['status']} ({entry.get('detail', '')})", file=sys.stderr)
            ledger.append(entry)
    # what a changed portfolio file or merger sheet makes stale (DEPENDS)
    for kind in [k for k in ORDER if k in used and k in DEPENDS]:
        for dep in DEPENDS[kind]:
            if dep in used:
                continue                                      # read tonight already, after it (ORDER)
            last = next((e for e in reversed(ledger) if e["kind"] == dep and e["status"] == "used"), None)
            mine = next(e for e in reversed(ledger) if e["kind"] == kind and e["status"] == "used")
            if last is None:
                mine["detail"] += f"; {KINDS[dep][0]} is the one from before uploads, so what this adds is in it " \
                                  f"only from the next upload of that file"
                continue
            with tempfile.TemporaryDirectory() as tmp:
                try:
                    ok, detail = _read_one(client, bucket, dep, last["key"], last["name"], tmp)
                except NotFetched as e:
                    ok, detail = False, f"could not be fetched again ({e})"
            mine["detail"] += f"; {last['name']} read again for it" if ok else f"; {last['name']} not read again: {detail}"
            print(f"re-read {dep} from {last['key']}: {'ok' if ok else detail}", file=sys.stderr)
    # a portfolio file can bring funds the ACE expense file never had; fetch
    # tonight runs before ingest, so without this they would wait a night for
    # an expense ratio and be "not run" on the page meanwhile
    if "portfolios" in used:
        try:
            live.fetch_ter_history()
        except Exception as e:                            # noqa: BLE001 -- the next night's fetch asks again
            print(f"AMFI TER history: not fetched this run ({type(e).__name__}: {e})", file=sys.stderr)
    os.makedirs(live.LIVE, exist_ok=True)
    with open(LEDGER, "w", encoding="utf-8") as fh:
        json.dump(ledger, fh, indent=1)
        fh.write("\n")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("fetch")
    sub.add_parser("ingest")
    bp = sub.add_parser("build")
    bp.add_argument("--out", required=True)
    bp.add_argument("--jobs", type=int, default=2)
    bp.add_argument("--funds", nargs="*")
    bp.add_argument("--force", action="store_true", help="build even if nothing changed since the last publish")
    mp = sub.add_parser("mark-published")
    mp.add_argument("--from", dest="out", required=True)
    a = ap.parse_args(argv)
    if a.cmd == "fetch":
        for name in live.fetch_all():
            # a GitHub Actions annotation: the run goes on, and says what it went on without
            print(f"::warning::{name} could not be fetched; the build uses what was fetched before")
        return 0
    if a.cmd == "ingest":
        return ingest()
    if a.cmd == "build":
        return build(a.out, a.jobs, a.funds, a.force)
    mark_published(a.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
