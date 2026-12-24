"""Load the sheets in inputs/ into the engine's files (research/datadump/holiday-nav).

    python -P load_inputs.py [folder of the sheets]

The sheets are the WhiteOak draft's, saved as values, so they lack things
holiday_nav_batch's own extract functions rely on: Price has no exchange
column, Flows no ISIN row, and Dividend and Price leave out most overseas
shares. Rerunning it on the same sheets writes the same files.

  Price      Indian shares: the sheet's series replaces the old one (the first
             of a share's two rows, then the second on days it has none, or
             where the first only repeats an old close). Overseas shares: the
             old series, continued by the sheet after its last day -- the
             sheet's overseas closes are dividend-adjusted (Coca-Cola's of
             Nov-2023 are 8% low), and the dividends are paid as well. A share
             the sheet does not have keeps what it had.
  Dividend   as declared, exactly as in the sheet (the manager's method), for
             every Indian share it lists; overseas, only the ex-dates after
             the old file's last. A share it does not list keeps its rows.
  Expense    the sheet's, but a blank or a 0 does not replace a figure.
  Flows      replaces the manager's flows, by fund name.
  Mergers    rows the merger list lacks are added. Sobha partly paid is dated
             6-Dec-2024, the day after its last close (CORRECTED).
  NAV, days  AMFI's NAVs (live/amfi-nav.csv) and NSE's trading days
             (live/nse-days.csv) carry the NAV / flows files and the calendar
             to the run's end, with the Flows sheet's flows.
"""
import collections, csv, gzip, io, multiprocessing, os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "pipeline"))
import holiday_nav_batch as b                                  # noqa: E402
import holiday_nav_live as live                                # noqa: E402
from holiday_nav_extract import excel_date, iter_sheet         # noqa: E402

SRC = os.path.join(HERE, "..", "..", "inputs", "WOC new draft (Nov end)")
# (old ISIN, new ISIN) -> effective date, where the sheet's is wrong. Sobha's
# partly paid share is dated 1-Oct-2024 there but traded to 5-Dec-2024; a date
# before the Nov-2024 portfolio would mean its swap is never applied.
CORRECTED = {("IN9671H01013", "INE671H01015"): "2024-12-06"}
num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
indian = lambda isin: isin.startswith("IN")


def gz_rows(path):
    with gzip.open(path, "rt", newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def write(path, cols, rows):
    """Whole file or nothing: written beside it, then moved over it."""
    tmp = path + ".part"
    raw = open(tmp, "wb")
    if path.endswith(".gz"):                       # no timestamp: same rows, same bytes
        fh = io.TextIOWrapper(gzip.GzipFile("", "wb", fileobj=raw, mtime=0), encoding="utf-8", newline="")
    else:
        fh = io.TextIOWrapper(raw, encoding="utf-8", newline="")
    with raw, fh:
        w = csv.writer(fh, lineterminator="\n")
        w.writerow(cols)
        w.writerows(rows)
    os.replace(tmp, path)


def by_date(path, sheet):
    """[(ISIN, name, {ISO date: number})] of a Price / Dividend sheet: a row of
    date serials, then name, ISIN and a figure under each date."""
    dates, out = None, []
    for _, c in iter_sheet(path, sheet):
        if dates is None:
            serial = {j: v for j, v in c.items() if num(v)}
            if len(serial) > 100:
                dates = {j: excel_date(v).isoformat() for j, v in serial.items()}
            continue
        isin = c.get(1)
        if isinstance(isin, str) and b.ISIN_SHAPE.fullmatch(isin.strip()):
            out.append((isin.strip(), str(c.get(0, "")).strip(),
                        {dates[j]: v for j, v in c.items() if j in dates and num(v) and v > 0}))
    return out


def one_series(first, second):
    """The first row's closes, the second's on days the first has none -- or
    has only its last close repeated (5 days or more) while the second moves."""
    day, run = {d: (c, "NSE") for d, c in first.items()}, []
    ds = sorted(first)
    for k, d in enumerate(ds + [None]):
        if run and (d is None or first[d] != first[run[0]]):
            seen = {second[x] for x in run if x in second}
            if len(run) > 5 and len(seen) > 1:
                for x in run[1:]:
                    if x in second:
                        del day[x]
            run = []
        if d is not None:
            run.append(d)
    for d, c in second.items():
        day.setdefault(d, (c, "BSE"))
    return day


def load_prices(src):
    old, label = collections.defaultdict(dict), {}
    with gzip.open(b.PRICES, "rt", encoding="utf-8") as fh:
        next(fh)
        for line in fh:
            isin, d, close, exch = line.rstrip("\r\n").split(",")
            old[isin][d] = (close, exch)
            label[isin] = exch
    sheet = collections.defaultdict(list)
    for isin, _, closes in by_date(os.path.join(src, "Price.xlsx"), "Price"):
        if closes:
            sheet[isin].append(closes)
    n = collections.Counter()
    for isin, rows in sheet.items():
        if not indian(isin) and isin in old:
            end = max(old[isin])
            old[isin].update({d: (repr(c), label[isin]) for d, c in rows[0].items() if d > end})
            n["overseas continued"] += 1
        elif len(rows) == 1:
            old[isin] = {d: (repr(c), label.get(isin, "")) for d, c in rows[0].items()}
            n["one row"] += 1
        else:
            old[isin] = {d: (repr(c), e) for d, (c, e) in one_series(rows[0], rows[1]).items()}
            n["two rows"] += 1
    n["kept as they were"] = len(old) - len(sheet)
    write(b.PRICES, ["isin", "date", "close", "exchange"],
          ((i, d, *old[i][d]) for i in sorted(old) for d in sorted(old[i])))
    print("prices:", dict(n))
    b.trim_prices()


def load_dividends(src):
    old = list(csv.DictReader(open(b.DIVIDENDS, newline="", encoding="utf-8")))
    sheet = {}
    for isin, name, amounts in by_date(os.path.join(src, "Dividend.xlsx"), "Dividend"):
        sheet.setdefault(isin, (name, amounts))
    end = {}
    for r in old:
        if not indian(r["isin"]):
            end[r["isin"]] = max(r["ex_date"], end.get(r["isin"], ""))
    last = max(end.values())
    rows = [[r["isin"], r["ex_date"], r["amount"], r["company"]] for r in old
            if not (indian(r["isin"]) and r["isin"] in sheet)]
    rows += [[i, d, repr(v), name] for i, (name, amounts) in sheet.items() for d, v in amounts.items()
             if indian(i) or d > last]
    write(b.DIVIDENDS, ["isin", "ex_date", "amount", "company"], sorted({(r[0], r[1]): r for r in rows}.values()))
    print(f"dividends: {len(old)} -> {len(rows)}")


def load_expense(src):
    old = list(csv.DictReader(open(b.EXPENSE, newline="", encoding="utf-8")))
    data = {(r["month"], r["scheme_isin"]): [r["scheme_isin"], r["scheme"], r["month"], r["expense_ratio_pct"]]
            for r in old}
    rows = [c for _, c in iter_sheet(os.path.join(src, "Expense Ratio.xlsx"), "Expense Ratio")]
    at = next(k for k, c in enumerate(rows) if str(c.get(1, "")).startswith("INF"))
    names, isins, n = rows[at - 1], rows[at], 0
    for c in rows[at + 1:]:
        if not num(c.get(0)):
            continue
        month = f"{excel_date(c[0]):%Y%m}"
        for j, isin in isins.items():
            if j and num(c.get(j)) and c[j] > 0:
                data[month, isin] = [isin, names.get(j, ""), month, repr(float(c[j]))]
                n += 1
    write(b.EXPENSE, ["scheme_isin", "scheme", "month", "expense_ratio_pct"], (data[k] for k in sorted(data)))
    print(f"expense ratio: {len(old)} -> {len(data)} fund-months, {n} from the sheet")


def load_flows(src):
    """-> {scheme name: {ISO date: Cr}}, for load_navs."""
    rows = [c for _, c in iter_sheet(os.path.join(src, "Flows.xlsx"), "Flows")]
    at = next(k for k, c in enumerate(rows) if c.get(0) == "Row Labels")
    names = {j: v.strip() for j, v in rows[at].items() if j and isinstance(v, str)}
    isin_of = {}
    for r in gz_rows(b.PORTFOLIOS):
        isin_of.setdefault(r["scheme"], r["scheme_isin"])
    flows = collections.defaultdict(dict)
    for c in rows[at + 1:]:
        if num(c.get(0)):
            d = excel_date(c[0]).isoformat()
            for j, name in names.items():
                if num(c.get(j)):
                    flows[name][d] = c[j]
    col = {name: j for j, name in reversed(list(names.items()))}
    out = [[col[f], f, isin_of[f], d, repr(float(v))] for f in flows if f in isin_of for d, v in flows[f].items()]
    covered = {isin_of[f] for f in flows if f in isin_of}
    # a portfolio fund the sheet has no column for keeps its old one
    kept = [[int(r["col"]) + 10000 if int(r["col"]) < 10000 else int(r["col"]), r["scheme"], r["scheme_isin"],
             r["date"], r["flow_cr"]] for r in gz_rows(b.MANAGER_FLOWS)
            if r["scheme_isin"] in set(isin_of.values()) - covered]
    write(b.MANAGER_FLOWS, ["col", "scheme", "scheme_isin", "date", "flow_cr"],
          sorted(out + kept, key=lambda r: (r[3], r[0])))
    print(f"flows: {len(covered)} of {len(isin_of)} portfolio funds, {len({r[2] for r in kept})} keep their old column")
    return flows


def load_mergers(src):
    rows = list(csv.reader(open(b.MERGERS, newline="", encoding="utf-8")))
    have, added = {(r[0], r[2], r[4]) for r in rows[1:]}, []
    it = (c for _, c in iter_sheet(os.path.join(src, "merger demerger.xlsx"), "merger demerger"))
    at = {str(v).strip(): j for j, v in next(it).items()}
    for c in it:
        g = lambda k: c.get(at[k], "")
        old, new, action = str(g("isin_of_old_company")).strip(), str(g("isin_of_final_company")).strip(), str(g("corporate_action")).strip()
        if not old or (old, action, new) in have:
            continue
        a, z = g("shares_of_old_company"), g("shares_of_new_company")
        added.append([old, g("company"), action, str(g("merged_with") or g("demerged_to")).strip(), new,
                      CORRECTED.get((old, new)) or excel_date(g("effective_date")).isoformat(), f"{a:g}", f"{z:g}", repr(z / a)])
    write(b.MERGERS, rows[0], rows[1:] + added)
    print("mergers added:", added)


def load_navs(flows):
    ok = {d for d, st in live.read_days().items() if st == "ok"}
    days = {r["date"] for r in csv.DictReader(open(b.MARKET_DAYS, encoding="utf-8"))}
    write(b.MARKET_DAYS, ["date"], [[d] for d in sorted(days | {d.isoformat() for d in ok})])
    amfi = live.read_navs()
    run = sorted(d for d in ok if d <= b.END)
    scheme = {}
    for r in gz_rows(b.PORTFOLIOS):
        scheme.setdefault(r["scheme_isin"], r["scheme"])
    for path in (b.SERIES, b.SERIES_EXTRA):
        rows, cols = gz_rows(path), collections.OrderedDict()
        for r in rows:
            cols.setdefault((r["col"], r["scheme_isin"]), {})[r["date"]] = r
        n, skipped = 0, []
        for (col, isin), s in cols.items():
            navs = amfi.get(isin) or amfi.get(b.SCHEME_ALIASES.get(isin, ""), {})
            # the same plan? the file's last day repeats the NAV before it, so
            # any earlier October day will do (IDBI's merged funds fail it)
            both = [d for d in run if d in navs and s.get(d.isoformat(), {}).get("nav")]
            if not any(abs(float(s[d.isoformat()]["nav"]) - navs[d]) < 1e-3 for d in both):
                skipped.append(next(iter(s.values()))["scheme"])
                continue
            fl = flows.get(scheme.get(isin)) or flows.get(next(iter(s.values()))["scheme"]) or {}
            end = max(s)
            for d in run:
                k = d.isoformat()
                if d not in navs:
                    continue
                r = s.setdefault(k, dict(col=col, scheme_isin=isin, scheme=next(iter(s.values()))["scheme"],
                                         date=k, nav="", flow_cr=""))
                r["nav"] = repr(navs[d])
                # the main file's last day is a placeholder: every flow on it 0
                if k in fl and (k > end or k == end and not float(r["flow_cr"] or 0)):
                    r["flow_cr"] = repr(float(fl[k]))
                n += 1
        out = [r for s in cols.values() for r in s.values()]
        order = {k: int(k[0].lstrip("x")) for k in cols}
        out.sort(key=lambda r: (r["date"], order[r["col"], r["scheme_isin"]]))
        head = ["col", "scheme_isin", "scheme", "date", "nav", "flow_cr"]
        write(path, head, ([r[h] for h in head] for r in out))
        print(f"{os.path.basename(path)}: {n} fund-days on AMFI's NAV; {len(skipped)} not continued: {skipped[:8]}")


if __name__ == "__main__":
    src = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else SRC
    load_mergers(src)                              # first: trim_prices reads the list
    prices = multiprocessing.Process(target=load_prices, args=(src,))      # the slow one
    prices.start()
    load_dividends(src)
    load_expense(src)
    load_navs(load_flows(src))
    prices.join()
    sys.exit(prices.exitcode)
