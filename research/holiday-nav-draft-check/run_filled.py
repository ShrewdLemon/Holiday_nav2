"""Both funds on the filled Price sheet, with the draft's other inputs.

    python -P run_filled.py <saved.pkl from extract_draft.py> <filled .csv.gz from fill_prices.py> <results.pkl>

Prices: the filled sheet (a stock's own price before a carried one; of two
rows for one ISIN, the first). NAVs, flows, expense ratios, dividends and
trading days: the draft workbook's. Mergers and demergers: batch/merger-demerger.csv.
Prints each period's last-day holiday NAV and the gap to the workbook's saved figures.
"""
import sys, os, pickle, dataclasses, datetime as dt, bisect
PIPE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "pipeline")
sys.path.insert(0, PIPE); os.chdir(PIPE)
import holiday_nav_batch as b, holiday_nav as h
SAVED, FILLED, OUT = (os.path.abspath(a) for a in sys.argv[1:4])
S = pickle.load(open(SAVED, "rb"))
FUNDS = {"INF179K01608": "HDFC Flexi Cap Fund(G)", "INF03VN01506": "WOC Flexi Cap Fund-Reg(G)"}
END = dt.date(2026, 11, 30)
book = b.load_book()
print("engine expense units, HDFC 2026-09:", book.expense.get("INF179K01608", {}).get((2026, 9)), "file:", S["expense"]["INF179K01608"].get((2026, 9)))
import collections
import csv, gzip
prices = collections.defaultdict(dict)
carried = []
for r in csv.DictReader(gzip.open(FILLED, "rt")):      # a stock's own price first, then a carried one
    if r["carried"] == "1":
        carried.append(r)
    else:
        prices[r["isin"]].setdefault(dt.date.fromisoformat(r["date"]), float(r["close"]))
for r in carried:
    prices[r["isin"]].setdefault(dt.date.fromisoformat(r["date"]), float(r["close"]))
prices = dict(prices)
series, flow_days = dict(book.series), dict(book.flow_days)
for isin in FUNDS:
    navs, fl = S["NAVs"][isin], S["Flows"][isin]
    zero = sorted(d for d, n in navs.items() if not n or n <= 0)
    print(FUNDS[isin], 'zero NAV days dropped:', zero)
    series[isin] = {d: h.Day(nav=n, flow=fl.get(d, 0.0)) for d, n in navs.items() if n and n > 0}
    flow_days[isin] = set(fl)
mflows = {k: v for k, v in book.manager_flows.items()
          if k[1] not in set(FUNDS) | set(FUNDS.values()) | {b.SCHEME_ALIASES.get(i) for i in FUNDS}}
first_day = min(S["summary_days"])
md = frozenset({d for d in book.market_days if d < first_day} | set(S["summary_days"]))
expense = dict(book.expense); expense.update(S["expense"])
ebn = dict(book.expense_by_name); ebn.update(S["expense_by_name"])
book = dataclasses.replace(
    book, prices=h.PriceBook(prices), first_close={i: min(s) for i, s in prices.items()},
    last_close={i: max(s) for i, s in prices.items()}, dividends=S["Dividend"], market_days=md,
    expense=expense, expense_by_name=ebn, expense_from_amfi=frozenset(book.expense_from_amfi - set(FUNDS)),
    series=series, flow_days=flow_days, manager_flows=mflows, flows_until=END, manager_flows_until=None)
res = b.compute(book=book, funds=list(FUNDS), jobs=1, end=END)
out = []
for job, r, acts, notes in res:
    isin, key = job
    name = book.portfolios[(b.PERIOD[key].sheet, isin)][0]["scheme"]
    out.append(dict(isin=isin, key=key, name=name, res=r, acts=acts, notes=notes, cut=b.cut_of(key, END)))
pickle.dump(out, open(OUT, "wb"))
for o in out:
    r = o["res"]
    if r is None: print(o["name"], o["key"], "NOT RUN", o["notes"]); continue
    rows = r[2]
    print(o["name"], o["key"], r[1], rows[-1]["date"], len(rows) - 1, rows[0]["actual_nav"], rows[-1]["actual_nav"], round(rows[-1]["holiday_nav"], 4), "check:", r[4])
    for n in o["notes"]:
        if any(w in n.lower() for w in ("flow", "price", "expense", "left out", "no close")): print("     note:", n[:220])
# held lines with no price in the file on day 0
for o in out:
    if o["res"] is None: continue
    split = o["res"][3]
    print(o["name"], o["key"], "day-0 split (keep, cash, no price, by rule, total):", [round(x, 2) for x in split])
# against the workbook's own saved holiday NAVs (HDFC)
saved = {}
for fund, open_d, val_d, hn, an, req in S["saved"]:
    saved.setdefault((fund, open_d), {})[val_d] = (hn, an)
print("saved runs:", [(k[0][:12], k[1], len(v), max(v)) for k, v in saved.items()])
for o in out:
    if o["res"] is None: continue
    rows = o["res"][2]
    for (fund, open_d), s in saved.items():
        if fund != o["name"] or abs((open_d - rows[0]["date"]).days) > 3: continue
        ds = sorted(s); diffs = []
        for r in rows:
            if r["date"] in s and s[r["date"]][0]:
                diffs.append((abs(r["holiday_nav"] / s[r["date"]][0] - 1), r["date"], r["holiday_nav"], s[r["date"]][0]))
        if diffs:
            last = max(d for _, d, _, _ in diffs)
            ld = [x for x in diffs if x[1] == last][0]
            print(f"  vs workbook {o['key']} open {open_d}: {len(diffs)} days, max rel diff {max(diffs)[0]:.2e} on {max(diffs)[1]}, last {last}: ours {ld[2]:.4f} vs {ld[3]:.4f}")

