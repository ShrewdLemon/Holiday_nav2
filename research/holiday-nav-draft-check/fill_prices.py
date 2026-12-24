"""Fill the blanks of a draft workbook's Price sheet, never across a corporate action.

    python -I fill_prices.py <draft as .xlsx> <out.xlsx>

A blank on a trading day takes the stock's last close for up to one calendar
month after it (shaded yellow). Weekends, holidays and days before a stock's
first price stay blank. A blank on or after the ex-date of a bonus, split,
consolidation, capital reduction, demerger or merger that falls after the last
close stays blank (batch/nse-price-actions.csv, from nse_actions.py). A company
with a Merger row in batch/merger-demerger.csv gets no filled price from its
effective date; a demerger parent stops at its NSE ex-date. ICICI Securities,
missing from the draft's sheet, is added from the repo's NSE closes.

Writes <out.xlsx> (sheets Price, Not filled - corp action, Review - price jumps,
Notes) and <out>.csv.gz (isin, date, close, carried) for run_filled.py.
Save an .xlsb draft as .xlsx in Excel first.
"""
import collections, csv, datetime as dt, gzip, os, re, sys
import openpyxl
from dateutil.relativedelta import relativedelta
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
BATCH = os.path.join(HERE, "..", "datadump", "holiday-nav", "batch")
RENAMED = {"ANDHRACEMT": "INE666E01020", "RMCL": "INE172H01014"}   # old symbols, matched by name
ICICI_SEC = "INE763G01038"
num = lambda v: isinstance(v, (int, float))
D = lambda v: v.date() if isinstance(v, dt.datetime) else v


def fill(src, out):
    rows = [list(r) for r in openpyxl.load_workbook(src, read_only=True, data_only=True)["Price"].iter_rows(values_only=True)]
    W = max(len(r) for r in rows)
    for r in rows:
        r.extend([None] * (W - len(r)))
    dates = [D(v) for v in rows[9]]
    data = [i for i in range(11, len(rows)) if rows[i][1]]
    cnt = [sum(num(rows[i][j]) for i in data) for j in range(W)]
    mkt = [j for j in range(5, W) if cnt[j] >= 0.3 * max(cnt)]          # trading days
    if not any(rows[i][1] == ICICI_SEC for i in data):
        ic = {}
        with gzip.open(os.path.join(BATCH, "prices-held.csv.gz"), "rt") as f:
            next(f)
            for line in f:
                i, d, c = line.split(",", 3)[:3]
                if i == ICICI_SEC:
                    ic[dt.date.fromisoformat(d)] = float(c)
        mk = set(mkt)
        rows.append(["ICICI Securities Ltd.", ICICI_SEC, None, None, None] +
                    [ic.get(dates[j]) if j in mk else None for j in range(5, W)])
        data.append(len(rows) - 1)
    norm = lambda t: re.sub(r"\b(LTD|LIMITED|THE)\b|[^A-Z0-9]", "", (t or "").upper().split(" - (")[0])
    byname = {}
    for i in data:
        byname.setdefault(norm(rows[i][0]), rows[i][1])
    stops = collections.defaultdict(set)
    for r in csv.DictReader(open(os.path.join(BATCH, "nse-price-actions.csv"), encoding="utf-8")):
        isin = r["isin"] or RENAMED.get(r["symbol"]) or byname.get(norm(r["company"]))
        if isin:
            stops[isin].add((dt.date.fromisoformat(r["ex_date"]), "NSE: " + r["purpose"][:60]))
    exd = {(r["parent_isin"], r["effective"]): r["nse_ex_date"]
           for r in csv.DictReader(open(os.path.join(BATCH, "demerger-ex-dates.csv"), encoding="utf-8"))}
    merged_from = {}
    for m in csv.DictReader(open(os.path.join(BATCH, "merger-demerger.csv"), encoding="utf-8")):
        if not m["effective"]:
            continue
        eff = dt.date.fromisoformat(m["effective"])
        if m["action"] == "Merger":
            merged_from[m["old_isin"]] = min(eff, merged_from.get(m["old_isin"], eff))
        else:
            e = exd.get((m["old_isin"], m["effective"]))
            stops[m["old_isin"]].add((dt.date.fromisoformat(e) if e else eff,
                                      f"merger file: demerger into {m['new_company'][:40]}"))
    filled, blocked, jumps = set(), [], []
    for i in data:
        r, last, run = rows[i], None, None
        st, mf = sorted(stops.get(r[1], ())), merged_from.get(r[1])
        for j in mkt:
            if num(r[j]):
                if run and last and last[1] > 0 and not run["why"] and not 0.6 <= r[j] / last[1] <= 1.7:
                    jumps.append((r[0], r[1], last[0], last[1], dates[j], r[j], round(r[j] / last[1], 4), run["n"]))
                last, run = (dates[j], r[j]), None
                continue
            if not last or dates[j] > last[0] + relativedelta(months=1):
                continue
            why = f"merger file: merged {mf}" if mf and mf <= dates[j] else None
            if not why:
                hit = [(e, w) for e, w in st if last[0] < e <= dates[j]]
                if hit:
                    why = f"{hit[0][1]} (ex {hit[0][0]})"
            if why:
                blocked.append((r[0], r[1], last[0], last[1], dates[j], why))
            else:
                r[j] = last[1]
                filled.add((i, j))
            run = run or {"n": 0, "why": why}
            run["n"] += 1
    write(rows, filled, blocked, jumps, out)
    with gzip.open(os.path.splitext(out)[0] + ".csv.gz", "wt", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["isin", "date", "close", "carried"])
        for i in data:
            for j in mkt:
                if num(rows[i][j]):
                    w.writerow([rows[i][1], dates[j].isoformat(), rows[i][j], int((i, j) in filled)])
    print(f"{out}: {len(filled)} cells filled, {len(blocked)} left blank for a corporate action, {len(jumps)} jumps to review")


def write(rows, filled, blocked, jumps, out):
    wb = openpyxl.Workbook(write_only=True)
    y, bold = PatternFill("solid", fgColor="FFF2CC"), Font(bold=True)
    ws = wb.create_sheet("Price")
    for i, r in enumerate(rows):
        line = []
        for j, v in enumerate(r):
            v = None if v == "" else v
            if (i, j) in filled or (i == 9 and isinstance(v, dt.datetime)):
                c = WriteOnlyCell(ws, value=v)
                if (i, j) in filled:
                    c.fill = y
                else:
                    c.number_format = "dd-mmm-yyyy"
                line.append(c)
            else:
                line.append(v)
        ws.append(line)

    def head(s, cols):
        out_ = []
        for t in cols:
            c = WriteOnlyCell(s, value=t)
            c.font = bold
            out_.append(c)
        s.append(out_)

    def dc(s, d):
        c = WriteOnlyCell(s, value=d)
        c.number_format = "dd-mmm-yyyy"
        return c
    nb = wb.create_sheet("Not filled - corp action")
    head(nb, ["Stock", "ISIN", "Last close date", "Last close", "First day left blank", "Last day left blank", "Days left blank", "Why"])
    by = collections.defaultdict(list)
    for name, isin, d0, p0, d, why in blocked:
        by[(name, isin, d0, p0, why)].append(d)
    for (name, isin, d0, p0, why), ds in sorted(by.items(), key=lambda kv: (kv[0][2], kv[0][0])):
        nb.append([name, isin, dc(nb, d0), p0, dc(nb, min(ds)), dc(nb, max(ds)), len(ds), why])
    rv = wb.create_sheet("Review - price jumps")
    head(rv, ["Stock", "ISIN", "Last close date", "Last close", "Next close date", "Next close", "Next / last", "Days filled between"])
    for name, isin, d0, p0, d1, p1, ratio, n in sorted(jumps, key=lambda x: (x[2], x[0])):
        rv.append([name, isin, dc(rv, d0), p0, dc(rv, d1), p1, ratio, n])
    nt = wb.create_sheet("Notes")
    for t in (__doc__.strip().split("\n\n")[1:3]):
        nt.append([" ".join(t.split())])
    wb.save(out)


if __name__ == "__main__":
    fill(sys.argv[1], sys.argv[2])
