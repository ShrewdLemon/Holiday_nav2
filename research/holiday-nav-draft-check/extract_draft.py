import openpyxl, sys, pickle, time, datetime as dt, collections
src, dst = sys.argv[1], sys.argv[2]
FUNDS = {"HDFC Flexi Cap Fund(G)": "INF179K01608", "WOC Flexi Cap Fund-Reg(G)": "INF03VN01506"}
t = time.time()
wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
def D(v):
    return v.date() if isinstance(v, dt.datetime) else v
out = {}
# Price / Dividend: row 10 dates from col F, rows 12+ name, ISIN, values
for sheet in ("Price", "Dividend"):
    ws = wb[sheet]; dates = None; data = {}; names = {}
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if i == 10:
            dates = [D(v) for v in row]
        elif i >= 12 and row[1]:
            isin = str(row[1]).strip(); names[isin] = row[0]
            s = data.setdefault(isin, {})
            for j in range(5, len(row)):
                v = row[j]
                if isinstance(v, (int, float)) and not isinstance(v, bool) and dates[j]:
                    s[dates[j]] = s.get(dates[j], 0.0) + float(v) if sheet == "Dividend" else float(v)
    out[sheet] = {k: v for k, v in data.items() if v}; out[sheet + "_names"] = names
    print(sheet, len(out[sheet]), "ISINs,", sum(len(v) for v in out[sheet].values()), "values", round(time.time()-t), "s", flush=True)
# Flows / NAVs: row 2 fund names, rows 3+ date in col A
for sheet in ("Flows", "NAVs"):
    ws = wb[sheet]; names = None; data = collections.defaultdict(dict); alldays = collections.defaultdict(dict)
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if i == 2:
            names = list(row)
        elif i >= 3 and isinstance(row[0], dt.datetime):
            d = row[0].date()
            for j, nm in enumerate(names):
                if j and nm in FUNDS and isinstance(row[j], (int, float)):
                    data[FUNDS[nm]][d] = float(row[j])
            if sheet == "NAVs":
                for j in range(1, len(row)):
                    if isinstance(row[j], (int, float)):
                        alldays[j][d] = float(row[j])
    out[sheet] = dict(data)
    if sheet == "NAVs":
        moved = collections.Counter()
        for j, s in alldays.items():
            prev = None
            for d in sorted(s):
                if prev is not None and s[d] != prev: moved[d] += 1
                prev = s[d]
        out["nav_days"] = sorted(d for d, n in moved.items() if n)
    print(sheet, {k: (min(v), max(v), len(v)) for k, v in data.items()}, round(time.time()-t), "s", flush=True)
# Expense Ratio: row 2 names, row 3 ISINs, rows 4+ month end
ws = wb["Expense Ratio"]; exp, exp_name = {}, {}
for i, row in enumerate(ws.iter_rows(values_only=True), 1):
    if i == 2: names = list(row)
    elif i == 3: isins = list(row)
    elif i >= 4 and isinstance(row[0], dt.datetime):
        ym = (row[0].year, row[0].month)
        for j in range(1, len(row)):
            if isinstance(row[j], (int, float)):
                if j < len(isins) and isins[j]: exp.setdefault(str(isins[j]).strip(), {})[ym] = float(row[j])
                if j < len(names) and names[j]: exp_name.setdefault(names[j], {})[ym] = float(row[j])
out["expense"], out["expense_by_name"] = exp, exp_name
for nm, isin in FUNDS.items():
    print("expense", nm, sorted(exp.get(isin, {}).items())[-3:], sorted(exp_name.get(nm, {}).items())[-3:])
# Summary working-day list (col C from row 11) and Saved NAVs
ws = wb["Summary"]; wd = []
for i, row in enumerate(ws.iter_rows(min_row=9, max_row=954, max_col=6, values_only=True), 9):
    if i < 13: print("Summary r", i, row)
    if i >= 11 and isinstance(row[2], dt.datetime): wd.append(row[2].date())
out["summary_days"] = wd
ws = wb["Saved NAVs"]; saved = []
for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
    if row[0]: saved.append((row[0], D(row[1]), D(row[2]), row[3], row[4], row[6] if len(row) > 6 else None))
out["saved"] = saved
print("summary days", len(wd), wd[:2], wd[-2:], "saved rows", len(saved), round(time.time()-t), "s")
pickle.dump(out, open(dst, "wb"))
