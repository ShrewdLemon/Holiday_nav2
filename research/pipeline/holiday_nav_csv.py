"""The Holiday NAV workbooks as CSV: one file per sheet, plus one daily file.

Asked for, Oct-2026: the output in CSV from now on. A CSV holds values, not
formulas, so this reads the values the workbook was last recalculated to
(holiday_nav_working_xlsx.py + the LibreOffice recalc) -- run it on a
recalculated workbook, never on a fresh build, whose formula cells carry no
values yet and would come out blank. The .xlsx stays the working model; the
CSVs are what it says.

  <out>/<fund>/<sheet>.csv     every sheet, as laid out (Working FY.. are wide:
                               one 18-column block per day)
  <out>/<fund> - daily.csv     one row per day from the engine (holiday_nav.run):
                               date, actual NAV, holiday NAV, net assets,
                               units, flow, expense, dividends, cash
  <out>/<fund>.zip             the per-sheet CSVs zipped, to send as one file

Dates are written yyyy-mm-dd; numbers at full precision.

Run:  python pipeline/holiday_nav_csv.py "Holiday_NAV_HDFC Flexi_Mar23-Jul26.xlsx" ...
"""
import argparse
import csv
import datetime as dt
import os
import sys
import zipfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import holiday_nav as h                                    # noqa: E402

OUT = os.path.join(h.DATA, "csv")


def cell(v):
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time(0) else v.isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    return "" if v is None else v


def export(xlsx, out=OUT):
    """Write every sheet of `xlsx` to <out>/<fund>/<sheet>.csv and zip them."""
    name = os.path.splitext(os.path.basename(xlsx))[0].replace("Holiday_NAV_", "")
    folder = os.path.join(out, name)
    os.makedirs(folder, exist_ok=True)
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    written = []
    for ws in wb.worksheets:
        path = os.path.join(folder, f"{ws.title}.csv")
        with open(path, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            for row in ws.iter_rows(values_only=True):
                row = [cell(v) for v in row]
                while row and row[-1] == "":
                    row.pop()
                w.writerow(row)
        written.append(path)
    zpath = os.path.join(out, f"{name}.zip")
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
        for p in written:
            z.write(p, os.path.join(name, os.path.basename(p)))
    return folder, zpath


def daily(fund, day0, end, out=OUT, prices="hnav", merged_from_day0=False, merger_effective=False,
          file_prices=False, manager_method=False, name=None):
    """One row per day straight from the engine -- the same run the workbook
    is checked against day by day (so the same merged_from_day0 as it)."""
    inp, _ = h.load_inputs(fund, day0, prices=prices, merged_from_day0=merged_from_day0,
                           merger_effective=merger_effective, file_prices=file_prices,
                           manager_method=manager_method)
    rows, _ = h.run(inp, end=end)
    name = name or fund.split("(")[0].replace(" Cap Fund-Reg", "").replace(" Cap Fund", "").strip()
    path = os.path.join(out, f"{name}_{day0:%b%y}-{end:%b%y} - daily.csv")
    os.makedirs(out, exist_ok=True)
    write_daily(rows, path)
    return path


DAILY_COLS = [("date", "Date"), ("actual_nav", "Actual NAV"), ("holiday_nav", "Holiday NAV"),
              ("holiday_aum_cr", "Holiday net assets (Cr)"), ("units_cr", "Units (crore)"),
              ("flow_cr", "Net flow (Cr)"), ("expense_cr", "Expense (Cr)"),
              ("dividends_cr", "Dividends (Cr)"), ("cash_cr", "Cash (Cr)")]


def write_daily(rows, path):
    """holiday_nav.run's rows as the daily CSV: one row a day, day 0 first
    (also holiday_nav_batch.py's, so every fund's file reads the same)."""
    nav0 = rows[0]
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow([t for _, t in DAILY_COLS] + ["Actual NAV growth", "Holiday NAV growth",
                                                 "Manager's edge (pts)"])
        for r in rows:
            a = r["actual_nav"] / nav0["actual_nav"] - 1
            b = r["holiday_nav"] / nav0["holiday_nav"] - 1
            w.writerow([cell(r[k]) for k, _ in DAILY_COLS] + [a, b, (a - b) * 100])


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("xlsx", nargs="+")
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args(argv)
    for x in a.xlsx:
        folder, z = export(x, a.out)
        print(f"{x} -> {os.path.relpath(folder)}/ and {os.path.relpath(z)}", file=sys.stderr)


if __name__ == "__main__":
    main()
