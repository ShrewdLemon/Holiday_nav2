"""The Holiday NAV workbook's own inputs, taken out of the workbook once.

The manager's workbook (Holiday_NAV_<fund>.xlsx, 146 MB, on the
holiday-nav-workbook Release) carries three things nobody else has sent us:

  * Price      -- Morningstar's "All stocks" daily closes, one row per
                  (security, exchange), one column per calendar day. 750 MB of
                  sheet XML once unzipped, which is why it is read here by
                  streaming the XML rather than through openpyxl: openpyxl's
                  read-only mode still builds a cell object for each of the
                  ~22M cells and takes the better part of an hour.
  * Flows/NAVs -- the daily net flow and NAV of the fund the Excel side runs.
  * IT summary -- the IT team's run (HDFC Flexi Cap), pasted as values. Its
                  daily cashflow and AUM are the only daily flow series we have
                  for that fund, and its holiday NAV is the reference the engine
                  is checked against (tests/test_holiday_nav.py).

Everything else the engine needs (holdings, dividends, expense ratios, the
day-0 rules) already arrives as its own small workbook in datadump/holiday-nav/
and is read there directly by holiday_nav.py.

Output, next to those workbooks:

  prices.csv.gz      isin,date,close -- ONE exchange per ISIN (NSE, else BSE,
                     else the first row the export gives). The export lists most
                     Indian names twice; MATCH in the workbook took whichever row
                     came first, which is not always the same exchange from one
                     name to the next.
  fund-series.csv    fund,date,nav,aum,flow[,reference_holiday_nav]

Run:  python pipeline/holiday_nav_extract.py datadump/Holiday_NAV_HDFC\\ Flexi.xlsx
"""
import argparse
import csv
import datetime as dt
import gzip
import os
import re
import sys
import zipfile

try:                                   # ~4x faster on the Price sheet; optional
    from lxml.etree import iterparse
except ImportError:                    # pragma: no cover - stdlib fallback
    from xml.etree.ElementTree import iterparse

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(os.path.dirname(HERE), "datadump", "holiday-nav")

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

# Excel's day 0. 1900-based workbooks count 1900-02-29, which never existed, so
# the epoch that makes every date after Feb-1900 come out right is 1899-12-30.
EXCEL_EPOCH = dt.date(1899, 12, 30)

# Which exchange's close to keep when the export lists a name more than once.
EXCHANGE_RANK = {
    "National Stock Exchange Of India": 0,
    "BSE LTD": 1,
}


def excel_date(serial):
    return EXCEL_EPOCH + dt.timedelta(days=int(float(serial)))


def col_index(ref):
    """'AB12' -> 27 (0-based column)."""
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


def _sheet_part(zf, sheet_name):
    """The zip member that holds `sheet_name` -- via workbook.xml and its rels,
    because sheetN.xml numbering follows creation order, not tab order."""
    wb = zf.read("xl/workbook.xml").decode("utf8")
    rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf8")
    rid = None
    for m in re.finditer(r"<sheet\b[^>]*>", wb):
        tag = m.group(0)
        name = re.search(r'name="([^"]*)"', tag).group(1)
        if name.strip() == sheet_name.strip():
            rid = re.search(r'r:id="([^"]*)"', tag).group(1)
            break
    if rid is None:
        raise KeyError(f"no sheet named {sheet_name!r}")
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        tag = m.group(0)
        if f'Id="{rid}"' in tag:
            target = re.search(r'Target="([^"]*)"', tag).group(1)
            return target.lstrip("/") if target.startswith("/xl/") else "xl/" + target
    raise KeyError(f"sheet {sheet_name!r} has no part")


def _shared_strings(zf):
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    out = []
    with zf.open("xl/sharedStrings.xml") as fh:
        for _, el in iterparse(fh, events=("end",)):
            if el.tag == NS + "si":
                # rich text splits one string over several <t>; join them all
                out.append("".join(t.text or "" for t in el.iter(NS + "t")))
                el.clear()
    return out


def iter_sheet(path, sheet_name):
    """Yield (row_number, {col_index: value}) for every non-empty row.

    Values are the CACHED results Excel saved, never formulas: a number as
    float, a shared or inline string as str. Rows are cleared as they are read
    so memory stays flat however wide the sheet is.
    """
    with zipfile.ZipFile(path) as zf:
        strings = _shared_strings(zf)
        with zf.open(_sheet_part(zf, sheet_name)) as fh:
            for _, el in iterparse(fh, events=("end",)):
                if el.tag != NS + "row":
                    continue
                cells = {}
                for c in el.iter(NS + "c"):
                    t = c.get("t")
                    v = c.find(NS + "v")
                    if t == "inlineStr":
                        is_ = c.find(NS + "is")
                        val = "".join(x.text or "" for x in is_.iter(NS + "t")) if is_ is not None else None
                    elif v is None or v.text is None:
                        continue
                    elif t == "s":
                        val = strings[int(v.text)]
                    elif t in ("str", "e"):
                        val = v.text            # formula string / error like #N/A
                    elif t == "b":
                        val = v.text == "1"
                    else:
                        val = float(v.text)
                    cells[col_index(c.get("r"))] = val
                yield int(el.get("r")), cells
                el.clear()


def _is_number(v):
    return isinstance(v, float)


# --------------------------------------------------------------------------
# Price: Morningstar export, one row per (security, exchange)
# --------------------------------------------------------------------------

LABEL_DATE = re.compile(r"(\d{2})/(\d{2})/(\d{4})")


def extract_prices(path, sheet="Price", report=None):
    """{isin: {date: close}}, one exchange per ISIN.

    The header is found, not assumed: the row whose cells read 'ISIN' and
    'Exchange' names those columns and labels every price column 'Daily
    Closing Price dd/mm/yyyy'; the row under it carries a date serial per
    column. Below that, a row whose ISIN cell is empty is a group label
    ('Unclassified') and is skipped.

    A column is used ONLY when its label and its serial name the same day.
    The sheet is two exports laid side by side: 1-Jan-2023 to 9-Aug-2026, then
    a second block labelled 10-Aug-2023 to 5-Feb-2026 whose rows are not the
    first block's names (HDFC Bank's row reads Rs 7,353 there against Rs 735
    in the first). The serial row was filled +1 a column straight across both,
    so the second block is dated 2026-08-10 to 2029-02-05 -- 911 columns of
    plausible-looking closes in the future. Excel's MATCH found the first block
    first and never noticed; reading by serial alone does not have that luck.
    """
    isin_col = exch_col = None
    labels = {}
    dates = {}
    best = {}                                   # isin -> (rank, {date: close})
    for rno, cells in iter_sheet(path, sheet):
        if isin_col is None:
            for ci, v in cells.items():
                if v == "ISIN":
                    isin_col = ci
                elif v == "Exchange":
                    exch_col = ci
                elif isinstance(v, str) and LABEL_DATE.search(v):
                    dd, mm, yyyy = LABEL_DATE.search(v).groups()
                    labels[ci] = dt.date(int(yyyy), int(mm), int(dd))
            continue
        if not dates:
            serials = {ci: excel_date(v) for ci, v in cells.items()
                       if _is_number(v) and ci > isin_col}
            dates = {ci: d for ci, d in serials.items() if labels.get(ci) == d}
            if report is not None:
                report["price_columns"] = len(serials)
                report["price_columns_dropped"] = len(serials) - len(dates)
            continue
        isin = cells.get(isin_col)
        if not isinstance(isin, str) or not isin.strip():
            continue
        isin = isin.strip()
        rank = EXCHANGE_RANK.get(cells.get(exch_col), 9)
        if isin in best and best[isin][0] <= rank:
            continue
        series = {dates[ci]: v for ci, v in cells.items()
                  if ci in dates and _is_number(v) and v > 0}
        if series:
            best[isin] = (rank, series)
    return {isin: s for isin, (_, s) in best.items()}


def write_prices(prices, out_path):
    n = 0
    with gzip.open(out_path, "wt", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["isin", "date", "close"])
        for isin in sorted(prices):
            for d in sorted(prices[isin]):
                w.writerow([isin, d.isoformat(), repr(prices[isin][d])])
                n += 1
    return n


# --------------------------------------------------------------------------
# Daily NAV / AUM / flow series
# --------------------------------------------------------------------------

def _date_keyed_columns(path, sheet):
    """For a sheet laid out Date | fund | fund ... : {fund: {date: value}}."""
    names = None
    out = {}
    for _, cells in iter_sheet(path, sheet):
        if names is None:
            if cells.get(0) == "Date":
                names = {ci: v for ci, v in cells.items() if ci > 0 and isinstance(v, str)}
            continue
        d = cells.get(0)
        if not _is_number(d):
            continue
        d = excel_date(d)
        for ci, name in names.items():
            v = cells.get(ci)
            if _is_number(v):
                out.setdefault(name, {})[d] = v
    return out


def extract_excel_side_series(path):
    """Rows for every fund the Flows sheet carries, NAV from the NAVs sheet.

    The Flows sheet gives no AUM; the engine takes the opening AUM from the
    holdings file when a series has none.
    """
    flows = _date_keyed_columns(path, "Flows")
    navs = _date_keyed_columns(path, "NAVs")
    rows = []
    for fund, by_day in flows.items():
        nav = navs.get(fund, {})
        for d in sorted(set(by_day) | set(nav)):
            rows.append({"fund": fund, "date": d, "nav": nav.get(d),
                         "aum": None, "flow": by_day.get(d)})
    return rows


def extract_it_series(path, fund, sheet="IT summary"):
    """The IT run's daily series: actual NAV, actual AUM, cashflow, and its own
    holiday NAV kept as the reference the engine is tested against.

    Columns are found by header text. 'date' there is a real date cell on most
    rows; IT summary row 2 is the day-0 row with cashflow 0.
    """
    hdr = None
    rows = []
    for _, cells in iter_sheet(path, sheet):
        if hdr is None:
            hdr = {v: ci for ci, v in cells.items() if isinstance(v, str)}
            continue
        d = cells.get(hdr["date"])
        if not _is_number(d):
            continue
        rows.append({
            "fund": fund,
            "date": excel_date(d),
            "nav": cells.get(hdr["Actual NAV"]),
            "aum": cells.get(hdr["Actual AUM"]),
            "flow": cells.get(hdr["cashflow"]),
            "reference_holiday_nav": cells.get(hdr["holiday_nav"]) or None,
        })
    return rows


def write_series(rows, out_path):
    cols = ["fund", "date", "nav", "aum", "flow", "reference_holiday_nav"]
    with open(out_path, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=cols)
        w.writeheader()
        for r in sorted(rows, key=lambda r: (r["fund"], r["date"])):
            w.writerow({k: (r.get(k).isoformat() if k == "date" else
                            ("" if r.get(k) is None else r.get(k))) for k in cols})


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("workbook", help="the manager's Holiday_NAV_<fund>.xlsx")
    ap.add_argument("--it-fund", default="HDFC Flexi Cap Fund(G)",
                    help="the fund the IT summary sheet is a run of (it carries no name)")
    ap.add_argument("--out", default=OUT_DIR)
    a = ap.parse_args(argv)

    os.makedirs(a.out, exist_ok=True)
    rows = extract_excel_side_series(a.workbook) + extract_it_series(a.workbook, a.it_fund)
    write_series(rows, os.path.join(a.out, "fund-series.csv"))
    print(f"fund-series.csv: {len(rows)} rows, funds: "
          f"{sorted({r['fund'] for r in rows})}", file=sys.stderr)

    report = {}
    prices = extract_prices(a.workbook, report=report)
    n = write_prices(prices, os.path.join(a.out, "prices.csv.gz"))
    print(f"prices.csv.gz: {len(prices)} ISINs, {n} closes "
          f"({report['price_columns_dropped']} of {report['price_columns']} columns "
          f"dropped: label and date row disagree)", file=sys.stderr)


if __name__ == "__main__":
    main()
