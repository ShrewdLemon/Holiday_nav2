"""Fill the overseas rows of "Holiday NAV Prices.xlsx" with the last close.

Asked for, Oct-2026: wherever an international share (any row whose exchange
is not NSE or BSE -- NasdaqGS, NYSE, Tokyo, ...) has a blank -- a weekend, a
holiday at home, a day the export skipped -- put the latest previous close
in it, and hand the file back as Excel.

The file is 530 MB of sheet XML, so it is rewritten as text, row by row,
never loaded: every other row, the header, styles, frozen panes and the
other parts of the zip go through byte for byte. In an overseas row a blank
is a shared-string cell holding '' (<c r="J5000" t="s"><v>3</v></c>) or no
cell at all; each date column from the row's first close on becomes the last
close before it, written exactly as it was stored. Two limits:

  * nothing before the row's first close (not yet listed / no data): left
    blank -- there is no "previous" price to carry;
  * after the row's LAST close, at most MAX_CARRY_DAYS calendar days are
    filled. That covers the weekend and holidays at the end of the file;
    a share that stopped trading (delisted, merged) keeps its blanks rather
    than a price carried for months.

This changes no holiday NAV: the engine already uses the last close on or
before each day (PriceBook.asof) for a day with no close. It makes the
sheet show what the calculation uses.

Run:  python pipeline/holiday_nav_fill_overseas.py "Holiday NAV Prices.xlsx" out.xlsx
"""
import argparse
import os
import re
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from holiday_nav_extract import _shared_strings, col_index, excel_date   # noqa: E402

INDIAN = {"NSE", "BSE"}
MAX_CARRY_DAYS = 7
SHEET = "xl/worksheets/sheet1.xml"

ROW = re.compile(rb"<row [^>]*>.*?</row>|<row [^>]*/>", re.S)
CELL = re.compile(rb'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
VAL = re.compile(rb"<v>(.*?)</v>", re.S)


def col_letter(i):
    """0-based column index -> 'A'."""
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def fill_row(row, strings, date_cols, stats):
    """The row's XML with its blanks filled, or the row unchanged if it is
    not an overseas share."""
    cells = list(CELL.finditer(row))
    by_col = {}
    for m in cells:
        by_col[col_index(m.group(1).decode())] = m
    exch = by_col.get(2)
    if exch is None or b't="s"' not in exch.group(3):
        return row
    v = VAL.search(exch.group(4) or b"")
    exchange = strings[int(v.group(1))].strip() if v else ""
    if not exchange or exchange in INDIAN:
        return row
    rno = cells[0].group(2) if cells else b""

    def number(m):
        if m is None or b't="' in m.group(3):
            return None                       # a string cell: '' (blank) or text
        v = VAL.search(m.group(4) or b"")
        return v.group(1) if v else None

    closes = [(ci, number(by_col.get(ci))) for ci in date_cols]
    real = [ci for ci, x in closes if x is not None]
    if not real:
        return row
    first, last = real[0], real[-1]
    last_day = date_cols[last]
    out_cells = {}
    prev = None
    filled = 0
    for ci, x in closes:
        if x is not None:
            prev = x
            continue
        if ci < first or (date_cols[ci] - last_day).days > MAX_CARRY_DAYS:
            continue
        out_cells[ci] = prev
        filled += 1
    if not filled:
        return row
    stats["rows"] += 1
    stats["cells"] += filled
    stats.setdefault("by_exchange", {}).setdefault(exchange, 0)
    stats["by_exchange"][exchange] += 1

    # rebuild the cell list in column order: untouched cells as they were,
    # filled ones as plain numbers carrying the blank cell's style if it had one
    parts = []
    head = row[:row.index(b">") + 1]
    order = sorted(set(by_col) | set(out_cells))
    for ci in order:
        if ci in out_cells:
            m = by_col.get(ci)
            style = re.search(rb'\ss="\d+"', m.group(3)) if m is not None else None
            parts.append(b'<c r="' + col_letter(ci).encode() + rno + b'"'
                         + (style.group(0) if style else b"") + b"><v>" + out_cells[ci] + b"</v></c>")
        else:
            parts.append(by_col[ci].group(0))
    return head + b"".join(parts) + b"</row>"


def date_columns(src):
    """{column index: date} from the row of Excel serials (row 10)."""
    with zipfile.ZipFile(src) as z, z.open(SHEET) as fh:
        buf = b""
        while True:
            chunk = fh.read(1 << 20)
            if not chunk:
                break
            buf += chunk
            m = re.search(rb'<row r="10"[^>]*>.*?</row>', buf, re.S)
            if m:
                out = {}
                for c in CELL.finditer(m.group(0)):
                    v = VAL.search(c.group(4) or b"")
                    if v and b't="' not in c.group(3):
                        out[col_index(c.group(1).decode())] = excel_date(float(v.group(1)))
                return dict(sorted(out.items()))
    raise ValueError("no row 10 of date serials")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("src")
    ap.add_argument("out")
    a = ap.parse_args(argv)
    with zipfile.ZipFile(a.src) as z:
        strings = _shared_strings(z)
    dates = date_columns(a.src)
    stats = {"rows": 0, "cells": 0}
    with zipfile.ZipFile(a.src) as zin, zipfile.ZipFile(a.out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename != SHEET:
                zout.writestr(item, zin.read(item.filename))
                continue
            with zin.open(item) as fin, zout.open(SHEET, "w", force_zip64=True) as fout:
                buf = b""
                while True:
                    chunk = fin.read(1 << 22)
                    buf += chunk
                    pos = 0
                    for m in ROW.finditer(buf):
                        fout.write(buf[pos:m.start()])
                        fout.write(fill_row(m.group(0), strings, dates, stats))
                        pos = m.end()
                    buf = buf[pos:]
                    if not chunk:
                        fout.write(buf)
                        break
    print(f"filled {stats['cells']:,} blank cells in {stats['rows']} overseas rows "
          f"{stats.get('by_exchange')} -> {a.out}", file=sys.stderr)


if __name__ == "__main__":
    main()
