"""Holiday NAV for every fund in the manager's portfolio selection, the manager's way.

Asked for, Oct-2026: the holiday NAV of the funds in "Portfolio_Selection_
Holiday NAV.xlsx" (Drive folder "holiday nav of 14 funds"), each over three
periods -- three years from its Sept-2023 portfolio, two from Sept-2024, one
from Sept-2025, all to 30-Sep-2026 -- "keeping the logic and the process the
same as the manager's", and only the Summary sheet, as CSV; then (Oct-2026)
the three-year run day by day, in the daily CSV of the earlier runs. Since
late Oct-2026 the periods are 2023-2026 from the Sept-2023 portfolio, then
2023-2024, 2024-2025 and 2025-2026, each from the portfolio of its own start
and each to the next 30 September (periods_of has why).

The calculation is holiday_nav.run with manager_method on, the run that
reproduces the manager's own Parag Parikh workbook to 0.01 bp: prices exactly
as in "Holiday NAV Prices.xlsx"; dividends as declared in "Holiday NAV
Dividend.xlsx", paid on the price file's shares and only when the ex-date is a
NAV day; a merger swaps the shares at the ratio announced on the day it took
effect; a demerged company is credited on its listing day at the ratio
announced; a company with no price yet counts for nothing; a flow on a day the
market was shut is dropped. What is new here is only where the inputs come
from, since the manager's files cover hundreds of funds rather than one:

  portfolios   the three sheets of "Portfolios Hn Nov.xlsx" (Nov'23 /
               Nov'24 / Nov'25; until Dec-2026 the September ones of
               "Portfolio_Selection_Holiday NAV.xlsx"), one row per holding,
               the same columns as "portfolio hn.xlsx" plus the fund's ISIN;
               and the funds of "portfolio_remaining_1.xlsx" merged in
               (merge_portfolios)
  NAV, flows   "Equity_NAV_AUM_Netflow.xlsx": one column per fund (regular
               plan, by its ISIN), one row per day from 1-Aug-2023: the NAV
               sheet and the AUM Netflow sheet (net flow, Rs crore). Since
               Oct-2026 the flow is the manager's own, from the Flows sheet of
               his Kotak Flexi workbook, wherever his column is this file's
               series (MANAGER_FLOWS, manager_flows_of); this file is the
               fallback and the yardstick. For
               Parag Parikh its NAV is AMFI's to the paisa and its flow is the
               manager's Working-sheet flow on 627 of 712 common days; the
               other 85 are days the manager's sheet had odd entries (-2,508
               Cr on 13-Jun-2025 where this file has 0), and this file wins
               (the manager, Oct-2026: "I will provide the flows").
               A fund that file lacks takes its NAV and flows from a file
               of its own (SERIES_EXTRA, extract_series_extra).
  mergers,     "merger demerger final.xlsx": old ISIN, new ISIN, effective
  demergers    date, new shares per old (the manager's own list). For a
               demerger the date that matters is when the parent goes ex --
               the sheet's "effective date" is the scheme's appointed date,
               often weeks or months earlier (Tata Motors: 1-Oct-2025 in the
               sheet, ex 14-Oct-2025) -- so NSE's ex-date is used where NSE has
               one (demerger-ex-dates.csv, from NSE's corporate-actions API).
  expense      the ACE MF export "expense_ratio333.xlsx" (Aug-2023 to Sep-2026),
  ratio        by the fund's ISIN (batch/expense-ratio.csv, extract_expense);
               a month missing carries the one before forward, as the manager
               does. Before Oct-2026: "Expense Ratio 1.xlsx", to Jun-2026.
               A fund that file does not have takes AMFI's TER filings
               (EXPENSE_AMFI) instead.
  market days  the NSE bhavcopy calendar (market-days.csv): a NAV published on
               a day the market was shut is not a run day.

Which corporate actions a run applies (corporate_actions):
  * a merger of a company held on day 0, on the sheet's effective date -- or
    on day 1 if that date has passed but the day-0 portfolio still holds the
    old company (Piramal Enterprises, 16-Sep-2025, in a 30-Sep-2025
    portfolio): the old line is 0 from then, the new company's shares come in
    at the ratio, and count for nothing until the new company has a price --
    except Piramal Finance (holiday_nav.STANDIN_MERGERS), valued at Piramal
    Enterprises' last close until it lists and given none of the day's
    money until then, when received; a Sept-2025 portfolio's own Piramal
    Finance line has no day-0 price and is left out (inputs_for);
  * a demerger of a company held on day 0 whose parent goes ex AFTER day 0.
    One that went ex before is in the day-0 portfolio already: the fund holds
    the new company as a line of its own (or sold it), and crediting it again
    would count it twice -- Bajaj Electricals went ex for Bajel Projects on
    14-Sep-2023, and 16 funds' Sept-2023 portfolios hold both. The new shares
    are credited on the new company's listing day (its first close in the
    price file); a company that has not listed by the last day is never
    credited, so the value that left the parent's price is lost -- the
    manager's rule, "until the company gets listed do not use any price". A
    new company that was listed already (Kesoram's cement arm, paid in
    UltraTech shares) is credited on the parent's ex-date.

A day-0 line with no close on or before day 0 (a demerged company or an IPO
that lists after the month end) has no price, so the day-0 rules leave it out
and spread its value over the rest (holiday_nav.Inputs.
strike_unlisted_at_first_close).

Run:
  python pipeline/holiday_nav_batch.py extract <portfolio_selection.xlsx> <Equity_NAV_AUM_Netflow.xlsx> \\
         <merger demerger final.xlsx> <nse-actions.json (fetched if missing)> <Holiday NAV Prices.xlsx>
  python pipeline/holiday_nav_batch.py run [--funds "name or ISIN" ...] [--jobs 8]
"""
import argparse
import bisect
import collections
import csv
import dataclasses
import datetime as dt
import glob
import gzip
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import holiday_nav as h                                    # noqa: E402
import holiday_nav_csv as hcsv                             # noqa: E402

BATCH = os.path.join(h.DATA, "batch")
# Every file here is opened with encoding="utf-8", never the platform's
# default: on Windows that is cp1252, and portfolios-nov.csv.gz written there
# (Dec-2026) carried cp1252 bytes in four overseas names that broke every
# Linux reader, the nightly's included (tests/test_holiday_nav_encoding.py).
PORTFOLIOS = os.path.join(BATCH, "portfolios-nov.csv.gz")
SERIES = os.path.join(BATCH, "fund-nav-flows.csv.gz")
# NAVs and flows for funds the portfolios hold and "Equity_NAV_AUM_Netflow.
# xlsx" does not have, from a file of their own (extract_series_extra; first
# "NAV and Net flow - 9 funds.xlsx", Oct-2026: Motilal Oswal Midcap, Multi
# Cap, Large Cap and Business Cycle, ICICI Pru India Opportunities,
# Manufacturing and Healthcare, HSBC Small Cap -- never run before, "not in
# the NAV / flows file" -- and Bandhan Business Cycle). Kept apart from SERIES
# because an upload of the main file rewrites SERIES whole; a fund here takes
# its series from here, whatever SERIES has for it (load_book).
SERIES_EXTRA = os.path.join(BATCH, "fund-nav-flows-extra.csv.gz")
MERGERS = os.path.join(BATCH, "merger-demerger.csv")
EX_DATES = os.path.join(BATCH, "demerger-ex-dates.csv")
MARKET_DAYS = os.path.join(BATCH, "market-days.csv")
# "Holiday NAV Prices.xlsx" with, for each ISIN, the exchange row that has the
# most closes (prices_best); gitignored, 27 MB, rebuilt by `extract`
PRICES = os.path.join(BATCH, "prices-best.csv.gz")
# ...and the same, cut down to what some run can ask for (trim_prices): the
# ISINs the Sept portfolios hold, the companies the merger sheet hands them,
# every listed line of a partly paid share's company (where the run's own
# swap, taken out Dec-2026, looked for its successor) and the ISIN aliases, from 1-Aug-2023. 6 MB against
# 26, so it IS committed: the Holiday NAV tile's nightly runs on a GitHub
# runner, which has no copy of the Drive file to rebuild the full one from.
# load_book reads this one when it is there; `extract` and the upload ingest
# write both, so the two cannot drift apart.
PRICES_HELD = os.path.join(BATCH, "prices-held.csv.gz")
TRIM_FROM = dt.date(2023, 8, 1)
# the expense ratio the batch runs on (extract_expense): the manager's ACE MF
# export "expense_ratio333.xlsx" (Oct-2026), Aug-2023 to Sep-2026, one column
# a fund. Where both have a month it is "Expense Ratio 1.xlsx" to the last
# digit; it adds Jul-Sep 2026, which that file lacks and the run had filled
# with June's ratio.
EXPENSE = os.path.join(BATCH, "expense-ratio.csv")
EXPENSE_FROM = (2023, 8)
# ...and, for a fund that file does not have, AMFI's own TER filings: the
# regular plan's TER on each month's last day (holiday_nav_live.
# fetch_ter_history, which the nightly runs for any fund the portfolios hold
# and the ACE file lacks). Never for a fund the ACE file has, so the 492 funds
# checked against the manager keep his figures to the last digit.
EXPENSE_AMFI = os.path.join(BATCH, "expense-ratio-amfi.csv")
# the manager's dividends, Rs per share as declared on each ex-date (holiday_nav_
# hnav_inputs.py read "Holiday NAV Dividend.xlsx" into it; the tile's uploads
# refresh it, extract_dividends). The only source of dividends since Oct-2026:
# the nightly no longer pays NSE's (holiday_nav_live).
DIVIDENDS = os.path.join(h.DATA, "dividends-hnav.csv")
# NSE closes (bhavcopy) for companies the merger sheet hands over that are not
# in the price file at all (GSPL Transmission, Shankara Buildpro)
NSE_FILL = os.path.join(BATCH, "prices-nse-fill.csv")
# the manager's own daily flows: the Flows sheet of his Kotak Flexi workbook
# (Holiday_NAV_Kotak flexi.xlsx), one column a fund, 1-Aug-2023 to
# 13-Oct-2026 (extract_manager_flows). Asked for, Oct-2026, so the runs take
# the flow the manager's Working sheets take. It is blank on days the flows
# file has a flow -- 35 of Kotak Flexi's three-year run days, Rs 30.29 Cr on
# 11-May-2026 among them -- and has 2 decimals; a blank is 0, as the sheet's
# INDEX makes it. New money goes in at yesterday's weights, so a flow nudges
# the mix and moves the holiday NAV by a little: 0.0092 of Axis Flexi Cap's
# 25.03 over three years, its sheet blank on 10 of its flow days. 422 of the
# batch's 492 funds take his column; 70 keep the flows file -- 61 whose
# column is another series, 3 TRUSTMF funds in rupees, 6 with no column
# (manager_flows_of). Two Quant funds' columns are blank on about 200 of the
# days the flows file has a flow on: on the flows file their holiday fund
# goes below zero, on his flows it does not.
MANAGER_FLOWS = os.path.join(BATCH, "manager-flows.csv.gz")
FIRST_FLOW_DAY = dt.date(2023, 10, 1)     # the first run day of any period is after this
BHAV = os.path.join(h.DATA, "..", "..", ".nse-bhavcopy-cache")
OUT = os.path.join(h.DATA, "csv", "batch")

# a fund whose regular-growth NAV sits in the flows file under another ISIN:
# Kotak Active Momentum's column is headed with its IDCW plan's ISIN, but its
# NAVs are the growth plan's to the paisa (AMFI 153755 = 153756 every day)
SCHEME_ALIASES = {"INF174KA1XD8": "INF174KA1XE6"}
# a holding the price file carries under another ISIN for the same share:
# ASML's New York listing, Novartis' ADR (one share each), BlackRock's new
# holding company (1 for 1, Oct-2024)
ISIN_ALIASES = {"NL0010273215": "USN070592100", "CH0012005267": "US66987V1098",
                "US09247X1019": "US09290D1019"}
# the name a company a merger hands over goes by, where the merger sheet's is
# not the one to show: it calls Piramal Finance "Piramal Finance Ltd (formerly
# Piramal Capital & Housing Finance Ltd)", the subsidiary's old name, and
# Piramal Enterprises' stake read as going to a housing-finance company
# (asked for, Oct-2026: "change the name of the stock to Piramal Finance").
# The Sept-2025 portfolios list it as "Piramal Finance Ltd."
NEW_COMPANY_NAMES = {"INE202B01038": "Piramal Finance Ltd"}
# the portfolio file says "Domestic Mutual Funds Units"; the day-0 rules split
# that into liquid (held as cash) and other than liquid (spread over the
# rest). A liquid or money-market fund is the first; an ETF, an index fund or
# any other fund the second -- not cash at 4%, which is what an equity ETF
# would otherwise become for want of an exact rule. A gilt fund is liquid too
# (asked for, Oct-2026: "instead of considering gilt fund as other than liquid,
# consider it under liquid fund"): government paper, held as cash like the
# Government Securities and Treasury Bills lines a portfolio holds directly,
# rather than spread over the shares. Only Quant Gilt is held (Quant Multi Cap
# and Quant Small Cap, every portfolio). The match is on the word "gilt" in a
# fund unit's name, so "PNB Gilts Ltd." -- a share, Domestic Equities -- never
# reaches it, and a government-securities fund that does not say "gilt" (Bandhan
# Government Securities, say) would still be other than liquid.
LIQUID = re.compile(r"\b(liquid|overnight|money market|gilt)\b", re.I)

# the portfolio sheets, each with its month end (day 0 is the last NAV day of
# it), and the last day the manager's files run to
# Since Dec-2026 the periods start from the November month ends, as the
# manager's Saved-format workbook ("Holiday_NAV_Working_Saved format.xlsb")
# runs them, from "Portfolios Hn Nov.xlsx" (sheets Nov'23 / Nov'24 / Nov'25);
# before, from the September ones ("Portfolio_Selection_Holiday NAV.xlsx").
SHEETS = {"Nov'23": dt.date(2023, 11, 30), "Nov'24": dt.date(2024, 11, 30), "Nov'25": dt.date(2025, 11, 30)}
END = dt.date(2026, 11, 30)


def _month_end(y, m):
    return dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


@dataclasses.dataclass(frozen=True)
class Period:
    """One holiday-NAV period: day 0 from `sheet`'s portfolio, held to `to`
    (or to the run's end, if that comes first)."""
    key: str                  # "2023-2026": what every table and file calls it
    sheet: str                # the portfolio it starts from
    to: dt.date               # the month end it runs to


def periods_of(sheets):
    """[Period]: the whole span from the first portfolio, then each year from
    its own portfolio.

    Asked for, Oct-2026, in place of three periods that all ran to the end
    (three years from Sept'23, two from Sept'24, one from Sept'25): "2023-2026,
    2023-2024, 2024-2025, 2025-2026". Each year starts from the portfolio of
    its own start, because that is what a holiday NAV is -- the day-0 holdings
    left alone -- and a year judged on a portfolio two years old would measure
    the manager against holdings he had long since changed. The whole span
    keeps the first portfolio throughout, as the three-year period did.

    A year ends on its portfolio's month end a year on, so 2023-2024 is the
    first year of 2023-2026 day for day (same portfolio, day 0 and inputs). A
    Sept'26 portfolio, once added to SHEETS (merge_portfolios files a month
    end only under a sheet SHEETS names), brings its own year, 2026-2027, and
    the whole span grows to 2023-2027; END must then be looked at too, since
    the runs stop there."""
    items = sorted(sheets.items(), key=lambda kv: kv[1])
    years = [Period(f"{me.year}-{me.year + 1}", s, _month_end(me.year + 1, me.month)) for s, me in items]
    if len(years) < 2:
        return years
    first, last = years[0], years[-1]
    whole = Period(f"{first.key[:4]}-{last.to.year}", first.sheet, last.to)
    return [whole] + years


PERIODS = periods_of(SHEETS)
PERIOD = {p.key: p for p in PERIODS}


def cut_of(period, end):
    """The last day a period can run to: its own end, or the run's if earlier."""
    return min(PERIOD[period].to if isinstance(period, str) else period.to, end)

PORT_COLS = ["sheet", "scheme", "scheme_isin", "asset", "kind", "name", "isin", "mcap", "shares", "mv",
             "aum", "weight", "month"]


# --------------------------------------------------------------------------
# extract: the manager's Drive files -> compact inputs (committed)
# --------------------------------------------------------------------------

def extract(psel, flows, md, nse_json):
    """The manager's four files -> the batch's inputs (the module docstring's
    table), each by its own reader below, so that the tile's uploads
    (holiday_nav_site.py ingest) can refresh one input without the others."""
    os.makedirs(BATCH, exist_ok=True)
    extract_portfolios(psel)
    extract_series(flows)
    extract_mergers(md, nse_json)
    extract_market_days()


PORT_HEADS = {"Scheme Name": "scheme", "SD_Scheme ISIN": "scheme_isin", "PD_Instrument Asset": "asset",
              "PD_Instrument Asset type": "kind", "PD_Instrument Name": "name", "PD_Company ISIN no": "isin",
              "PD_Instrument SEBI Mcap Type": "mcap", "PD_No of Shares": "shares", "PD_Market Value": "mv",
              "PD_Scheme AUM": "aum", "PD_Holding (%)": "weight", "PD_Month End": "month",
              "SD_Scheme ISIN Remark": "remark"}


# A holding a portfolio export lists under an ISIN the price file does not
# have is left as the export has it, and so has no price on day 0 and is
# rebased -- the manager's sheet does exactly that: his Portfolio sheet looks
# the day-0 price up by ISIN and marks a "keep" line it cannot price "rebase"
# (Sundaram-Clayton and Bajel Projects in his ICICI Pru Flexi workbook, Rs
# 24.69 Cr spread over the rest at x1.002021). Until Oct-2026 JSW Dulux was
# mapped here from INE133A01029, the ISIN its 10-for-1 split of 22-Oct-2026
# gave it (in "portfolio_remaining_1.xlsx", at ten times the shares), back to
# the INE133A01011 the price file prices; asked to follow the manager's
# method, it is not: Templeton India Value's 2023-2024 holiday growth moves by
# 0.08 pts, the most any period does.


def _sheet_names(path):
    import zipfile
    import xml.etree.ElementTree as ET
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("xl/workbook.xml"))
    return [e.get("name") for e in root.iter() if e.tag.endswith("}sheet")]


def extract_portfolios(psel, keep_others=False):
    """Portfolios Hn Nov.xlsx (one sheet per SHEETS) -> PORTFOLIOS. Until
    Dec-2026 the file was Portfolio_Selection_Holiday NAV.xlsx, its sheets
    the September month ends.

    keep_others (the tile's uploads): a fund PORTFOLIOS has and the file does
    not list at all stays, row for row. The selection never listed the funds a
    file of more funds added (the 16 of portfolio_remaining_1.xlsx), so the
    selection sent again would otherwise drop them -- and pass the upload's
    check, being 98% of the rows -- and they would leave the page unremarked.

    A workbook without those sheets is taken as MORE funds in the same columns
    (merge_portfolios): one sheet, the month in "PD_Month End", the way the
    query export the selection was cut from writes it -- "portfolio_remaining"
    (Oct-2026), the 16 funds the selection had left out, SBI Large & Midcap of
    the model portfolio among them."""
    if not set(SHEETS) <= set(_sheet_names(psel)):
        return merge_portfolios(psel)
    from holiday_nav_extract import iter_sheet
    want = {k: v for k, v in PORT_HEADS.items() if v != "remark"}
    before = []
    if keep_others and os.path.exists(PORTFOLIOS):
        with gzip.open(PORTFOLIOS, "rt", newline="", encoding="utf-8") as fh:
            before = list(csv.DictReader(fh))
    n, listed = 0, set()
    with gzip.open(PORTFOLIOS, "wt", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=PORT_COLS)
        w.writeheader()
        for sheet in SHEETS:
            hdr = None
            for _, cells in iter_sheet(psel, sheet):
                if hdr is None:
                    if any(isinstance(v, str) and v.strip() == "Scheme Name" for v in cells.values()):
                        hdr = {k: want[v.strip()] for k, v in cells.items()
                               if isinstance(v, str) and v.strip() in want}
                    continue
                row = {hdr[k]: v for k, v in cells.items() if k in hdr}
                if not row.get("scheme"):
                    continue
                row["sheet"] = sheet
                for k in ("month",):
                    if isinstance(row.get(k), float):
                        row[k] = int(row[k])
                w.writerow({k: "" if row.get(k) is None else row[k] for k in PORT_COLS})
                listed.add(str(row.get("scheme_isin")))
                n += 1
        kept = [r for r in before if r["scheme_isin"] not in listed]
        w.writerows(kept)
    print(f"portfolios: {n} rows -> {os.path.relpath(PORTFOLIOS)}"
          + (f"; {len(kept)} rows of {len({r['scheme_isin'] for r in kept})} funds it does not list kept" if kept else ""),
          file=sys.stderr)
    return n + len(kept)


def merge_portfolios(path):
    """More funds into PORTFOLIOS: every row of the workbook's first sheet whose
    month end is one of SHEETS' (202309 -> Sept'23, ...), filed under that
    sheet. A fund-month the file has replaces the one PORTFOLIOS had; every
    other fund stays exactly as it was, row for row, so a file of a few funds
    adds them and moves nothing else.

    A row marked "OLD" in "SD_Scheme ISIN Remark" is left out: the export lists
    a fund that changed its ISIN under each ISIN it has had, with the same
    holdings -- Templeton India Value under INF090I01296 (NEW) and under
    XXF090I01296 and XXX090I01296 (OLD), UTI Large Cap under INF789F01976 and
    INF789F01968 -- and the NEW one is the ISIN the NAV file carries. Keeping
    both would run one fund twice under two names for the same holdings."""
    from holiday_nav_extract import iter_sheet
    month_of = {f"{d:%Y%m}": sheet for sheet, d in SHEETS.items()}
    first = _sheet_names(path)[0]
    hdr, new, skipped = None, [], collections.Counter()
    for _, cells in iter_sheet(path, first):
        if hdr is None:
            if any(isinstance(v, str) and v.strip() == "Scheme Name" for v in cells.values()):
                hdr = {k: PORT_HEADS[v.strip()] for k, v in cells.items()
                       if isinstance(v, str) and v.strip() in PORT_HEADS}
            continue
        row = {hdr[k]: v for k, v in cells.items() if k in hdr}
        if not row.get("scheme") or not row.get("scheme_isin"):
            continue
        if str(row.get("remark") or "").strip().upper() == "OLD":
            skipped["an OLD ISIN of a fund listed under its NEW one"] += 1
            continue
        if isinstance(row.get("month"), float):
            row["month"] = int(row["month"])
        sheet = month_of.get(str(row.get("month")))
        if sheet is None:
            skipped["a month end that is not one of the portfolios' (Nov'23/24/25)"] += 1
            continue
        row["sheet"] = sheet
        new.append({k: "" if row.get(k) is None else row[k] for k in PORT_COLS})
    if hdr is None:
        raise ValueError(f"no 'Scheme Name' header on sheet {first!r}")
    replaced = {(r["sheet"], r["scheme_isin"]) for r in new}
    with gzip.open(PORTFOLIOS, "rt", newline="", encoding="utf-8") as fh:
        old = [r for r in csv.DictReader(fh) if (r["sheet"], r["scheme_isin"]) not in replaced]
    with gzip.open(PORTFOLIOS, "wt", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=PORT_COLS)
        w.writeheader()
        w.writerows(old)
        w.writerows(new)
    funds = {r["scheme_isin"] for r in new}
    print(f"portfolios: {len(new)} rows for {len(funds)} funds merged ({len(replaced)} fund-months), "
          f"{sum(skipped.values())} rows left out ({dict(skipped)}) -> {os.path.relpath(PORTFOLIOS)}",
          file=sys.stderr)
    return len(new)


def extract_series_extra(xlsx, out=None):
    """A workbook of NAVs and flows for funds the main file lacks ->
    SERIES_EXTRA, in SERIES' columns: a NAV sheet and a flows sheet ("Net
    flow", or "AUM Netflow" as the main file calls it), each with the fund
    names on row 1, their ISINs on row 2, then one row a day, flows in Rs
    crore. Merged into what SERIES_EXTRA has: a fund in this workbook replaces
    its old rows, the others stay. Returns the funds read."""
    import openpyxl
    out = out or SERIES_EXTRA
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    flow_sheet = next((s for s in ("Net flow", "AUM Netflow") if s in wb.sheetnames), None)
    if "NAV" not in wb.sheetnames or flow_sheet is None:
        raise ValueError(f"{os.path.basename(xlsx)}: want a NAV sheet and a 'Net flow' sheet, has {wb.sheetnames}")
    nav = [r for r in wb["NAV"].iter_rows(values_only=True)]
    fl = [r for r in wb[flow_sheet].iter_rows(values_only=True)]
    names, isins = nav[0], nav[1]
    if [str(x or "").strip() for x in fl[1]] != [str(x or "").strip() for x in isins]:
        raise ValueError(f"{os.path.basename(xlsx)}: the NAV and {flow_sheet} sheets have different funds")

    def day(v):
        return v.date() if isinstance(v, dt.datetime) else v if isinstance(v, dt.date) else None

    flow_by_day = {day(r[0]): r for r in fl[2:] if r and day(r[0])}
    funds, rows = {}, []
    for k in range(1, len(isins)):
        isin = str(isins[k] or "").strip()
        if not isin:
            continue
        funds[isin] = str(names[k]).strip()
        for r in nav[2:]:
            d = day(r[0]) if r else None
            if d is None or d < TRIM_FROM:              # from where the main file starts
                continue
            f = flow_by_day.get(d, ())
            v, x = (r[k] if k < len(r) else None), (f[k] if k < len(f) else None)
            if v is None and x is None:
                continue
            rows.append([f"x{k}", isin, funds[isin], d.isoformat(), "" if v is None else repr(float(v)),
                         "" if x is None else repr(float(x))])
    kept = []
    if os.path.exists(out):
        with gzip.open(out, "rt", newline="", encoding="utf-8") as fh:
            kept = [r for r in csv.reader(fh)][1:]
        kept = [r for r in kept if r[1] not in funds]
    with gzip.open(out, "wt", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["col", "scheme_isin", "scheme", "date", "nav", "flow_cr"])
        w.writerows(kept + rows)
    print(f"NAV and flows of {len(funds)} more funds, {len(rows)} fund-days -> {os.path.relpath(out)}",
          file=sys.stderr)
    return funds


def extract_series(flows):
    """Equity_NAV_AUM_Netflow.xlsx (NAV and AUM Netflow sheets) -> SERIES.
    Both sheets have the same columns (fund name row, ISIN row, then one row
    a day); a column is kept by its position, since two IDBI funds share an
    ISIN with the LIC funds they were merged into."""
    from holiday_nav_extract import excel_date, iter_sheet
    sheets = {}
    for sheet in ("NAV", "AUM Netflow"):
        rows = [cells for _, cells in iter_sheet(flows, sheet)]
        sheets[sheet] = rows
    names, isins = sheets["NAV"][0], sheets["NAV"][1]
    assert sheets["AUM Netflow"][0] == names and sheets["AUM Netflow"][1] == isins
    flow_by_day = {excel_date(c[0]): c for c in sheets["AUM Netflow"][2:]}
    m = 0
    with gzip.open(SERIES, "wt", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["col", "scheme_isin", "scheme", "date", "nav", "flow_cr"])
        for c in sheets["NAV"][2:]:
            d = excel_date(c[0])
            fl = flow_by_day.get(d, {})
            for k in sorted(names):
                if k == 0:
                    continue
                nav, flow = c.get(k), fl.get(k)
                if nav is None and flow is None:
                    continue
                w.writerow([k, isins.get(k), names[k], d.isoformat(), "" if nav is None else repr(nav),
                            "" if flow is None else repr(flow)])
                m += 1
    print(f"NAV and flows: {len(names) - 1} funds, {m} fund-days -> {os.path.relpath(SERIES)}", file=sys.stderr)
    return m


def extract_mergers(md, nse_json=None):
    """merger demerger final.xlsx -> MERGERS, and the demergers' NSE ex-dates
    -> EX_DATES. With nse_json (NSE's corporate-actions API, fetched once by
    `extract` from a desk) the ex-date is the parent's "Demerger" action
    nearest the sheet's effective date. Without it -- the tile's nightly, on a
    GitHub runner, which www.nseindia.com's API refuses -- the ex-dates
    already found are kept, and a demerger new to the sheet takes its ex-date
    from NSE's daily corporate-actions files (holiday_nav_live.ca_rows),
    which the nightly fetches from the archive host that does answer."""
    import openpyxl
    rows = list(openpyxl.load_workbook(md, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))
    with open(MERGERS, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["old_isin", "company", "action", "new_company", "new_isin", "effective", "old_shares",
                    "new_shares", "new_per_old"])
        for r in rows[1:]:
            if not r[0]:
                continue
            ratio = r[10] if isinstance(r[10], (int, float)) else None
            w.writerow([r[0], r[1], str(r[2]).strip(), (r[3] or r[4] or "").strip(), r[6] or "",
                        r[7].date().isoformat() if r[7] else "", r[8] if r[8] is not None else "",
                        r[9] if r[9] is not None else "", "" if ratio is None else repr(float(ratio))])
    print(f"mergers and demergers: {len(rows) - 1} -> {os.path.relpath(MERGERS)}", file=sys.stderr)

    # NSE ex-dates of the demergers: the parent's "Demerger" action nearest
    # the sheet's effective date (an old one -- Allcargo's of Apr-2023 for its
    # Nov-2025 demerger -- is the wrong one)
    eff = collections.defaultdict(list)
    for r in rows[1:]:
        if r[0] and str(r[2]).strip() == "Demerger" and r[7]:
            eff[r[0]].append(r[7].date())
    if nse_json is None:
        return _ex_dates_from_live(eff)
    if not os.path.exists(nse_json):
        fetch_nse_actions(md, nse_json)
    nse = json.load(open(nse_json, encoding="utf-8"))
    with open(EX_DATES, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["parent_isin", "symbol", "effective", "nse_ex_date", "nse_subject"])
        for isin, v in sorted(nse.items()):
            for e in sorted(set(eff.get(isin, []))):
                best = None
                for ex, rec, subj in v["actions"]:
                    if "demerg" not in (subj or "").lower():
                        continue
                    d = _nse_date(ex) or _nse_date(rec)
                    if d and d >= e - dt.timedelta(days=45) and (best is None or abs((d - e).days) < abs((best[0] - e).days)):
                        best = (d, subj.strip())
                w.writerow([isin, v["symbol"] or "", e.isoformat(), best[0].isoformat() if best else "",
                            best[1] if best else ""])
    print(f"NSE demerger ex-dates -> {os.path.relpath(EX_DATES)}", file=sys.stderr)


def _ex_dates_from_live(eff):
    """EX_DATES for the sheet's demergers `eff` ({parent ISIN: [effective]})
    without NSE's API (extract_mergers): a row already found is kept as it
    is; a new one takes the nearest DEMERGER in NSE's daily files on or after
    45 days before the effective date, or is left blank -- and a blank ex-date
    is what corporate_actions() reads as "use the sheet's date"."""
    import holiday_nav_live as live
    old = {}
    if os.path.exists(EX_DATES):
        for r in csv.DictReader(open(EX_DATES, newline="", encoding="utf-8")):
            old[(r["parent_isin"], r["effective"])] = r
    syms = live.read_symbols()
    by_isin = collections.defaultdict(list)
    for r in live.ca_rows():
        hit = syms.get((r["symbol"], r["series"])) or syms.get((r["symbol"], "EQ"))
        if hit and "DEMERG" in r["purpose"]:
            by_isin[hit[0]].append((r["ex"], r["symbol"], r["purpose"]))
    out = []
    for isin, es in sorted(eff.items()):
        for e in sorted(set(es)):
            r = old.get((isin, e.isoformat()))
            if r:
                out.append([r["parent_isin"], r["symbol"], r["effective"], r["nse_ex_date"], r["nse_subject"]])
                continue
            cands = [c for c in by_isin.get(isin, []) if c[0] >= e - dt.timedelta(days=45)]
            best = min(cands, key=lambda c: abs((c[0] - e).days), default=None)
            out.append([isin, best[1] if best else "", e.isoformat(), best[0].isoformat() if best else "",
                        best[2].title() if best else ""])
    with open(EX_DATES, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["parent_isin", "symbol", "effective", "nse_ex_date", "nse_subject"])
        w.writerows(out)
    print(f"demerger ex-dates: {sum(1 for r in out if r[3])} of {len(out)} found -> {os.path.relpath(EX_DATES)}",
          file=sys.stderr)
    return out


ISIN_SHAPE = re.compile(r"[A-Z]{2}[A-Z0-9]{9}[0-9]")


class Refused(ValueError):
    """A file read fine and refused on purpose; its text is what the page shows
    (holiday_nav_site._read_one), so it is a plain sentence, not an error."""
# Excel's serials for 1-Jan-2000 and 1-Jan-2100: a number in the date row
# outside them is not an ex-date
SERIAL_LO, SERIAL_HI = 36526, 73051


def read_dividend_file(path):
    """("Holiday NAV Dividend.xlsx" -> ({isin: (company, {ex-date: Rs})},
    (first, last) ex-date column). The manager's layout (holiday_nav_hnav_
    inputs.py): one sheet, "Dividend" (else the first), a row of ex-date
    serials, then one row a share -- name, ISIN, then Rs per share AS DECLARED
    under each ex-date; a blank or a 0 is no dividend.

    The date row is the row above the first share with the most serials in
    it. hnav_inputs.read takes the first row with more than a hundred, which
    the full file has and a file of a few weeks' dividends would not -- and a
    lone date in a title row above it ("as on ...") must not be taken for one.
    A share listed twice keeps its first row, as read() does."""
    from holiday_nav_extract import excel_date, iter_sheet
    names = _sheet_names(path)
    if "Dividend" not in names and any(n.strip().lower().startswith("price") for n in names):
        raise Refused("This is the price file, not the dividend file. Send it in the Prices row.")
    sheet = "Dividend" if "Dividend" in names else names[0]
    head, best, dates = [], {}, None
    for _, cells in iter_sheet(path, sheet):
        isin = cells.get(1)
        isin = isin.strip() if isinstance(isin, str) else ""
        if dates is None:
            if not ISIN_SHAPE.fullmatch(isin):
                head.append({ci: v for ci, v in cells.items()
                             if ci >= 2 and isinstance(v, float) and SERIAL_LO <= v <= SERIAL_HI})
                continue
            # the most serials, and of rows with as many, the one nearest the
            # shares: a one-date file's "as on" date in a title row above
            # must not win a tie with its one ex-date
            row = max(reversed(head), key=len, default={})
            if not row:
                raise ValueError(f"no row of ex-date serials above the first share in {sheet!r}")
            dates = {ci: excel_date(v) for ci, v in row.items()}
        if not ISIN_SHAPE.fullmatch(isin) or isin in best:
            continue
        amounts = {dates[ci]: v for ci, v in cells.items() if ci in dates and isinstance(v, float) and v > 0}
        if amounts:
            best[isin] = (str(cells.get(0, "")).strip(), amounts)
    if dates is None:
        raise ValueError(f"no share (an ISIN in column B) in {sheet!r}")
    # A price file has a figure under nearly every date; a dividend file has
    # a few a year. Read as dividends, the price file would add 4.4 million of
    # them (and be accepted: it holds more, not less, than the file in use),
    # and the correct file could not then be sent, holding far fewer.
    counts = sorted(len(a) for _, a in best.values())
    if counts and len(dates) > 20 and counts[len(counts) // 2] > max(6, 0.25 * len(dates)):
        raise Refused("This looks like a price file: most shares have a figure on most dates. "
                      "Send the dividend file here.")
    return best, (min(dates.values()), max(dates.values()))


def extract_dividends(path):
    """The dividend file -> DIVIDENDS, for the ex-dates it covers: every
    dividend in DIVIDENDS from its first ex-date column to its last is
    replaced by the file's, and those outside that span stay as they were,
    row for row. So the whole file sent again replaces everything (a dividend
    the manager has since taken out goes), and a file of the last few weeks
    adds those weeks without dropping the years before them.

    A file that would take away more than a tenth of the dividends on file
    for its own dates (and more than five) is refused, nothing written. The
    upload's check (holiday_nav_site._covers) measures the whole file the
    runs read, of which a few weeks are a sliver: a file of 1-21 Oct listing
    two shares would wipe the other fifty dividends of those weeks and still
    hold 99.7% of the rows. A correction that drops a dividend or two passes."""
    divs, (first, last) = read_dividend_file(path)
    keep, had = [], 0
    if os.path.exists(DIVIDENDS):
        with open(DIVIDENDS, newline="", encoding="utf-8") as fh:
            for r in csv.DictReader(fh):
                if first.isoformat() <= r["ex_date"] <= last.isoformat():
                    had += 1
                else:
                    keep.append(r)
    new = [dict(isin=i, ex_date=d.isoformat(), amount=repr(v), company=name)
           for i, (name, amounts) in divs.items() for d, v in amounts.items()]
    if len(new) < 0.9 * had and had - len(new) > 5:
        raise Refused(f"It has {len(new):,} dividend{'' if len(new) == 1 else 's'} for {first:%d %b %Y} to "
                      f"{last:%d %b %Y}, where {had:,} are on file. Send the whole file, or every share for "
                      f"those dates.")
    rows = sorted(keep + new, key=lambda r: (r["isin"], r["ex_date"]))
    tmp = DIVIDENDS + ".part"
    with open(tmp, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=["isin", "ex_date", "amount", "company"])
        w.writeheader()
        w.writerows(rows)
    os.replace(tmp, DIVIDENDS)
    print(f"dividends: {len(new)} from the file ({first} .. {last}), {len(keep)} outside it kept -> "
          f"{os.path.relpath(DIVIDENDS)}", file=sys.stderr)
    return len(new)


def extract_market_days():
    """The market calendar: every day NSE published a bhavcopy, plus nse-closes."""
    days = set(h.load_market_days(os.path.join(h.DATA, h.PRICE_FILES["nse"]))) | set(_bhav_files())
    with open(MARKET_DAYS, "w", encoding="utf-8") as fh:
        fh.write("date\n" + "".join(f"{d.isoformat()}\n" for d in sorted(days)))
    print(f"market days: {len(days)}, {min(days)} .. {max(days)} -> {os.path.relpath(MARKET_DAYS)}", file=sys.stderr)


def extract_expense(path):
    """The ACE MF expense-ratio export -> expense-ratio.csv (scheme_isin,
    scheme, month, expense_ratio_pct). Its layout: a title row, then fund
    names (row 5), fund ISINs (row 6), a remark row, a header, and one row a
    month end with the annual expense ratio (%) of each fund; a blank is a
    month the fund had none (not launched yet)."""
    import openpyxl
    rows = [list(r) for r in openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
            .iter_rows(values_only=True)]
    at = next(i for i, r in enumerate(rows) if r and isinstance(r[1], str) and r[1].startswith("INF"))
    names, isins = rows[at - 1], rows[at]
    n = 0
    with open(EXPENSE, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["scheme_isin", "scheme", "month", "expense_ratio_pct"])
        for r in rows[at + 1:]:
            if not isinstance(r[0], dt.datetime):
                continue
            for j in range(1, len(r)):
                if isins[j] and r[j] not in (None, ""):
                    w.writerow([isins[j], names[j] or "", f"{r[0]:%Y%m}", repr(float(r[j]))])
                    n += 1
    print(f"expense ratio: {sum(1 for i in isins[1:] if i)} funds, {n} fund-months -> {os.path.relpath(EXPENSE)}",
          file=sys.stderr)


def extract_prices(path, start=dt.date(2023, 9, 1)):
    """The price file -> one series per ISIN, day by day: that day's NSE close
    where NSE has one, else that day's BSE close -- as the manager's
    Saved-format workbook (Dec-2026, "Holiday_NAV_Working_Saved format.xlsb")
    prices each day: "For each working date, use the exact NSE price first and
    same-day BSE price second" (its Portfolio sheet's day-0 price likewise
    takes the NSE row's close, else the BSE row's, date by date). The NSE row
    is the ISIN's first row not marked BSE (the file lists every NSE row before
    the BSE ones; an overseas share has only its own market's row), the BSE row
    its first BSE one. Asked for, Dec-2026, to match that workbook.

    Before Dec-2026 one row was taken for the whole run -- the first, unless it
    missed more than 2% of the closes another row had from `start` on -- and
    the rows were never mixed day by day, since NSE and BSE closes differ a
    little and alternating between them adds moves that never happened. The
    workbook mixes them, and so this does: on a day NSE has no close (a thinly
    traded share, Kirloskar Ferrous with 315 NSE closes against 929 BSE) the
    BSE close is used rather than NSE's last one carried. `start` is kept for
    callers; it no longer chooses anything."""
    from holiday_nav_extract import excel_date, iter_sheet
    dates, rows = None, collections.defaultdict(list)
    for _, cells in iter_sheet(path, "Price"):
        if dates is None:
            serials = {ci: v for ci, v in cells.items() if isinstance(v, float)}
            if len(serials) > 100:
                dates = {ci: excel_date(v) for ci, v in serials.items()}
            continue
        isin = cells.get(1)
        if not isinstance(isin, str) or not isin.strip():
            continue
        isin, exch = isin.strip(), str(cells.get(2, "")).strip()
        closes = {dates[ci]: v for ci, v in cells.items() if ci in dates and isinstance(v, float) and v > 0}
        if not closes:
            continue
        rows[isin].append((exch, closes))
    mixed = 0
    with gzip.open(PRICES, "wt", encoding="utf-8") as fh:
        fh.write("isin,date,close,exchange\n")
        for isin in sorted(rows):
            nse = next((r for r in rows[isin] if r[0].upper() != "BSE"), None)
            bse = next((r for r in rows[isin] if r[0].upper() == "BSE"), None)
            day = {}
            if bse:
                day.update({d: (c, bse[0]) for d, c in bse[1].items()})
            if nse:
                day.update({d: (c, nse[0]) for d, c in nse[1].items()})
            mixed += bool(nse and bse and any(d not in nse[1] for d in bse[1]))
            for d in sorted(day):
                c, exch = day[d]
                fh.write(f"{isin},{d.isoformat()},{c!r},{exch}\n")
    print(f"prices: {len(rows)} ISINs; {mixed} take BSE's close on days NSE has none -> "
          f"{os.path.relpath(PRICES)}", file=sys.stderr)
    trim_prices()


def wanted_isins():
    """Every ISIN a run can look up a price for (PRICES_HELD). A run prices
    its day-0 lines (line_isin: the ISIN, a fix by name, an alias), the new
    companies of the merger sheet's actions, and every INE ISIN with the
    4-character company code of a partly paid share or DVR held (kept from
    the run's own IN9 swap, which Dec-2026 took out: the note above
    first_quote)."""
    want = set()
    codes = set()
    with gzip.open(PORTFOLIOS, "rt", newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            isin = (r["isin"] or "").strip()
            for i in (isin, ISIN_ALIASES.get(isin)):
                if i:
                    want.add(i)
            if isin.startswith("IN9"):
                codes.add(isin[3:7])
    for f in h.isin_fixes().values():
        want.add(f)
    for m in csv.DictReader(open(MERGERS, newline="", encoding="utf-8")):
        for k in ("old_isin", "new_isin"):
            if m[k]:
                want.add(m[k].strip())
    want |= set(ISIN_ALIASES) | set(ISIN_ALIASES.values())
    return want, codes


def trim_prices(src=PRICES, dst=PRICES_HELD, start=TRIM_FROM):
    """PRICES -> PRICES_HELD (see there). Rows keep their order and their text
    exactly as written, so a close reads back to the same float."""
    want, codes = wanted_isins()
    n = kept = 0
    with gzip.open(src, "rt", encoding="utf-8") as fin, gzip.open(dst, "wt", encoding="utf-8") as fout:
        fout.write(next(fin))
        for line in fin:
            n += 1
            isin, d = line.split(",", 2)[:2]
            if d < start.isoformat():
                continue
            if isin in want or (isin.startswith("INE") and isin[3:7] in codes):
                fout.write(line)
                kept += 1
    print(f"prices: {kept:,} of {n:,} closes kept for the runs -> {os.path.relpath(dst)}", file=sys.stderr)


def _bhav_files():
    """{date: path} of the NSE bhavcopy cache (both of NSE's file names)."""
    out = {}
    for p in glob.glob(os.path.join(BHAV, "*.zip")):
        b = os.path.basename(p)
        d = (dt.datetime.strptime(b.split("_")[6], "%Y%m%d").date() if b.startswith("BhavCopy")
             else dt.datetime.strptime(b[2:11], "%d%b%Y").date())
        out[d] = p
    return out


def _bhav_rows(path):
    import io
    import zipfile
    z = zipfile.ZipFile(path)
    for r in csv.DictReader(io.StringIO(z.read(z.namelist()[0]).decode("utf-8", "replace"))):
        if "ClsPric" in r:
            yield r["ISIN"].strip(), r["TckrSymb"].strip(), r["SctySrs"].strip(), float(r["ClsPric"])
        else:
            yield r["ISIN"].strip(), r["SYMBOL"].strip(), r["SERIES"].strip(), float(r["CLOSE"])


def nse_symbols(isins):
    """{isin: its NSE symbol on the last day it traded} -- the CURRENT symbol,
    which is what NSE's corporate-actions API answers to (Tata Motors is TMPV
    since its demerger, Gujarat Gas GUJENERGY, HEG HEGAM, Infibeam CCAVENUE;
    the old symbols return nothing)."""
    out = {}
    want = set(isins)
    for d, p in sorted(_bhav_files().items(), reverse=True):
        for isin, sym, _, _ in _bhav_rows(p):
            if isin in want and isin not in out:
                out[isin] = sym
        if len(out) == len(want):
            break
    return out


def fetch_nse_actions(md_xlsx, out_json):
    """NSE's merger / demerger actions for every company in the merger sheet
    that some portfolio holds, by its current symbol -> json (for extract)."""
    import subprocess
    import time
    import openpyxl
    rows = list(openpyxl.load_workbook(md_xlsx, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))
    held = set()
    with gzip.open(PORTFOLIOS, "rt", newline="", encoding="utf-8") as fh:
        held = {r["isin"] for r in csv.DictReader(fh)}
    parents = sorted({r[0] for r in rows[1:] if r[0] in held and r[7] and r[7] >= dt.datetime(2023, 3, 1)})
    syms = nse_symbols(parents)
    ua = "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"
    out = {}
    for isin in parents:
        s, data = syms.get(isin), []
        if s:
            url = f"https://www.nseindia.com/api/corporates-corporateActions?index=equities&symbol={s}"
            for _ in range(3):
                res = subprocess.run(["curl", "-s", "-A", ua, "-H", "Referer: https://www.nseindia.com/"
                                      "companies-listing/corporate-filings-actions", url],
                                     capture_output=True, text=True)
                try:
                    data = json.loads(res.stdout)
                    break
                except ValueError:
                    time.sleep(2)
            time.sleep(0.3)
        out[isin] = {"symbol": s, "actions": [(x.get("exDate"), x.get("recDate"), x.get("subject")) for x in data
                                              if any(k in (x.get("subject") or "").lower()
                                                     for k in ("demerg", "merg", "arrangement", "amalgam"))]}
    json.dump(out, open(out_json, "w", encoding="utf-8"), indent=1)
    return out


def extract_nse_fill():
    """NSE closes for the merger sheet's new companies that the price file
    lacks altogether -> prices-nse-fill.csv. GSPL Transmission (from Gujarat
    Energy, listed 30-Sep-2026) and Shankara Buildpro (listed 9-Jan-2026) are
    on NSE but not in "Holiday NAV Prices.xlsx", so without them the run would
    never credit them. A new listing has no split to restate it for, so NSE's
    close is the price file's basis."""
    have = set()
    with gzip.open(PRICES, "rt", encoding="utf-8") as fh:
        next(fh)
        have = {line.split(",", 1)[0] for line in fh}
    want = {r["new_isin"] for r in csv.DictReader(open(MERGERS, newline="", encoding="utf-8"))
            if r["new_isin"] and r["new_isin"] not in have}
    got = []
    for d, p in sorted(_bhav_files().items()):
        for isin, _, series, close in _bhav_rows(p):
            if isin in want and series in ("EQ", "BE", "BZ") and close > 0:
                got.append((isin, d.isoformat(), close))
    with open(NSE_FILL, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["isin", "date", "close"])
        w.writerows(sorted(got))
    print(f"NSE fill: {len({g[0] for g in got})} of {len(want)} missing new companies found on NSE "
          f"({len(got)} closes) -> {os.path.relpath(NSE_FILL)}", file=sys.stderr)


def _nse_date(s):
    try:
        return dt.datetime.strptime(s.strip(), "%d-%b-%Y").date()
    except (ValueError, AttributeError):
        return None


# --------------------------------------------------------------------------
# loading (once per batch)
# --------------------------------------------------------------------------

@dataclasses.dataclass
class Book:
    """Everything shared by every fund's run."""
    prices: h.PriceBook
    first_close: dict                     # isin -> first date in the price file
    last_close: dict                      # isin -> last date in the price file
    dividends: dict                       # isin -> {ex-date: Rs as declared}
    market_days: frozenset
    rules: dict
    expense: dict                         # scheme ISIN -> {(y, m): %}
    expense_by_name: dict
    portfolios: dict                      # (sheet, scheme ISIN) -> [row]
    series: dict                          # scheme ISIN -> {date: Day}
    series_name: dict                     # scheme ISIN -> the NAV file's name
    flow_days: dict                       # scheme ISIN -> set of days with a flow
    mergers: list
    ex_dates: dict                        # (parent isin, effective) -> NSE ex-date
    fixes: dict
    # ('name' | 'isin', key) -> {date: Cr}: the manager's Flows sheet (MANAGER_FLOWS)
    manager_flows: dict = dataclasses.field(default_factory=dict)
    # the last day each flows source has a figure for: past it a run's flow is
    # 0 for want of one, and the notes say so once rather than counting every
    # such day as a blank (the tile's runs go on past both, on AMFI's NAVs)
    flows_until: dt.date | None = None
    manager_flows_until: dt.date | None = None
    # the scheme ISINs whose expense ratio is AMFI's (EXPENSE_AMFI), for the note
    expense_from_amfi: frozenset = frozenset()
    # isin -> [ex-dates]: mergers and demergers NSE lists that the merger sheet
    # lacks (holiday_nav_live.apply's flags), never applied -- and since
    # Dec-2026 not counted by pending_actions either (the merger sheet only:
    # the note above first_quote)
    pending: dict = dataclasses.field(default_factory=dict)


def expense_from_amfi(expense, expense_by_name, path=None):
    """{scheme ISIN: {(y, m): %}} from EXPENSE_AMFI, for the funds neither of
    the expense file's lookups (ISIN, name) finds: that file wins wherever it
    has the fund at all, even where AMFI has a month it lacks, so a fund
    checked against the manager runs on his figures and nothing else."""
    path = path or EXPENSE_AMFI
    out = {}
    if os.path.exists(path):
        for r in csv.DictReader(open(path, newline="", encoding="utf-8")):
            if r["scheme_isin"] not in expense and r["scheme"] not in expense_by_name:
                ym = (int(r["month"]) // 100, int(r["month"]) % 100)
                out.setdefault(r["scheme_isin"], {})[ym] = float(r["expense_ratio_pct"])
    return out


def load_book():
    dates = {}

    def day(s):
        d = dates.get(s)
        if d is None:
            d = dates[s] = dt.date.fromisoformat(s)
        return d

    by = collections.defaultdict(dict)
    with gzip.open(PRICES_HELD if os.path.exists(PRICES_HELD) else PRICES, "rt", encoding="utf-8") as fh:
        next(fh)
        for line in fh:
            isin, d, close = line.split(",", 3)[:3]
            by[isin][day(d)] = float(close)
    if os.path.exists(NSE_FILL):
        for r in csv.DictReader(open(NSE_FILL, newline="", encoding="utf-8")):
            if r["isin"] not in by or day(r["date"]) not in by[r["isin"]]:
                by[r["isin"]][day(r["date"])] = float(r["close"])
    first = {i: min(s) for i, s in by.items()}
    last = {i: max(s) for i, s in by.items()}
    prices = h.PriceBook(by)
    del by

    md = frozenset(day(r["date"]) for r in csv.DictReader(open(MARKET_DAYS, encoding="utf-8")))
    divs = collections.defaultdict(lambda: collections.defaultdict(float))
    with open(DIVIDENDS, newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            divs[r["isin"]][day(r["ex_date"])] += float(r["amount"])

    expense, expense_by_name = {}, {}
    if os.path.exists(EXPENSE):
        for r in csv.DictReader(open(EXPENSE, newline="", encoding="utf-8")):
            ym = (int(r["month"]) // 100, int(r["month"]) % 100)
            expense.setdefault(r["scheme_isin"], {})[ym] = float(r["expense_ratio_pct"])
            if r["scheme"]:
                expense_by_name.setdefault(r["scheme"], {})[ym] = float(r["expense_ratio_pct"])
    else:                                                   # before the ACE export (Oct-2026)
        rows, _ = h._xlsx_rows(os.path.join(h.DATA, "Expense Ratio 1.xlsx"))
        hdr = rows[0]
        for r in rows[1:]:
            t = {(int(c) // 100, int(c) % 100): float(v) for c, v in zip(hdr[2:], r[2:])
                 if c is not None and v not in (None, "")}
            if r[1]:
                expense.setdefault(r[1], t)
            if r[0]:
                expense_by_name.setdefault(r[0], t)
    amfi = expense_from_amfi(expense, expense_by_name)
    expense.update(amfi)

    portfolios = collections.defaultdict(list)
    with gzip.open(PORTFOLIOS, "rt", newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            portfolios[(r["sheet"], r["scheme_isin"])].append(r)

    # NAV and flows: where two columns share an ISIN (IDBI funds merged into
    # LIC MF's), the one with flows is the fund
    cols = collections.defaultdict(lambda: collections.defaultdict(dict))
    names = {}
    with gzip.open(SERIES, "rt", newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            cols[r["scheme_isin"]][r["col"]][day(r["date"])] = (
                float(r["nav"]) if r["nav"] else None, float(r["flow_cr"]) if r["flow_cr"] else None)
            names[(r["scheme_isin"], r["col"])] = r["scheme"]
    extra = {}
    if os.path.exists(SERIES_EXTRA):
        extra = collections.defaultdict(lambda: collections.defaultdict(dict))
        with gzip.open(SERIES_EXTRA, "rt", newline="", encoding="utf-8") as fh:
            for r in csv.DictReader(fh):
                extra[r["scheme_isin"]][r["col"]][day(r["date"])] = (
                    float(r["nav"]) if r["nav"] else None, float(r["flow_cr"]) if r["flow_cr"] else None)
                names[(r["scheme_isin"], r["col"])] = r["scheme"]
        for isin, cs in extra.items():
            cols[isin] = cs                     # its own file wins (SERIES_EXTRA)
    for want, have in SCHEME_ALIASES.items():
        if want not in cols and have in cols:
            cols[want] = cols[have]
            for c in cols[have]:
                names[(want, c)] = names[(have, c)]
    series, series_name, flow_days = {}, {}, {}
    for isin, cs in cols.items():
        col = max(cs, key=lambda c: (sum(1 for v in cs[c].values() if v[1] is not None),
                                     sum(1 for v in cs[c].values() if v[0] is not None)))
        series[isin] = {d: h.Day(nav=nav, flow=flow or 0.0) for d, (nav, flow) in cs[col].items()}
        flow_days[isin] = {d for d, (_, flow) in cs[col].items() if flow is not None}
        series_name[isin] = names[(isin, col)]
    # how far the main file's flows run: the notes' "flows file ends on" is
    # that file's end, and SERIES_EXTRA running a week longer must not move
    # it for the 500 funds it is not
    flows_until = max((max(f) for i, f in flow_days.items() if f and i not in extra), default=None)

    # the flows file has a row for every weekday and repeats the last NAV on a
    # day no NAV was published. Two of those are NSE days: the one-hour
    # Diwali sessions of 1-Nov-2024 and 21-Oct-2025, on which every fund's
    # NAV in the file is the day before's and every flow is 0. The manager's
    # workbook has no block on them; run on them, the holiday NAV would move on
    # an hour's closes while the actual NAV stood still. A NAV day is a day on
    # which some fund's NAV changed.
    moved = collections.Counter()
    for isin, sr in series.items():
        prev = None
        for d in sorted(sr):
            if sr[d].nav is not None and prev is not None and sr[d].nav != prev:
                moved[d] += 1
            prev = sr[d].nav if sr[d].nav is not None else prev
    nav_days = {d for d, n in moved.items() if n}
    md = frozenset(d for d in md if d in nav_days or d < min(nav_days))
    mergers = list(csv.DictReader(open(MERGERS, newline="", encoding="utf-8")))
    ex_dates = {}
    for r in csv.DictReader(open(EX_DATES, newline="", encoding="utf-8")):
        if r["nse_ex_date"]:
            ex_dates[(r["parent_isin"], r["effective"])] = dt.date.fromisoformat(r["nse_ex_date"])
    # Tata Motors: NSE lists it under its new symbol (TMPV), which the lookup
    # by ISIN's old symbol missed; corporate-actions.csv has it from NSE
    for r in csv.DictReader(open(os.path.join(h.DATA, "corporate-actions.csv"), newline="", encoding="utf-8")):
        if r["action"] == "Demerger":
            for m in mergers:
                if m["old_isin"] == r["isin"] and m["new_isin"] == r["new_isin"] and m["action"] == "Demerger":
                    ex_dates.setdefault((r["isin"], m["effective"]), dt.date.fromisoformat(r["ex_date"]))
    mflows = load_manager_flows()
    return Book(prices=prices, first_close=first, last_close=last, dividends={k: dict(v) for k, v in divs.items()},
                market_days=md, rules=h.load_rules(os.path.join(h.DATA, "Day 0 Adjustements for Holiday NAV 1.xlsx")),
                expense=expense, expense_by_name=expense_by_name, portfolios=dict(portfolios), series=series,
                series_name=series_name, flow_days=flow_days, manager_flows=mflows,
                mergers=mergers, ex_dates=ex_dates, fixes=h.isin_fixes(), flows_until=flows_until,
                manager_flows_until=max((max(c) for c in mflows.values() if c), default=None),
                expense_from_amfi=frozenset(amfi))


def extract_manager_flows(xlsx):
    """The manager's Flows sheet -> MANAGER_FLOWS: (column, scheme, scheme
    ISIN, date, flow) for every number in the batch's funds' columns. Row 2
    is the fund's name (what his Working sheets MATCH), row 3 its ISIN,
    column A the date. A name cell can be 0 where the ISIN is there (six of
    the batch's funds, Axis Small Cap and HDFC Large & Mid Cap among them);
    those columns are kept by ISIN."""
    import openpyxl
    from holiday_nav_extract import excel_date
    ws = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)["Flows"]
    rows = ws.iter_rows(values_only=True)
    next(rows)
    names, isins = ([v if isinstance(v, str) else "" for v in row] for row in (next(rows), next(rows)))
    # only the funds the batch runs (the sheet has 1,300-odd)
    ours = set(SCHEME_ALIASES) | set(SCHEME_ALIASES.values())
    with gzip.open(PORTFOLIOS, "rt", newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            ours.update((r["scheme"], r["scheme_isin"]))
    cols = [j for j in range(1, len(names)) if names[j] in ours or (j < len(isins) and isins[j] in ours)]
    n = 0
    with gzip.open(MANAGER_FLOWS, "wt", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["col", "scheme", "scheme_isin", "date", "flow_cr"])
        for r in rows:
            d = r[0]
            if isinstance(d, (int, float)):
                d = excel_date(d)
            elif isinstance(d, dt.datetime):
                d = d.date()
            if not isinstance(d, dt.date):
                continue
            for j in cols:
                if j < len(r) and isinstance(r[j], (int, float)):
                    w.writerow([j, names[j], isins[j] if j < len(isins) else "", d.isoformat(), repr(float(r[j]))])
                    n += 1
    print(f"{n:,} flows in {len(cols)} columns -> {MANAGER_FLOWS}", file=sys.stderr)


def load_manager_flows():
    """{('name', scheme name) or ('isin', scheme ISIN): {date: Cr}}. His
    sheet's MATCH by name finds a fund's first column, so where two columns
    share a name, or an ISIN, the first one (by column) is the fund's -- ICICI
    Pru Large & Mid Cap has two columns under one name and ISIN, the second
    ICICI Pru Large Cap's series."""
    if not os.path.exists(MANAGER_FLOWS):
        return {}
    data, first = collections.defaultdict(dict), {}
    with gzip.open(MANAGER_FLOWS, "rt", newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            j = int(r["col"])
            data[j][dt.date.fromisoformat(r["date"])] = float(r["flow_cr"])
            for key in (("name", r["scheme"]), ("isin", r["scheme_isin"])):
                if key[1] and (key not in first or j < first[key]):
                    first[key] = j
    return {key: data[j] for key, j in first.items()}


# --------------------------------------------------------------------------
# one fund, one period
# --------------------------------------------------------------------------

def num(v):
    return float(v) if v not in ("", None) else None


def day0_of(book, scheme_isin, sheet):
    """The last day on or before the sheet's month end with a NAV: 30-Sep-2023
    was a Saturday, so the Sept'23 period starts on Friday the 29th."""
    s = book.series.get(scheme_isin, {})
    me = SHEETS[sheet]
    got = [d for d in s if d <= me and s[d].nav is not None and me - d <= dt.timedelta(days=7)]
    return max(got) if got else None


# Mergers and demergers come from the merger sheet ("merger demerger
# final.xlsx", MERGERS) and nothing else (asked for, Dec-2026: "for merger
# and demerger use the draft's file ... use only this file"). Until then the
# run also swapped a partly paid share, rights entitlement or DVR ("IN9...")
# that stopped trading into the ordinary share of the same company -- 1 for
# 1, or 7 for 10 for the Tata Motors DVR (the scheme's ratio) -- the day
# after its last close, and kept a share NSE flagged for a merger the sheet
# lacks (holiday_nav_live) from being rebased. Neither is in the sheet: a
# DVR now becomes ordinary shares only by a row of its own, and without one
# is carried at its last close and rebased a month on, as any share that
# stops trading is (holiday_nav.Assumptions.stale) -- and so is a partly
# paid share.


def first_quote(book, isin, day):
    """The first day on or after `day` that `isin` has a close, or None: the
    Saved-format workbook's FirstQuote, the day a merger or demerger it dates
    by the effective date is applied (corporate_actions)."""
    return book.prices.first_after(isin, day - dt.timedelta(days=1))[1]


def corporate_actions(book, held, day0, end, notes):
    """[CorporateAction] for the companies held on day 0 -- and for the
    companies those actions hand over -- as the manager's method applies them
    (module docstring).

    Shares the fund receives in one action take part in the next: 44 funds'
    Sept-2023 portfolios hold the Tata Motors DVR, which became Tata Motors
    ordinary shares on 30-Aug-2024, and those shares went ex for the
    commercial-vehicles demerger on 14-Oct-2025 like any others. Looking only
    at the day-0 lines, the 33 of them that held no ordinary share on day 0
    took the 40% fall in Tata Motors' price on the ex-date and never got the
    new company -- up to 3.5 points off a 3-year holiday NAV. A received
    company's demerger counts only if it goes ex after the fund received it,
    the same test as "after day 0" for a day-0 holding. (The DVR's swap was
    the run's own until Dec-2026; now only a merger-sheet row makes one:
    MERGERS, the note above first_quote.)"""
    since = {i: day0 for i in held}                   # ISIN -> the day the run first holds it
    acts, done = [], set()
    while True:
        found = []
        for m in book.mergers:
            old, new = m["old_isin"], m["new_isin"] or None
            if old not in since or not m["effective"]:
                continue
            key = (old, m["action"], new, m["new_company"])
            if key in done:
                continue
            done.add(key)
            if any(k[:3] == key[:3] for k in done if k != key):
                notes.append(f"{m['company']}: a second {m['action'].lower()} row to {m['new_company']} "
                             f"ignored; the first one is used")
                continue
            eff = dt.date.fromisoformat(m["effective"])
            ratio = num(m["new_per_old"])
            what = ("no ISIN for it" if not new else "") + (" and " if not new and ratio is None else "") + \
                ("no ratio" if ratio is None else "")
            # Dated as the manager's Saved-format workbook dates both kinds
            # (Dec-2026, "Holiday_NAV_Working_Saved format.xlsb", asked for to
            # match it): by the merger sheet's effective date alone -- one on
            # or before day 0 is in the day-0 portfolio already and is never
            # applied ("The pasted Day 0 portfolio is an as-of snapshot");
            # one after it applies on the new company's first close on or
            # after that date. Until then the old shares carry on unchanged.
            # Before Dec-2026 a merger swapped on its effective date (or day
            # 1, if the day-0 portfolio still held the old company) with
            # Piramal Finance on a stand-in price until it listed, and a
            # demerger was dated by NSE's ex-date (demerger-ex-dates.csv).
            if eff <= since[old] or eff > end:
                continue                                # in the portfolio already / after the end
            first = first_quote(book, new, eff) if new else None
            if m["action"] == "Merger":
                if what:
                    notes.append(f"{m['company']}: merged {m['effective']} into {m['new_company']}; the merger "
                                 f"sheet has {what}, so it is left as it is")
                    continue
                if first is None or first > end:
                    notes.append(f"{m['company']}: merged {m['effective']} into {m['new_company']}, which has no "
                                 f"close by {end}; the old shares carry on unchanged")
                    continue
                found.append(h.CorporateAction(isin=old, action="Merger", ex=first, new=new,
                                               new_name=NEW_COMPANY_NAMES.get(new, m["new_company"]),
                                               new_per_old=ratio,
                                               announced_per_old=ratio, listed=None))
            elif m["action"] == "Demerger":
                if what:
                    notes.append(f"{m['company']}: demerger into {m['new_company']} (effective {eff}); the merger "
                                 f"sheet has {what}, so nothing is credited")
                    continue
                if first is None:
                    notes.append(f"{m['company']}: {m['new_company']} (effective {eff}) has no price by {end}, so "
                                 f"it is never credited (no price until it lists)")
                    continue
                if first > end:
                    # a one-year period can end between the effective date
                    # and the listing; 2023-2026 on the same page does credit
                    # it, so "never" would be wrong (unlisted_at_end warns)
                    notes.append(f"{m['company']}: {m['new_company']} (effective {eff}) lists only on {first}, "
                                 f"after this period ends, so this period does not get it")
                    continue
                found.append(h.CorporateAction(isin=old, action="Demerger", ex=first, new=new,
                                               new_name=m["new_company"], new_per_old=ratio,
                                               announced_per_old=ratio, listed=book.first_close.get(new)))
        if not found:
            break
        for ca in found:
            acts.append(ca)
            if ca.new not in since:
                since[ca.new] = ca.ex
    return sorted(acts, key=lambda ca: ca.ex)


def line_isin(book, r):
    isin = r["isin"] or book.fixes.get(r["name"])
    return ISIN_ALIASES.get(isin, isin)


def asset_type(r):
    kind = r["kind"] or ""
    if kind == "Domestic Mutual Funds Units":
        return kind + ("(liquid)" if LIQUID.search(r["name"]) else "(other than liquid)")
    return kind


def inputs_for(book, scheme_isin, period, end=END):
    """(h.Inputs, portfolio rows, notes) for one fund and period (a Period or
    its key), or raise. The period runs to cut_of(period, end); `end` itself
    is the fund's, for what is decided once for the fund (manager_flows_of),
    so that every period of it decides the same way and 2023-2024 stays the
    first year of 2023-2026 day for day."""
    period = PERIOD[period] if isinstance(period, str) else period
    sheet, cut = period.sheet, cut_of(period, end)
    notes = []
    rows = book.portfolios.get((sheet, scheme_isin))
    if not rows:
        raise LookupError(f"no {sheet} portfolio")
    if scheme_isin not in book.series:
        raise LookupError("not in the NAV / flows file")
    day0 = day0_of(book, scheme_isin, sheet)
    if day0 is None:
        raise LookupError(f"no NAV at the end of {sheet}")
    scheme = rows[0]["scheme"]
    er = book.expense.get(scheme_isin) or book.expense_by_name.get(scheme)
    if not er:
        raise LookupError("no expense ratio")
    if scheme_isin in book.expense_from_amfi:
        notes.append("expense ratio from AMFI's monthly filings: the expense file does not have this fund")
    lines = [h.Line(isin=line_isin(book, r), name=r["name"], asset_type=asset_type(r),
                    shares=num(r["shares"]), market_value=num(r["mv"]) or 0.0) for r in rows]
    held = {ln.isin for ln in lines if ln.isin}
    acts = corporate_actions(book, held, day0, cut, notes)
    series = book.series[scheme_isin]
    runs = {d for d, x in series.items() if day0 < d <= cut and x.nav is not None and d in book.market_days}
    if not runs:
        raise LookupError(f"no NAV days after {day0}")
    mflows, why = manager_flows_of(book, scheme, scheme_isin, end)
    if mflows is not None:
        # the manager's flow on every run day, a blank one 0 (MANAGER_FLOWS)
        have = book.flow_days.get(scheme_isin, set())
        upto = book.manager_flows_until or end
        blank = sorted((d for d in runs if d <= upto and d not in mflows and d in have
                        and abs(series[d].flow) > 0.005),
                       key=lambda d: -abs(series[d].flow))
        if why:
            notes.append(f"flows from the manager's Flows sheet: {why}")
        elif blank:
            notes.append(f"flows from the manager's Flows sheet; it is blank on {len(blank)} run day(s) the flows "
                         f"file has a flow on (the largest {series[blank[0]].flow:,.2f} Cr on {blank[0]}), "
                         f"taken as 0 as his sheet does")
        # A day after END was not in the choice of source (manager_flows_of),
        # so its figure has not been through the units test either: one in
        # rupees in his crore column (TRUSTMF's Rs 11,644,010,336.53 Cr of
        # 18-Sep-2025 is the kind) would take the holiday fund to minus a
        # trillion. Such a day's flow is taken as 0, and said so.
        size = fund_size(book, scheme_isin)
        wild = {d for d in runs if d > END and abs(mflows.get(d, 0.0)) > 10 * size}
        for d in sorted(wild):
            notes.append(f"{d}: the manager's flow of {mflows[d]:,.2f} Cr is far bigger than the fund "
                         f"(other units?); taken as 0")
        series = {d: (dataclasses.replace(x, flow=0.0 if d in wild else mflows.get(d, 0.0)) if d in runs else x)
                  for d, x in series.items()}
        past = [d for d in runs if d > upto]
        if past:
            notes.append(f"the manager's Flows sheet ends on {upto}; the flow on the {len(past)} run day(s) "
                         f"after it is taken as 0")
    else:
        notes.append(f"flows from the flows file: {why}")
        upto = book.flows_until or end
        missing_flow = sorted(d for d in runs if d <= upto and d not in book.flow_days.get(scheme_isin, set()))
        if missing_flow:
            notes.append(f"no flow in the flows file on {len(missing_flow)} of {len(runs)} run days "
                         f"({missing_flow[0]} .. {missing_flow[-1]}); taken as 0")
        past = [d for d in runs if d > upto]
        if past:
            notes.append(f"the flows file ends on {upto}; the flow on the {len(past)} run day(s) after it "
                         f"is taken as 0")
    # the manager's sheet finds a dividend by its exact date: an ex-date that
    # is not a run day is never paid
    wanted = held | {ca.new for ca in acts}
    divs = {i: {d: v for d, v in book.dividends[i].items() if d in runs} for i in wanted if i in book.dividends}
    pending = pending_actions(book, wanted)
    # No stand-in prices since Dec-2026: a merger is applied only on the new
    # company's first close (corporate_actions), so nothing waits on one.
    standin = {}
    inp = h.Inputs(fund=scheme, day0=day0, lines=lines, prices=book.prices, series=series, expense_ratio=er,
                   dividends={i: v for i, v in divs.items() if v}, rules=book.rules, corporate_actions=acts,
                   market_days=book.market_days, dividends_by="ex_date", file_prices=True, manager_method=True,
                   strike_unlisted_at_first_close=False,
                   # the manager's sheets (holiday_nav.Inputs): ROUNDDOWN for
                   # the day's trades, day 1 included, and day 0 in whole
                   # shares at the price file's close for every portfolio.
                   # This is how his nine large-cap workbooks of 27-28 Oct
                   # 2026 work (Portfolio!U "Opening shares" =
                   # ROUNDDOWN(T x 10^7 / O), O the Price sheet's day-0 close;
                   # every day's trades rounded down), asked for to match them
                   # (Oct-2026). It replaces two things copied on 19 Oct from
                   # his older Kotak Flexi workbook: its 1-year sheets started
                   # Sept'24 and Sept'25 from the PUBLISHED share counts, and
                   # its day 1 rounded up in every holding row but the first.
                   # The published counts were the costly one: where the price
                   # file restates a close for a later rights issue (UPL's
                   # closes before 26-Nov-2024 x0.9592, M&M Financial's before
                   # 14-May-2025 x0.9730) the published count no longer goes
                   # with the file's price, so the line lost that 3-4% on day
                   # 1 -- -9.8 bp in ICICI Pru Large & Mid Cap 2024-25, -3.1 bp
                   # in Mirae Large Cap -- and the rupees whole shares cut off
                   # were counted twice in cash. Value / close gives the count
                   # that does go with the file's price, as Sept'23 always had.
                   shares_rounding="down", day1_roundup=False,
                   day0_whole_shares=True, day0_published=False,
                   # and, like those workbooks, only yesterday's cash earns the
                   # day's growth; today's flow share and leftovers join after
                   # it (holiday_nav.Inputs.new_cash_grows)
                   new_cash_grows=False,
                   # and a demerged company in whole shares, taking its share
                   # of the parent's weight on the day it is credited
                   # (holiday_nav.Inputs.demerger_split)
                   demerger_split=True,
                   # day 1 against the portfolio's reported AUM, as his C3
                   day0_aum=num(rows[0]["aum"]),
                   # and, like the Saved-format workbook (Dec-2026), a merger's
                   # new shares whole and a share rebased after day 0 spread
                   # into the priced holdings only (holiday_nav.Inputs)
                   merger_whole_shares=True, rebase_into_holdings=True,
                   pending=pending, standin=standin)
    return inp, rows, notes


def pending_actions(book, held):
    """{isin: [dates]} of every corporate action known for the shares a run
    holds, applied or not, for holiday_nav.Inputs.pending: a share waiting on
    one is not rebased for going a month without a close. Every merger-sheet
    row for it, whatever its date and whether or not it names the new
    company's ISIN and ratio (corporate_actions applies only the whole rows
    inside the period). Nothing else: since Dec-2026 the merger sheet is the
    only source (the note above first_quote), so a DVR with no row and a
    merger only NSE flags (Book.pending) no longer count."""
    out = collections.defaultdict(list)
    for m in book.mergers:
        old = m["old_isin"]
        if old not in held or not m["effective"]:
            continue
        try:
            eff = dt.date.fromisoformat(m["effective"][:10])
        except ValueError:
            continue
        if m["action"] == "Demerger":
            out[old].append(eff)
        else:
            # the sheet's "effective" date is the scheme's appointed date,
            # often before the company's last trade (live.apply says so): a
            # merging company's last gap is the one before its swap, so the
            # day after its last close counts as the merger's too
            last = book.last_close.get(old)
            out[old].append(max(eff, last + dt.timedelta(days=1)) if last else eff)
    return {i: sorted(set(ds)) for i, ds in out.items() if ds}


def manager_flows_of(book, scheme, scheme_isin, end=END):
    """(the fund's column of the manager's Flows sheet or None, why not / a
    note). Found by name as his sheet finds it, else by ISIN.

    His blanks and 2-decimal figures are his, and copied: Kotak Flexi's column
    is the flows file's series to 0.005 Cr on 627 of the 634 days both have a
    flow, with 35 blank days besides. A column is NOT used where it is not
    the flows file's series at all -- on the days both have a flow, fewer
    than 95% agree to 0.015 Cr (for 72 funds next to none do) -- or where it
    is in other units: a figure more than ten times the fund, as TRUSTMF's
    Rs 11,644,010,336.53 Cr on 18-Sep-2025 (rupees in a crore column; the
    holiday fund went to -17,883). Only days inside the fund's runs count. A
    fund the flows file has no flow for at all takes his column as the only
    source there is."""
    for key in (("name", scheme), ("isin", scheme_isin), ("isin", SCHEME_ALIASES.get(scheme_isin))):
        if key[1] and key in book.manager_flows:
            col = book.manager_flows[key]
            break
    else:
        return None, "the manager's Flows sheet has no column for this fund"
    s, have = book.series.get(scheme_isin, {}), book.flow_days.get(scheme_isin, set())
    day0s = [d for d in (day0_of(book, scheme_isin, sh) for sh in SHEETS
                         if (sh, scheme_isin) in book.portfolios) if d]
    start = min(day0s) if day0s else FIRST_FLOW_DAY
    # The choice is made on the days to END, whatever `end` a run goes to: it
    # decides the flow of every day from day 0, so a later day must not be able
    # to change it. Taken to the moving end, two October days on which his
    # column and the flows file disagree would have switched Kotak Pioneer's
    # source (494 of 519 days agreeing, 0.95 needed) and every flow it took since
    # Sept'23 with it -- figures checked against the manager, moved by a month
    # nobody had looked at. Days after END are only ever extended onto.
    days = [d for d in book.market_days if start < d <= min(end, END)]
    size = fund_size(book, scheme_isin)
    if any(abs(col.get(d, 0.0)) > 10 * size for d in days):
        return None, "the manager's Flows sheet has figures for this fund far bigger than the fund (other units)"
    filed = [d for d in days if d in have and abs(s[d].flow) > 0.005]
    if not filed:
        return col, "the flows file has no flow for this fund; the manager's Flows sheet is the only source"
    both = [d for d in filed if abs(col.get(d, 0.0)) > 0.005]
    agree = sum(1 for d in both if abs(col[d] - s[d].flow) <= 0.015)
    if not both or agree < 0.95 * len(both):
        return None, (f"the manager's Flows sheet has another series for this fund (it agrees with the flows "
                      f"file on {agree} of the {len(both)} days both have a flow)")
    return col, None


def fund_size(book, scheme_isin):
    """The fund's largest disclosed size over its portfolios, Rs crore: the
    yardstick for a flow in the wrong units (manager_flows_of, inputs_for)."""
    return max(sum(num(r["mv"]) or 0.0 for r in rows) for (sh, i), rows in book.portfolios.items()
               if i == scheme_isin)


def day0_split(inp):
    """((kept, held as cash, no price -- spread over the rest, spread over
    the rest by the day-0 rules, total) in Rs crore of disclosed value, the
    ISINs kept): the same sorting holiday_nav.opening_book does, for the
    results table. "By the rules" is signed: a short futures hedge is
    negative (Samco's), and spreading it scales the rest down."""
    out, kept = collections.Counter(), set()
    for ln in inp.lines:
        price, when = inp.prices.asof(ln.isin, inp.day0) if ln.isin else (None, None)
        priced = price is not None and (inp.day0 - when).days <= h.LOOKBACK_DAYS
        # not listed yet, on the old company's close (opening_book; Piramal
        # Finance in the Sept-2025 portfolios)
        priced = priced or (ln.isin and h.standin_price(inp, ln.isin, inp.day0)[0] is not None)
        rule = inp.rules.get(ln.asset_type.strip())
        treat = h._treatment(rule, priced) if rule is not None else ("keep" if priced else "cash")
        if treat == "keep" and not priced:
            out["no_price"] += ln.market_value
        elif treat == "rebase":
            out["by_rule"] += ln.market_value
        else:
            out[treat] += ln.market_value
            if treat == "keep":
                kept.add(ln.isin)
    return (out["keep"], out["cash"], out["no_price"], out["by_rule"], sum(out.values())), kept


def applied(inp, kept):
    """The corporate actions that change something: those on a company the
    run holds then (a day-0 holding, or one an earlier action handed over).
    A company held only through futures, which the day-0 rules spread over
    the rest, has none."""
    held, out = set(kept), []
    for ca in sorted(inp.corporate_actions, key=lambda c: c.ex):
        if ca.isin not in held:
            continue
        out.append(ca)
        held.add(ca.new)
        if ca.action == "Merger":
            held.discard(ca.isin)
    return out


# A company the period received but could not count by its last day, worth a
# warning when what went into it was at least this share of the fund on day 0;
# and a share rebased after day 0 (holiday_nav.Assumptions.stale), when it was
# at least this share of the fund the day before -- the holiday fund no longer
# holds day 0's portfolio from then, which a reader of the edge should know.
# In the batch of Oct-2026 that is National Highways Infra Trust (2.3% of SBI
# Infrastructure); the one other rebased line, Poddar Housing, is 0.01% of
# Bandhan Flexi Cap.
UNLISTED_WARN = 0.005


def unlisted_at_end(book, inp, kept, last):
    """[(parent's name, company, ex-date, listing day or None, the parent's
    share of day 0, how it is valued)]: the companies a merger or demerger in
    the period handed the fund -- or would have -- that had not listed by its
    last day. How: "standin" (at the old company's last close, Inputs.standin),
    "kept" (the merger waits for the new company's first close, so the old
    shares are still held, at their last close), or "nothing" (a demerged
    company, which counts for nothing until it lists).

    The manager's rule counts such a company as nothing until it lists, and
    a run that carries on gets the value back on the listing day. A period
    that ends first never does: since the periods became one year each
    (Oct-2026), 2024-2025 ends on 30-Sep-2025 between Piramal Enterprises'
    merger into Piramal Finance (16-Sep-2025) and Piramal Finance's listing
    (7-Nov-2025), and Quant BFSI, 9% in Piramal on day 0, showed an edge of
    +9 pts that was the missing stake, with nothing on the page to say so.
    The figures stay the manager's; the period says what is left out.
    Piramal Finance itself has since been valued at Piramal Enterprises'
    last close until it lists (holiday_nav.Inputs.standin), so that period
    now ends on a price repeated from 22-Sep rather than on nothing -- still
    not a price it traded at, and the period says that instead.

    Since Dec-2026 (the Saved-format workbook's method) a merger is applied
    only on the new company's first close (corporate_actions), so a period
    that ends before that close never applies it: the old shares stay in the
    fund at their last close, carried past the month a share without a close
    would be rebased because the merger is pending. That is the stand-in's
    price again by another road, and it rests on the same assumption, but the
    merger is no longer among the run's corporate actions, where this looked
    for it -- so for a while no period said so. It is found on the merger
    sheet instead, as the demergers below are: 2023-2024 ends on 30-Nov-2024
    between Deep Energy Resources' merger into Prabha Energy (22-Sep-2024)
    and Prabha's listing (19-Mar-2025), and between Jubilant Industries'
    (3-Oct-2024) and Jubilant Agri's first close (14-Feb-2025)."""
    total = sum(ln.market_value for ln in inp.lines) or 1.0
    weight, name = collections.Counter(), {}
    for ln in inp.lines:
        if ln.isin:
            weight[ln.isin] += ln.market_value / total
            name.setdefault(ln.isin, ln.name)
    out = []
    for ca in applied(inp, kept):
        if ca.action == "Merger" and ca.listed and ca.listed > last:
            carried = ca.new in inp.standin
            out.append((h.STANDIN_MERGERS.get(ca.isin) if carried else name.get(ca.isin, ca.isin), ca.new_name,
                        ca.ex, ca.listed, weight.get(ca.isin, 0.0), "standin" if carried else "nothing"))
    merged = {ca.isin for ca in inp.corporate_actions if ca.action == "Merger"}
    for m in book.mergers:
        old, new = m["old_isin"], (m["new_isin"] or "").strip()
        if m["action"] not in ("Merger", "Demerger") or old not in kept or not new:
            continue
        try:
            eff = dt.date.fromisoformat(m["effective"][:10])
        except ValueError:
            continue
        if not inp.day0 < eff <= last:
            continue
        listed = first_quote(book, new, eff)
        if m["action"] == "Merger" and old not in merged and (listed is None or listed > last):
            out.append((name.get(old, m["company"]), NEW_COMPANY_NAMES.get(new, m["new_company"]), eff, listed,
                        weight.get(old, 0.0), "kept"))
        elif m["action"] == "Demerger" and listed and listed > last:
            out.append((name.get(old, m["company"]), m["new_company"], eff, listed, weight.get(old, 0.0),
                        "nothing"))
    return out


def checks(rows, split, notes, unlisted=(), rebased=()):
    """Plain-words warnings for a run that should not be read at face value.
    rebased: [(name, day, share of the fund the day before)] (rebased_of)."""
    keep, cash, no_price, by_rule, total = split
    out = []
    if min(r["holiday_aum_cr"] for r in rows) < 0:
        out.append("the flows are larger than the fund: holiday net assets go below "
                   "zero, so this result means nothing")
    elif any(abs(r["flow_cr"]) > 0.5 * p["holiday_aum_cr"] for p, r in zip(rows, rows[1:]) if p["holiday_aum_cr"] > 0):
        out.append("a single day's flow is more than half the fund; check that day's flow")
    if total and cash / total > 0.4:
        out.append(f"{cash / total:.0%} in cash on day 0 (a new fund still investing): the edge is mostly "
                   f"that money being invested")
    if total and no_price / total > 0.1:
        out.append(f"{no_price / total:.0%} of day 0 has no price and is spread over the rest")
    if total and by_rule / total < -0.05:
        out.append("short futures hedge spread over the rest by the day-0 rules: the holiday fund is not hedged")
    if any(n.startswith(f"no flow in the flows file on {len(rows) - 1} of") for n in notes):
        out.append("no flows at all in the flows file; taken as 0")
    for parent, company, ex, listed, w, how in unlisted:
        if w < UNLISTED_WARN:
            continue
        when = f"lists only on {listed:%d %b %Y}, after this period ends" if listed else "has not listed yet"
        if how == "standin":
            out.append(f"{company} lists only on {listed:%d %b %Y}, after this period ends, so it is valued at "
                       f"{parent}'s last price here ({w:.1%} of the fund on day 0)")
        elif how == "kept":
            out.append(f"{company} {when}, so {parent} is kept at its last price here, waiting for the merger "
                       f"({w:.1%} of the fund on day 0)")
        else:
            out.append(f"{company} lists only on {listed:%d %b %Y}, after this period ends, so what came from "
                       f"{parent} on {ex:%d %b %Y} counts for nothing here ({w:.1%} of the fund on day 0)")
    for name, day, w in rebased:
        if w >= UNLISTED_WARN:
            out.append(f"{name} had no price for over a month, so on {day:%d %b %Y} it was left out and its "
                       f"{w:.1%} of the fund spread over the rest")
    return "; ".join(out)


def rebased_of(rows, events):
    """[(name, day, share of the fund at the day before's close)] for each
    holiday_nav.Rebased of a run, for checks."""
    before = {b_["date"]: a_["holiday_aum_cr"] for a_, b_ in zip(rows, rows[1:])}
    return [(e.name, e.day, e.cr / before[e.day] if before.get(e.day) else 0.0) for e in events]


# --------------------------------------------------------------------------
# the Summary sheet, as values
# --------------------------------------------------------------------------

def years_of(day0, end):
    """[(label, from, to)]: the period cut at each anniversary of its month
    end (30 Sept), the way the three-period workbook cuts at each 31 March."""
    me = dt.date(day0.year, day0.month, 28) + dt.timedelta(days=4)
    me = me - dt.timedelta(days=me.day)                      # day 0's month end
    cuts = [day0]
    y = me.year + 1
    while True:
        c = dt.date(y, me.month, 28) + dt.timedelta(days=4)
        c = c - dt.timedelta(days=c.day)
        if c >= end:
            break
        cuts.append(c)
        y += 1
    cuts.append(end)
    return [(f"{a:%b-%Y} to {b:%b-%Y}", a, b) for a, b in zip(cuts, cuts[1:])]


SAY_UP = "The manager's trades added value"
# under "Year by year": the same words as the workbook's (holiday_nav_working_xlsx.YEARS_NOTE)
YEARS_NOTE = ("A year runs from the last working day on or before 'From' to the last on or before 'To'. "
              "These years keep the period's day-0 holdings; a one-year period starts from that year's own.")
SAY_DOWN = "Leaving the day-0 holdings alone would have done better"


def multi_year(day0, to):
    """Whether a period is cut into years in the "Year by year" table: one that
    runs past its first anniversary. A one-year period would only repeat its
    own result there."""
    return len(years_of(day0, to)) > 1


def summary_grid(fund, periods):
    """The periods' workbook's Summary sheet (holiday_nav_working_xlsx.
    write_summary_periods), as the values its formulas come to: the result of
    each period, each year within the periods longer than one, and one day
    table a period.

    periods: [(label, day0, rows, to)] with rows from holiday_nav.run and `to`
    the period's last day as cut (cut_of)."""
    grid = collections.defaultdict(dict)
    last = max(rows[-1]["date"] for _, _, rows, _ in periods)
    grid[1][1] = f"Holiday NAV: {fund}, {len(periods)} period{'s' if len(periods) > 1 else ''} to {last:%d-%b-%Y}"
    grid[2][1] = ("Each period starts from the fund's own portfolio on its day 0. The manager's edge is "
                  "the actual NAV's growth less the holiday NAV's.")
    heads = ["Period", "Day 0", "Last day", "NAV on day 0", "Actual NAV, last day", "Holiday NAV, last day",
             "Actual NAV growth", "Holiday NAV growth", "Manager's edge", "What it says"]
    for c, t in enumerate(heads, 1):
        grid[4][c] = t
    for k, (lab, day0, rows, _) in enumerate(periods):
        r0, rl = rows[0], rows[-1]
        a = rl["actual_nav"] / r0["actual_nav"] - 1
        b = rl["holiday_nav"] / r0["holiday_nav"] - 1
        grid[5 + k].update({1: lab, 2: day0, 3: rl["date"], 4: r0["actual_nav"], 5: rl["actual_nav"],
                            6: rl["holiday_nav"], 7: a, 8: b, 9: a - b, 10: SAY_UP if a - b > 0 else SAY_DOWN})
    Y0 = 6 + len(periods)
    grid[Y0][1] = "Year by year"
    for c, t in enumerate(["Period", "Year", "From", "To", "Actual NAV growth", "Holiday NAV growth",
                           "Manager's edge", "What it says"], 1):
        grid[Y0 + 1][c] = t
    row = Y0 + 2
    split = [(lab, day0, rows, to) for lab, day0, rows, to in periods if multi_year(day0, to)]
    for lab, day0, rows, to_ in split:
        ds = [r["date"] for r in rows]

        def at(d, key, rows=rows, ds=ds):
            return rows[bisect.bisect_right(ds, d) - 1][key]
        for ylab, frm, to in years_of(day0, to_):
            a = at(to, "actual_nav") / at(frm, "actual_nav") - 1
            b = at(to, "holiday_nav") / at(frm, "holiday_nav") - 1
            grid[row].update({1: lab, 2: ylab, 3: frm, 4: to, 5: a, 6: b, 7: a - b,
                              8: SAY_UP if a - b > 0 else SAY_DOWN})
            row += 1
    grid[row][1] = YEARS_NOTE
    T0 = Y0 + 2 + sum(len(years_of(d0, to)) for _, d0, _, to in split) + 3
    for k, (lab, day0, rows, _) in enumerate(periods):
        c = 1 + 6 * k
        grid[T0][c] = f"{lab}, from {day0:%d-%b-%Y}"
        for off, t in enumerate(["Day", "Date", "Holiday NAV", "Actual NAV", "Manager's edge"]):
            grid[T0 + 1][c + off] = t
        h0, a0 = rows[0]["holiday_nav"], rows[0]["actual_nav"]
        for i, r in enumerate(rows):
            grid[T0 + 2 + i].update({c: i, c + 1: r["date"], c + 2: r["holiday_nav"], c + 3: r["actual_nav"],
                                     c + 4: (r["actual_nav"] / a0 - 1) - (r["holiday_nav"] / h0 - 1)})
    return grid


def write_grid(grid, path):
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        for r in range(1, max(grid) + 1):
            line = grid.get(r, {})
            width = max(line) if line else 0
            w.writerow([_cell(line.get(c)) for c in range(1, width + 1)])


def _cell(v):
    if isinstance(v, dt.date):
        return v.isoformat()
    return "" if v is None else v


def safe(name):
    return re.sub(r"[^\w&().,' -]+", "_", name).strip()


# --------------------------------------------------------------------------
# one fund as the full workbook (to check the CSV against the formulas)
# --------------------------------------------------------------------------

def ca_text(book, ca):
    """The Corporate Actions sheet's row for one batch action
    (holiday_nav_working_xlsx.prepare's ca_info)."""
    m = next((m for m in book.mergers if m["old_isin"] == ca.isin and (m["new_isin"] or None) == ca.new), None)
    said = f"{m['new_shares']} {NEW_COMPANY_NAMES.get(ca.new, m['new_company'])} for every {m['old_shares']} held"
    if ca.action == "Demerger":
        ex = dt.date.fromisoformat(m["effective"])
        return dict(company=m["company"], announced=said, ex_date=ex.isoformat(),
                    listed=ca.listed.isoformat() if ca.listed else "")
    return dict(company=m["company"], announced=said, ex_date=m["effective"],
                listed=ca.listed.isoformat() if ca.listed else "")


def workbook_parts(book, scheme_isin, end=END):
    """[(period key, h.Inputs, Portfolio rows, flow sources, corporate-action
    texts)] for each period of one fund: what holiday_nav_working_xlsx.prepare
    takes besides the dates (each period's last day is cut_of(key, end)).
    Split from workbook() so the Holiday NAV tile can carry exactly these to
    the reader's browser (holiday_nav_bundle) and build the same workbook
    there."""
    parts = []
    for period in PERIODS:
        try:
            inp, rows, _ = inputs_for(book, scheme_isin, period, end)
        except LookupError:
            continue
        port = [dict(scheme=r["scheme"], asset=r["asset"], kind=r["kind"], name=r["name"],
                     isin=r["isin"] or book.fixes.get(r["name"]), mcap=r["mcap"] or None,
                     shares=num(r["shares"]), mv=num(r["mv"]) or 0.0, aum=num(r["aum"]),
                     weight=num(r["weight"]), month=int(float(r["month"])) if r["month"] else None)
                for r in rows]
        # to the fund's end, not the period's: the workbook's Flows sheet takes
        # its source column from the first period alone (holiday_nav_working_
        # xlsx.write_book), and a fund whose first period is a single year
        # (Sept'24 its first portfolio) would lose the text past that year
        if manager_flows_of(book, inp.fund, scheme_isin, end)[0] is not None:
            src = {d: "daily, 'Flows' sheet of the manager's Kotak Flexi workbook (a blank day is 0)"
                   for d in h.run_days(inp, end) if d <= (book.manager_flows_until or end)}
        else:
            src = {d: "daily, 'Equity_NAV_AUM_Netflow.xlsx' (AUM Netflow sheet)"
                   for d in book.flow_days.get(scheme_isin, ())}
        info = {(ca.isin, ca.action, ca.ex.isoformat()): ca_text(book, ca) for ca in inp.corporate_actions}
        parts.append((period.key, inp, port, src, info))
    return parts


def write_workbook(parts, out, end=END):
    """The periods' workbook (holiday_nav_working_xlsx.write_book) from
    workbook_parts: every figure a formula, the Summary the one the CSV writes
    as values. Needs nothing but its arguments -- no Book, no file -- which is
    what lets it run in a browser."""
    import holiday_nav_working_xlsx as wx
    runs = []
    for key, inp, port, src, info in parts:
        cut = cut_of(key, end)
        r = wx.prepare(inp.fund, inp.day0, cut, merger_effective=True, file_prices=True, manager_method=True,
                       inp=inp, port=port, src=src, ca_info=info)
        r.label = key
        r.split_years = multi_year(inp.day0, cut)          # summary_grid's "Year by year" rows
        r.sheet = f"{key} {inp.day0:%b%y}-{cut:%b%y}"
        # by period, not by day 0: 2023-2026 and 2023-2024 start from the same
        # portfolio on the same day, and two sheets cannot share a name
        r.pf = f"Portfolio {key}"
        runs.append(r)
    wx.write_book(runs, out, periods=True)      # one-period funds too (write_book)
    return runs


def workbook(book, scheme_isin, out, end=END):
    """One fund's workbook of all its periods, to check the CSV against the formulas."""
    return write_workbook(workbook_parts(book, scheme_isin, end), out, end)


# --------------------------------------------------------------------------
# the batch
# --------------------------------------------------------------------------

_BOOK = None
_END = END                                   # the batch's end date, for the pool's workers (compute)


def _one(job):
    scheme_isin, key = job
    try:
        inp, rows, notes = inputs_for(_BOOK, scheme_isin, key, _END)
        events = []
        out, run_notes = h.run(inp, end=cut_of(key, _END), rebased=events)
    except Exception as e:                                   # noqa: BLE001
        return job, None, None, [f"{type(e).__name__}: {e}"]
    split, kept = day0_split(inp)
    days = [r["date"] for r in out[1:]]
    acts = [dict(dataclasses.asdict(ca), ex=ca.ex.isoformat(),
                 run_day=next((d for d in days if d >= ca.ex), ca.ex).isoformat())
            for ca in applied(inp, kept)]
    unlisted = unlisted_at_end(_BOOK, inp, kept, out[-1]["date"])
    return job, (inp.fund, inp.day0, out, split,
                 checks(out, split, notes + run_notes, unlisted, rebased_of(out, events))), acts, notes + run_notes


def jobs_for(book, funds=None):
    isins = sorted({i for (_, i) in book.portfolios})
    if funds:
        want = set()
        for f in funds:
            f2 = f.lower()
            want |= {i for i in isins if i.lower() == f2 or
                     any(f2 in r["scheme"].lower() for s in SHEETS for r in book.portfolios.get((s, i), [])[:1])}
        isins = sorted(want)
    return [(i, p.key) for i in isins for p in PERIODS if (p.sheet, i) in book.portfolios]


def compute(book=None, funds=None, jobs=8, end=END):
    """[(job, result, actions, notes)] for every fund-period (_one; a job is
    (fund ISIN, period key)), on `book` (load_book() if None) to `end`. The pool forks, so the workers
    share the book the parent loaded rather than each reading it again."""
    global _BOOK, _END
    _BOOK, _END = book or load_book(), end
    todo = jobs_for(_BOOK, funds)
    print(f"{len(todo)} fund-periods for {len({i for i, _ in todo})} funds", file=sys.stderr)
    if jobs > 1:
        import multiprocessing as mp
        with mp.get_context("fork").Pool(jobs) as pool:
            return pool.map(_one, todo, chunksize=4)
    return [_one(j) for j in todo]


def run_batch(funds=None, jobs=8, out=OUT):
    results = compute(funds=funds, jobs=jobs)
    by_fund = collections.defaultdict(list)
    for job, res, acts, notes in results:
        by_fund[job[0]].append((job[1], res, acts, notes))
    os.makedirs(os.path.join(out, "Summary"), exist_ok=True)
    overview, skipped, actions, notes_out = [], [], [], []
    for isin, items in sorted(by_fund.items()):
        periods = []
        fund = None
        order = [p.key for p in PERIODS]
        for key, res, acts, notes in sorted(items, key=lambda x: order.index(x[0])):
            name = (_BOOK.portfolios[(PERIOD[key].sheet, isin)][0]["scheme"])
            fund = fund or name
            for n in notes:
                notes_out.append([name, isin, key, n])
            if res is None:
                skipped.append([name, isin, key, "; ".join(notes)])
                continue
            scheme, day0, rows, split, check = res
            keep, cash, no_price, by_rule, total = split
            lab = key
            periods.append((lab, day0, rows, cut_of(key, END)))
            for a in acts:
                actions.append([name, isin, key, a["action"], a["isin"], a["new"], a["new_name"], a["ex"],
                                a["run_day"], a["new_per_old"]])
            r0, rl = rows[0], rows[-1]
            ag = rl["actual_nav"] / r0["actual_nav"] - 1
            hg = rl["holiday_nav"] / r0["holiday_nav"] - 1
            overview.append([name, isin, lab, day0.isoformat(), rl["date"].isoformat(), len(rows) - 1,
                             r0["actual_nav"], rl["actual_nav"], rl["holiday_nav"], ag, hg, (ag - hg) * 100,
                             cash / total, no_price / total, by_rule / total, check])
        if periods:
            write_grid(summary_grid(fund, periods), os.path.join(out, "Summary", f"{safe(fund)} - Summary.csv"))
        # each period day by day, in the daily CSV the single-fund runs write
        # (holiday_nav_csv.write_daily): Daily/<period>/<fund>_Sep23-Sep26 - daily.csv
        for lab, day0, rows, to in periods:
            folder = os.path.join(out, "Daily", lab)
            os.makedirs(folder, exist_ok=True)
            hcsv.write_daily(rows, os.path.join(folder, f"{safe(fund)}_{day0:%b%y}-{to:%b%y} - daily.csv"))
    with open(os.path.join(out, "All funds - results.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["Fund", "Fund ISIN", "Period", "Day 0", "Last day", "Days run", "NAV on day 0",
                    "Actual NAV, last day", "Holiday NAV, last day", "Actual NAV growth", "Holiday NAV growth",
                    "Manager's edge (pts)", "Cash on day 0", "No price on day 0 (spread over the rest)",
                    "Spread over the rest by the day-0 rules (futures etc.)", "Check"])
        w.writerows(overview)
    with open(os.path.join(out, "Not run.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["Fund", "Fund ISIN", "Period", "Why"])
        w.writerows(skipped)
    with open(os.path.join(out, "Corporate actions applied.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["Fund", "Fund ISIN", "Period", "Action", "Company ISIN", "New company ISIN", "New company",
                    "Date", "Run day it lands on", "New shares per share"])
        w.writerows(actions)
    with open(os.path.join(out, "Notes.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["Fund", "Fund ISIN", "Period", "Note"])
        w.writerows(notes_out)
    print(f"{len(overview)} runs, {len(skipped)} not run -> {os.path.relpath(out)}", file=sys.stderr)
    return overview, skipped


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("extract")
    e.add_argument("portfolio_selection")
    e.add_argument("nav_flows")
    e.add_argument("merger_demerger")
    e.add_argument("nse_json")
    e.add_argument("prices")
    r = sub.add_parser("run")
    r.add_argument("--funds", nargs="*")
    r.add_argument("--jobs", type=int, default=8)
    r.add_argument("--out", default=OUT)
    x = sub.add_parser("extract-expense", help="the ACE MF expense-ratio export -> batch/expense-ratio.csv")
    x.add_argument("xlsx")
    xd = sub.add_parser("extract-dividends", help="Holiday NAV Dividend.xlsx (all or some weeks) -> dividends-hnav.csv, "
                                                  "for the ex-dates it covers")
    xd.add_argument("xlsx")
    mf = sub.add_parser("extract-manager-flows", help="the manager's workbook's Flows sheet -> batch/manager-flows.csv.gz")
    mf.add_argument("xlsx")
    xs = sub.add_parser("extract-nav-flows-extra", help="NAVs and flows of funds the main file lacks (NAV and "
                                                         "'Net flow' sheets) -> batch/fund-nav-flows-extra.csv.gz")
    xs.add_argument("xlsx")
    w = sub.add_parser("workbook", help="one fund's full workbook of all its periods (formulas), to check the CSV")
    w.add_argument("fund_isin")
    w.add_argument("out")
    a = ap.parse_args(argv)
    if a.cmd == "extract-expense":
        extract_expense(a.xlsx)
    elif a.cmd == "extract-dividends":
        extract_dividends(a.xlsx)
    elif a.cmd == "extract-manager-flows":
        extract_manager_flows(a.xlsx)
    elif a.cmd == "extract-nav-flows-extra":
        extract_series_extra(a.xlsx)
    elif a.cmd == "workbook":
        workbook(load_book(), a.fund_isin, a.out)
        print(a.out)
    elif a.cmd == "extract":
        extract(a.portfolio_selection, a.nav_flows, a.merger_demerger, a.nse_json)
        extract_prices(a.prices)
        extract_nse_fill()
    else:
        run_batch(a.funds, a.jobs, a.out)


if __name__ == "__main__":
    main()
