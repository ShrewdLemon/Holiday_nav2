"""Holiday NAV in the manager's own layout: the 'Working' sheet, rebuilt.

The manager's workbook (Holiday_NAV_HDFC Flexi_-new.xlsx) lays the calculation
out as one 20-column block per day, side by side: a header with the day's flow,
expense, dividends, units, net assets, growth factor and holiday NAV, and under
it one row per holding -- holding %, shares, dividend, the flow's share, shares
bought, total shares, price, market value, residual, final market value,
closing holding %. Analysts read it across, a day at a time. This writes that
layout again, with every figure after the inputs a formula, for any fund and
period the inputs cover.

Same layout, not the same mistakes. The manager's sheet showed #N/A from its
first block because its ISIN column held the FUND's ISIN; here column E is the
stock's (PD_Company ISIN no). Beyond that, the block computes what
holiday_nav.py computes, and build() is checked against it day by day:

  * The holiday NAV keeps the manager's own formula -- yesterday's NAV x
    (net assets - today's flow) / yesterday's net assets -- which is exactly
    the engine's (net assets - flow) / yesterday's units, because units x NAV
    = net assets holds every day by construction.
  * New units are the day's net flow after expense and dividends / holiday
    NAV, as the manager's sheet has them (asked for, Oct-2026; until then
    they were the flow alone). Units do not feed the holiday NAV -- that is
    yesterday's NAV x the day's growth factor -- so the NAV is unchanged by
    this; but units x NAV is then no longer net assets, since the expense is
    taken out of both and dividends add to both.
  * Holding % (S) is each holding's share of the fund at YESTERDAY's close
    (the previous block's last column), as the manager's sheet has it (asked
    for, Oct-2026; until then it was today's prices before the flow). It
    nudges the portfolio back toward yesterday's weights a little each day a
    flow comes in -- holiday_nav.Assumptions.weights.
  * Fees and cash interest run per calendar day since the last block (the
    manager's: one day's worth a block, ~250 a year), dividends land on each
    month's last working day, shares are bought whole with INT (floor) so an
    outflow's leftover is never negative -- or, on the manager's method
    (holiday_nav.Inputs.shares_rounding = "down"), with ROUNDDOWN, toward
    zero, as the manager's sheet does -- and the leftover (AB) goes to cash.
    Everything in cash that day -- yesterday's, today's share of the flow,
    today's leftovers -- grows by the day's factor: (T + W + AB) x Z.

Excel stops at 16,384 columns and a day is 20 of them, so a run longer than
~800 days cannot sit on one sheet (the manager's used 16,370 for 818 days).
One Working sheet per financial year: each starts with a brought-forward area
in A:K holding the previous sheet's closing position, so every block -- the
first on a sheet included -- reads its yesterday from the same place.

Several periods in one workbook (build_periods, --periods; asked for, Oct-2026:
three years 2023-26, two years 2024-26, one year 2025-26; the batch's since
late Oct-2026: 2023-2026, 2023-2024, 2024-2025, 2025-2026, which end on
different dates): each period is run from its own day-0 portfolio and gets
one Working sheet and one Portfolio sheet, named by the period; Price,
Dividend, Corporate Actions, Flows and NAVs are shared, since every lookup
into them is by ISIN and date, and each holds the union of the periods'.

Written in openpyxl's write-only mode: ~800k formulas would otherwise mean a
cell object each, held in memory until save.

Run:  python pipeline/holiday_nav_working_xlsx.py --day0 2023-03-31 --end 2026-07-31
      python pipeline/holiday_nav_working_xlsx.py --periods 2023-03-31,2024-03-31,2025-03-31 \
             --end 2026-03-31 --merger-effective --file-prices --manager-method
"""
import argparse
import calendar
import csv
import datetime as dt
import os
import sys
from types import SimpleNamespace

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.chart import LineChart, Reference, ScatterChart, Series
from openpyxl.chart.marker import Marker
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import holiday_nav as h                                       # noqa: E402

FONT = "Arial"
F = {k: Font(name=FONT, size=10, color=c, bold=b) for k, (c, b) in {
    "in": ("0000FF", False), "link": ("008000", False), "calc": ("000000", False),
    "label": ("000000", True), "key": ("000000", True), "note": ("666666", False),
    "title": ("000000", True)}.items()}
F["title"] = Font(name=FONT, size=13, bold=True)
HEAD = PatternFill("solid", fgColor="DDE4EE")
YELLOW = PatternFill("solid", fgColor="FFFF00")
DAY0 = PatternFill("solid", fgColor="F2F2F2")
WRAP = Alignment(wrap_text=True, vertical="top")

N_DATE, N_NAV, N_CR, N_SH, N_PX = "dd-mmm-yyyy", "#,##0.0000", "#,##0.00;(#,##0.00);-", \
    "#,##0;(#,##0);-", "#,##0.00"
N_PCT, N_RET, N_W, N_FAC = "0.00%", "+0.00%;-0.00%;0.00%", "0.0000", "0.000000000"

CR = "Inputs!$B$7"
CASH_RATE = "Inputs!$B$6"
R0 = 18                       # first holding row on a Working sheet (as the manager's)
BW = 20                       # columns per day block
B0 = 13                       # the first block starts at M, as the manager's


def fy_of(d):
    y = d.year + (1 if d.month >= 4 else 0)
    return f"FY{(y - 1) % 100:02d}-{y % 100:02d}"


class Sheet:
    """Cells keyed (row, col), flushed in order to a write-only worksheet."""

    def __init__(self, wb, title):
        self.ws = wb.create_sheet(title)
        self.cells = {}
        self.title = title

    def put(self, row, col, value, style="calc", fmt=None, fill=None, comment=None, wrap=False):
        c = WriteOnlyCell(self.ws, value=value)
        c.font = F[style]
        if fmt:
            c.number_format = fmt
        if fill:
            c.fill = fill
        if wrap:
            c.alignment = WRAP
        if comment:
            c.comment = Comment(comment, "ARWL", width=300, height=110)
        self.cells[(row, col)] = c

    def flush(self):
        rows = {}
        for (r, c), cell in self.cells.items():
            rows.setdefault(r, {})[c] = cell
        last = max(rows) if rows else 0
        for r in range(1, last + 1):
            line = rows.get(r, {})
            width = max(line) if line else 0
            self.ws.append([line.get(c) for c in range(1, width + 1)])


def q(name):
    return f"'{name}'"


# --------------------------------------------------------------------------
# Inputs
# --------------------------------------------------------------------------

def load_portfolio_rows(fund, day0):
    """The fund's disclosed lines with every column the manager's sheet shows."""
    import openpyxl
    want = day0.year * 100 + day0.month
    fixes = h.isin_fixes()
    wb = openpyxl.load_workbook(os.path.join(h.DATA, "portfolio hn.xlsx"),
                                read_only=True, data_only=True)
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        hd = {str(v).strip(): i for i, v in enumerate(next(it)) if v is not None}
        out = [dict(scheme=r[hd["Scheme Name"]], asset=r[hd["PD_Instrument Asset"]],
                    kind=r[hd["PD_Instrument Asset type"]] or "",
                    name=r[hd["PD_Instrument Name"]],
                    isin=r[hd["PD_Company ISIN no"]] or fixes.get(r[hd["PD_Instrument Name"]]),
                    mcap=r[hd["PD_Instrument SEBI Mcap Type"]], shares=r[hd["PD_No of Shares"]],
                    mv=float(r[hd["PD_Market Value"]] or 0.0), aum=r[hd["PD_Scheme AUM"]],
                    weight=r[hd["PD_Holding (%)"]], month=r[hd["PD_Month End"]])
               for r in it if r[hd["Scheme Name"]] == fund and r[hd["PD_Month End"]] == want]
        if out:
            return out
    raise ValueError(f"no holdings for {fund} at {want}")


def flow_sources(fund):
    src = {}
    with open(os.path.join(h.DATA, "fund-series.csv"), newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            if r["fund"] == fund:
                # the rows that carry a reference holiday NAV came from the
                # workbook's 'IT summary' sheet; the rest from its 'Flows' sheet
                sheet = "IT summary" if r.get("reference_holiday_nav") else "Flows"
                src[dt.date.fromisoformat(r["date"])] = f"daily, manager's workbook ('{sheet}' sheet)"
    extra = os.path.join(h.DATA, "fund-series-extra.csv")
    if os.path.exists(extra):
        with open(extra, newline="", encoding="utf-8") as fh:
            for r in csv.DictReader(fh):
                d = dt.date.fromisoformat(r["date"])
                if r["fund"] == fund and d not in src and r.get("flow_source") != "NAV only":
                    src[d] = r.get("flow_source") or ""
    return src


# --------------------------------------------------------------------------

# What the Price sheet says its closes are. Both are Morningstar exports and
# both are adjusted for splits and bonuses up to the day they were exported,
# so a 2023 price can differ between them by exactly a later corporate action.
PRICE_SOURCE = {
    "workbook": "Morningstar closes.",
    "allstocks": "Closes from 'All stocks prices HH (1).xlsx' (Morningstar, NSE where listed).",
    "nse": "NSE's actual daily closes (bhavcopy), the prices shares really traded at.",
    "hnav": "Closes from 'Holiday NAV Prices.xlsx'. The file states every price in today's shares, "
            "so a close before a split or bonus is shown as the file's number x that split or bonus "
            "(Corporate Actions sheet), which is the price the shares traded at that day.",
}


def prepare(fund, day0, end, prices="hnav", merged_from_day0=False, merger_effective=False,
            file_prices=False, manager_method=False, inp=None, port=None, src=None, ca_info=None):
    """One period of the workbook: the engine's inputs for it, its run days
    and flows, and the rows its Portfolio and Working sheets show.

    inp, port, src, ca_info: a run whose inputs come from elsewhere
    (holiday_nav_batch.workbook: the manager's portfolio selection, its
    NAV / flows file and merger sheet) -- the h.Inputs, the Portfolio sheet's
    rows (load_portfolio_rows' keys), where each day's flow comes from, and
    the Corporate Actions sheet's text for each action ({(isin, action,
    ex-date): {company, announced, ex_date, listed}})."""
    if inp is None:
        inp, _ = h.load_inputs(fund, day0, prices=prices, merged_from_day0=merged_from_day0,
                               merger_effective=merger_effective, file_prices=file_prices,
                               manager_method=manager_method)
    r = SimpleNamespace(fund=fund, day0=day0, end=end, inp=inp, prices=prices,
                        merger_effective=merger_effective, fp=inp.file_prices,
                        mm=inp.manager_method,           # copies the manager's workbook (holiday_nav.load_inputs)
                        # ROUNDDOWN for the day's shares, whole shares on day 0
                        # (holiday_nav.Inputs.shares_rounding, day0_whole_shares)
                        down=inp.shares_rounding == "down", whole0=inp.day0_whole_shares,
                        # day 0 from the published holdings, cut-off cash counted
                        # twice (holiday_nav.Inputs.day0_published), and the
                        # day-1 ROUNDUP slip (Inputs.day1_roundup)
                        pub0=inp.day0_published, slip=inp.day1_roundup,
                        # whether today's new cash earns today's growth
                        # (holiday_nav.Inputs.new_cash_grows, else the Assumptions')
                        grow_new=(h.Assumptions().new_cash_grows if inp.new_cash_grows is None
                                  else inp.new_cash_grows),
                        # a demerged company in whole shares, taking its share of
                        # the parent's weight on its day (holiday_nav.Inputs.demerger_split)
                        dsplit=inp.demerger_split,
                        # day 1 against the reported AUM (holiday_nav.Inputs.day0_aum)
                        aum0=inp.day0_aum is not None,
                        label=None, sheet=None, pf="Portfolio")
    # run days and flows exactly as the engine has them: a NAV published on a
    # day the market was shut (31-Mar-2025, 31-Mar-2026) is no block, and its
    # flow lands on the next market day (holiday_nav.run_flows)
    r.days = h.run_days(inp, end)
    r.notes = []
    r.flows, r.carried = h.run_flows(inp, r.days, r.notes)
    # the shares the engine rebases after day 0 (holiday_nav.Assumptions.stale)
    # and on which day: which lines are held, and so which go stale, follows
    # from the corporate actions and the earlier rebases as the engine applies
    # them, so the engine's own list is taken rather than worked out again
    r.rebased = []
    if r.days:
        h.run(inp, end=end, rebased=r.rebased)
    r.src = src if src is not None else flow_sources(fund)
    if r.mm and src is None:
        # the manager's method takes the flows the manager's Working sheet
        # used, where it has them (holiday_nav.load_inputs, manager-flows.csv)
        with open(os.path.join(h.DATA, "manager-flows.csv"), newline="", encoding="utf-8") as fh:
            for row in csv.DictReader(fh):
                if row["fund"] == fund:
                    r.src[dt.date.fromisoformat(row["date"])] = \
                        "daily, the manager's Parag Parikh workbook (Working sheet)"
    r.by_ex_date = inp.dividends_by == "ex_date"
    port = [dict(p) for p in port] if port is not None else load_portfolio_rows(fund, day0)
    # a company that later merged away, held as the company it merged into
    # from day 0 (holiday_nav.merge_from_day0): its row becomes that
    # company's, same day-0 value, shares at that company's day-0 close
    for p in port:
        if p["isin"] in inp.day0_swaps:
            ca, p_old, p_new = inp.day0_swaps[p["isin"]]
            p.update(isin=ca.new, shares=p["mv"] * h.CR / p_new,
                     name=f"{ca.new_name} (was {p['name'].split(' - ')[0].rstrip('.')}: merged "
                          f"{ca.ex:%b-%Y}, {ca.new_per_old:g} shares per share)")
    # a company received in a demerger, or in a merger the fund held none
    # of, gets a row of its own, empty until its ex-date (Corporate Actions)
    acts = inp.corporate_actions
    if ca_info is None:
        ca_info = {}
        if acts:
            with open(os.path.join(h.DATA, "corporate-actions.csv"), newline="", encoding="utf-8") as fh:
                ca_info = {(row["isin"], row["action"], row["ex_date"]): row for row in csv.DictReader(fh)}
    by_isin0 = {p["isin"]: p for p in port if p["isin"]}
    r.held0 = set(by_isin0)                                   # the day-0 portfolio's ISINs
    child_ex, received, gone_from = {}, {}, {}
    for ca in acts:
        if ca.action == "Merger":
            gone_from[ca.isin] = ca.ex
        if ca.action in ("Demerger", "Merger") and ca.new not in by_isin0 and ca.new not in child_ex:
            # the company it comes from: a day-0 line, or one an earlier
            # action handed over (a DVR's ordinary shares, then their demerger)
            orig = by_isin0[ca.isin]
            how = "demerger" if ca.action == "Demerger" else "merger"
            port.append(dict(scheme=orig["scheme"], asset=orig["asset"], kind=orig["kind"],
                             name=f"{ca.new_name} (from the {orig['name'].split(' - ')[0].rstrip('.')} {how}, "
                                  f"{ca.ex:%d-%b-%Y})",
                             isin=ca.new, mcap=None, shares=0, mv=0.0, aum=orig["aum"], weight=0.0,
                             month=orig["month"]))
            child_ex[ca.new] = ca.ex
            received[ca.new] = f"from {how}"
            by_isin0[ca.new] = port[-1]
    r.port, r.acts, r.ca_info = port, acts, ca_info
    r.child_ex, r.received, r.gone_from = child_ex, received, gone_from
    r.sec_rows = [p for p in port if p["isin"]]               # rows in the Working blocks
    kept0, _ = h.opening_book(inp, [])
    r.first_row = next((ln.isin for ln in inp.lines if ln.isin in kept0), None)   # the slip spares it
    r.priced = [p["isin"] for p in r.sec_rows if p["isin"] in inp.prices]
    r.has_hdfc_ltd = any(p["isin"] == "INE001A01036" for p in r.sec_rows)
    r.has_overseas = any(p["kind"] == "Overseas Equities" for p in port)
    r.daily_sheets = sorted({v.split("'")[1] for v in r.src.values() if v.startswith("daily")})
    r.all_days = [day0] + r.days
    return r


def build(fund, day0, end, out, prices="hnav", merged_from_day0=False, merger_effective=False,
          file_prices=False, manager_method=False):
    """One period, its Working sheets one financial year each."""
    run = prepare(fund, day0, end, prices, merged_from_day0, merger_effective, file_prices,
                  manager_method)
    write_book([run], out)
    return run.block_of, run.days


def build_periods(fund, day0s, end, out, prices="hnav", merged_from_day0=False,
                  merger_effective=False, file_prices=False, manager_method=False):
    """Several periods to the same last day in one workbook, each on a
    Working sheet of its own and from its own day-0 portfolio (asked for,
    Oct-2026: three years 2023-26, two years 2024-26, one year 2025-26).

    Each period is the run holiday_nav.run gives for its day 0 -- a two-year
    run is NOT the three-year run's last two years: it starts again from the
    portfolio the fund held on 31-Mar-2024, at that day's NAV. The Price,
    Dividend, Flows, NAVs and Corporate Actions sheets are shared: each is
    looked up by ISIN and date, so one table serves every period. A period
    is one sheet, not one per financial year, so it must fit Excel's 16,384
    columns (~818 days); write_book raises if not."""
    runs = [prepare(fund, d0, end, prices, merged_from_day0, merger_effective, file_prices,
                    manager_method) for d0 in sorted(day0s)]
    for r in runs:
        n = round((r.end - r.day0).days / 365.25)
        r.label = f"{n} year{'' if n == 1 else 's'}"
        r.sheet = f"{r.label} {r.day0:%b%y}-{r.end:%b%y}"
        r.pf = f"Portfolio {r.day0:%b%y}"
    write_book(runs, out)
    return runs


def write_book(runs, out, periods=None):
    # periods: the several-periods layout (one Working and one Portfolio sheet
    # a period, the Summary of holiday_nav_batch.summary_grid) even for one
    # run -- the batch's workbook has it for every fund, so it ties to the
    # fund's Summary CSV whatever its number of periods. None: by the count.
    multi = len(runs) > 1 if periods is None else periods
    R1 = runs[0]                                  # the earliest day 0
    fund, prices, merger_effective = R1.fund, R1.prices, R1.merger_effective
    fp, mm, by_ex_date = R1.fp, R1.mm, R1.by_ex_date
    if any((r.fund, r.prices, r.fp, r.mm, r.by_ex_date) != (fund, prices, fp, mm, by_ex_date)
           for r in runs):
        raise ValueError("every period in one workbook must be the same fund, built the same way")
    day0 = R1.day0
    end = max(r.end for r in runs)
    days = sorted(set().union(*(r.days for r in runs)))
    all_days = sorted(set().union(*(r.all_days for r in runs)))
    day0s = {r.day0 for r in runs}
    series, rules, expense_ratio = R1.inp.series, R1.inp.rules, R1.inp.expense_ratio
    src = R1.src

    # what the shared sheets hold: every period's, each once. An action, a
    # dividend or a price is the same whichever period holds the company, so
    # the union is exact -- except where a period begins on a day the market
    # was shut, checked below.
    acts, splits_in_prices, port_all = [], [], []
    ca_info, child_ex, gone_from, divs = {}, {}, {}, {}
    for r in runs:
        acts += [ca for ca in r.acts if ca not in acts]
        splits_in_prices += [ca for ca in r.inp.splits_in_prices if ca not in splits_in_prices]
        port_all += r.port
        ca_info.update(r.ca_info)
        # a company one period only receives in a merger or demerger is blank
        # on the shared Price sheet before that day -- unless another period
        # holds it from its own day 0. Bharti Airtel's ordinary share is what
        # the partly paid one becomes on 6-Feb-2026, so a 2025-2026 that held
        # only the partly paid receives it then; blanking it before then for
        # every period struck it from 2023-2026's and 2023-2024's day 0 too,
        # where it was a holding of its own -- their day-0 rules found no
        # price, left it out and spread its value over the rest, and the
        # working file stopped agreeing with the engine (Invesco India Flexi
        # Cap, 2023-2024: 0.6% by its last day). In the period that receives
        # it the closes before then do nothing: it has no shares to price.
        for k, v in r.child_ex.items():
            if not any(k in r2.held0 for r2 in runs):
                child_ex.setdefault(k, v)
        for k, v in r.gone_from.items():
            gone_from.setdefault(k, v)
    # By ISIN AND date: each period's Inputs carry only the dividends on its own
    # run days, and since Oct-2026 the periods end on different dates
    # (2024-2025 stops where 2025-2026 starts), so one period's dict laid over
    # another's (as dict.update does, company by company) would drop the
    # other's dates -- a company held from Sept'24 on would lose its 2025-26
    # dividends on the shared Dividend sheet, and 2025-2026's holiday NAV with
    # them. A date's figure is the same whichever period carries it.
    for r in runs:
        for isin, by_day in r.inp.dividends.items():
            divs.setdefault(isin, {}).update(by_day)
    if multi:
        acts.sort(key=lambda ca: ca.ex)
    # the Flows sheet is one column: a shut day's flow booked on the next
    # market day (the corrected method) belongs to a period only if the shut
    # day is after its day 0, so two periods can disagree on that next day
    flows, carried = {}, {}
    for r in runs:
        for d, f in r.flows.items():
            if d in flows and abs(flows[d] - f) > 1e-9:
                raise ValueError(f"{d}: the periods' flows differ ({flows[d]} / {f}); "
                                 f"build them as separate workbooks")
            flows[d] = f
        for d, c in r.carried.items():
            carried.setdefault(d, c)
    # likewise the Dividend sheet's first column of a later period: it holds
    # what went ex since the run day before it, which can be before that
    # period's day 0 (31-Mar-2024 was a Sunday; the run day before was the 28th)
    for r in (runs[1:] if by_ex_date else []):
        lo = max((d for d in days if d < r.days[0]), default=r.day0)
        for p in r.sec_rows:
            if any(lo < ex <= r.day0 for ex in r.inp.dividends.get(p["isin"], {})):
                raise ValueError(f"{p['name']}: a dividend between {lo} and {r.day0} would be paid "
                                 f"in the {r.label} run; build it as a separate workbook")
    has_overseas = any(r.has_overseas for r in runs)
    for k, r in enumerate(runs):
        r.day0_ref = "Inputs!$B$5" if k == 0 else f"Inputs!$B${8 + k}"

    # "Holiday NAV Prices.xlsx" is restated for splits and bonuses and the
    # engine multiplies each close back (holiday_nav.load_prices restore=).
    # The Price sheet shows the same thing as a formula -- the file's number
    # x the Corporate Actions multiplier(s) still to come -- so every price
    # can be checked against the file AND the ratio is a live input. A
    # Corporate Actions row is 4 + the action's place in `acts`.
    restored = prices == "hnav"
    split_rows = {}
    for k, ca in enumerate(acts):
        if ca.action in ("Split", "Bonus"):
            split_rows.setdefault(ca.isin, []).append((ca, 4 + k))

    def as_cell(isin, p, when):
        if p is None or not restored or isin not in split_rows:
            return p
        later = [(ca, row) for ca, row in split_rows[isin] if ca.ex > when]
        if not later:
            return p
        raw = p
        for ca, _ in later:
            raw /= ca.multiplier
        raw = f"{round(raw, 6):.6f}".rstrip("0").rstrip(".")
        return "=" + raw + "".join(f"*{q('Corporate Actions')}!$F${row}" for _, row in later)

    # a company received in a demerger -- or in a merger, before it has
    # listed (Piramal Finance, holiday_nav.run) -- has no price until it lists
    demerged = {ca.new for ca in acts if ca.action in ("Demerger", "Merger")}
    books = {}

    def book(isin):
        if isin not in books:
            books[isin] = next((r.inp.prices for r in runs if isin in r.inp.prices), R1.inp.prices)
        return books[isin]

    first_close_back = R1.inp.strike_unlisted_at_first_close
    # merged into before it listed (holiday_nav.Inputs.standin: Piramal
    # Finance): the old company's close repeated until its own first one
    standin = {}
    for r in runs:
        standin.update(r.inp.standin)

    def standin_names(isin):
        """(new company, old company, the new one's first close) for the notes."""
        new = next((ca.new_name for ca in acts if ca.new == isin), None) or next(
            (p["name"].split(" - ")[0].rstrip(".") for p in port_all if p["isin"] == isin), isin)
        old = h.STANDIN_MERGERS.get(standin[isin][0], standin[isin][0])
        return new, old, book(isin).first_after(isin, standin[isin][2])[1]

    standin_said = "".join(
        f" {new} has no price of its own until it lists"
        + (f" on {listed:%d-%b-%Y}" if listed else "") + f": until then it is {old}'s last price, repeated."
        for new, old, listed in map(standin_names, sorted(standin)))
    standin_process = "".join(
        f" Except {new}: until it lists it is {old}'s last price, repeated, and none of the day's money "
        f"goes into it; its share goes to the other holdings by their weights."
        for new, old, _ in map(standin_names, sorted(standin)))

    def standin_cell(isin, d):
        """The old company's close on or before `d` / the ratio, as the Price
        sheet shows a close (as_cell); None before the merger took effect."""
        old, ratio, since = standin[isin]
        p, when = book(old).asof(old, d)
        if p is None or d < since:
            return None
        c = as_cell(old, p, when)
        return c / ratio if not isinstance(c, str) else c if ratio == 1 else f"=({c[1:]})/{ratio!r}"

    def px(isin, d, first=False):
        prices_ = book(isin)
        if isin in child_ex and d < child_ex[isin]:
            return None                                       # not yet in existence
        if isin in standin and prices_.asof(isin, d)[0] is None:
            return standin_cell(isin, d)                      # not listed yet: the old company's price
        if isin in demerged and prices_.asof(isin, d)[0] is None:
            return None                                       # not listed yet: no price
        if isin in gone_from and d >= gone_from[isin]:
            return None                                       # merged away
        if not first_close_back and prices_.asof(isin, d)[0] is None:
            return None                                       # not listed yet (Inputs.strike_unlisted_at_first_close)
        if not first_close_back and first:
            p, when = prices_.asof(isin, d)
            return as_cell(isin, p, when) if (d - when).days <= h.LOOKBACK_DAYS else None
        if first:
            p, when = prices_.asof(isin, d)
            if p is not None and (d - when).days <= h.LOOKBACK_DAYS:
                return as_cell(isin, p, when)
            return as_cell(isin, *prices_.first_after(isin, d))
        p, when = prices_.asof(isin, d)
        if p is None:
            p, when = prices_.first_after(isin, d)
        return as_cell(isin, p, when)

    def info_of(ca):
        # a merger moved to its effective date (merger_effective) or a
        # demerger to its listing day (manager_method) is still the csv's
        # row for that company and action
        return ca_info.get((ca.isin, ca.action, ca.ex.isoformat())) or next(
            v for (i, a, _), v in ca_info.items() if i == ca.isin and a == ca.action)

    wb = Workbook(write_only=True)

    # ---------------- Inputs ----------------
    si = Sheet(wb, "Inputs")
    si.put(1, 1, "Inputs", "title")
    items = [("Fund", fund, None, None),
             (f"Day 0, {R1.label}" if multi else "Day 0", day0, N_DATE, None),
             ("Annual growth rate on cash", 0.04, N_PCT, YELLOW),
             ("Rupees in one crore", 10_000_000, "#,##0", None),
             ("Last day of the analysis", end, N_DATE, None)] + \
        [(f"Day 0, {r.label}", r.day0, N_DATE, None) for r in runs[1:]]
    for r, (k, v, fmt, fill) in enumerate(items, start=4):
        si.put(r, 1, k, "label")
        si.put(r, 2, v, "in", fmt, fill)
    si.put(5 + len(items), 1, "Change the yellow cell and every Working sheet recalculates.", "note")
    si.ws.column_dimensions["A"].width = 32
    si.ws.column_dimensions["B"].width = 30

    # ---------------- Day 0 Rules ----------------
    sr = Sheet(wb, "Day 0 Rules")
    sr.put(1, 1, "Day 0 rules: what happens to each kind of holding", "title")
    for c, t in enumerate(["Kind of holding", "Treatment", "Only if it has no price?"], 1):
        sr.put(3, c, t, "label", fill=HEAD)
    rules_ = sorted(rules.items())
    for i, (k, r_) in enumerate(rules_, start=4):
        sr.put(i, 1, k, "in")
        sr.put(i, 2, r_.treatment, "in")
        sr.put(i, 3, "Yes" if r_.only_if_unpriced else "No", "in")
    RL = 3 + len(rules_)
    sr.put(RL + 2, 1, "keep = hold it at its price · cash = count it as cash · rebase = leave "
                      "it out and spread its value over the rest. From 'Day 0 Adjustements "
                      "for Holiday NAV 1.xlsx'.", "note")
    for col, w in zip("ABC", (46, 12, 22)):
        sr.ws.column_dimensions[col].width = w
    RULES = f"{q('Day 0 Rules')}!$A$4:$C${RL}"

    # ---------------- Price ----------------
    sp = Sheet(wb, "Price")
    sp.put(1, 1, "Daily closing price (Rs per share)", "title")
    sp.put(2, 1, ("Closes exactly as in 'Holiday NAV Prices.xlsx', which states every price in "
                  "today's shares, so a split or bonus never moves a price here." if fp
                  else PRICE_SOURCE[prices]) + " A day with no trade carries the last close; a stock "
                 "not yet listed shows its first close. A share with no trade for over a month is left "
                 "out on the Working sheet from that day, unless it has a corporate action due. Market "
                 "holidays don't count, and a share listed outside India is never left out this way."
                 + ((" Overseas shares: the file's closes in rupees, on the same date as the "
                     "Indian closes." if restored else
                     " Overseas shares: Yahoo Finance closes in rupees, at the previous US "
                     "close, as Indian funds value them.") if has_overseas else "")
                 + ((" A company received in a demerger has no price until it lists, so it counts "
                     "for nothing until then. A merged company is blank after its last trading day."
                     if restored else
                     " A company received in a demerger is blank before its ex-date, then at the value "
                     "NSE gave it until it lists (Corporate Actions sheet), then at its own close. A "
                     "merged company is blank after its last trading day.") if acts else "")
                 + standin_said, "note")
    sp.put(3, 1, "Instrument Name", "label", fill=HEAD)
    sp.put(3, 2, "ISIN", "label", fill=HEAD)
    for j, d in enumerate(all_days):
        sp.put(3, 3 + j, d, "label", N_DATE, HEAD)
    by_isin = {}
    for r in reversed(runs):
        by_isin.update({p["isin"]: p for p in r.sec_rows})
    priced = list(R1.priced)
    for r in runs[1:]:
        priced += [i for i in r.priced if i not in priced]
    for i, isin in enumerate(priced, start=4):
        sp.put(i, 1, by_isin[isin]["name"], "in")
        sp.put(i, 2, isin, "in")
        for j, d in enumerate(all_days):
            sp.put(i, 3 + j, px(isin, d, first=(d in day0s)), "in", N_PX)
    PL, PC = 3 + len(priced), L(2 + len(all_days))
    PRICE_DATA = f"Price!$C$4:${PC}${PL}"
    PRICE_ISIN = f"Price!$B$4:$B${PL}"
    PRICE_DATES = f"Price!$C$3:${PC}$3"
    sp.ws.column_dimensions["A"].width = 36
    sp.ws.column_dimensions["B"].width = 14
    sp.ws.freeze_panes = "C4"

    # ---------------- Corporate Actions ----------------
    # One row per split, bonus, demerger or merger of a holding. On its
    # ex-date block the Working sheets change the start-of-day share count by
    # the ratio here: split / bonus x F; demerger: the new company's shares =
    # the parent's x I; merger: the new company's shares = the old's x I and
    # the old company's go to 0. Real shares at actual prices, so nothing
    # else is needed (holiday_nav.CorporateAction).
    act_row, sca = {}, None
    ca_split_rows = {}                                # isin -> [(split, Corporate Actions row)]
    if acts:
        sca = Sheet(wb, "Corporate Actions")
        sca.put(1, 1, "Corporate actions: the number of shares changes at the ratio each was done in", "title")
        # on the manager's files a demerged company has no price until it
        # lists, so the value-until-listing columns are left off
        # file_prices: the ratio as announced in I and, in J, the same ratio
        # in the price file's shares -- I x the new company's later splits
        # and bonuses / the old company's, which are listed under the
        # corporate actions as already in the prices (they move nothing,
        # they only convert). Working sheets use J.
        if fp:
            r0 = 4 + len(acts) + 3
            for k, ca in enumerate(sorted(splits_in_prices, key=lambda c: (c.ex, c.isin))):
                ca_split_rows.setdefault(ca.isin, []).append((ca, r0 + k))
        ch = ["Company", "ISIN", "Action", "Ex-date", "As announced", "Shares multiplied by",
              "New company", "New company ISIN", "New company shares per share held"] + (
              ["Used (the manager's method: as announced, on the price file's shares)",
               "Listed on (credited this day)"] if mm else
              ["In the price file's shares (I x the new company's later splits / the old one's)",
               "Listed on (no price before this)"] if fp else
              ["Listed on (no price before this)"] if restored else
              ["Parent NSE close, day before ex-date", "Parent price NSE discovered on ex-date",
               "New company's value per share until it lists", "Listed on"])
        for c, t in enumerate(ch, 1):
            sca.put(3, c, t, "label", fill=HEAD, wrap=True)
        for i, ca in enumerate(acts, start=4):
            info = info_of(ca)
            # the block it lands on; none if it is after the last day (the
            # csv runs past a period: LIC's bonus of May-2026, say)
            dx = next((d for d in days if d >= ca.ex), None)
            act_row[ca] = i
            name = next((p["name"] for p in port_all if p["isin"] == ca.isin), info["company"])
            sca.put(i, 1, name, "in")
            sca.put(i, 2, ca.isin, "in")
            sca.put(i, 3, ca.action, "in")
            sca.put(i, 4, dx or ca.ex, "in", N_DATE)
            said = info["announced"] + (
                "" if ca.ex.isoformat() == info["ex_date"] else
                f"; ex-date {dt.date.fromisoformat(info['ex_date']):%d-%b-%Y}, credited on its listing day "
                f"(the manager's method)" if mm and ca.action == "Demerger" else
                f"; effective {ca.ex:%d-%b-%Y}")
            if ca.action == "Merger" and info.get("listed") and ca.new in standin:
                # merged into a company not listed yet, on a stand-in till then
                said += (f"; until it listed on {dt.date.fromisoformat(info['listed']):%d-%b-%Y}, valued at "
                         f"{standin_names(ca.new)[1]}'s last price")
            elif ca.action == "Merger" and info.get("listed"):
                # merged into a company not listed yet: worth nothing till then
                said += f"; no price until it listed on {dt.date.fromisoformat(info['listed']):%d-%b-%Y}"
            sca.put(i, 5, said, "in")
            if ca.action in ("Split", "Bonus"):
                sca.put(i, 6, ca.multiplier, "in", "0.####")
            else:
                sca.put(i, 7, ca.new_name, "in")
                sca.put(i, 8, ca.new, "in")
                sca.put(i, 9, ca.announced_per_old if fp else ca.new_per_old, "in", "0.####")
            if mm:
                sca.put(i, 10, f"=I{i}", "calc", "0.####")
                if ca.action == "Demerger":
                    sca.put(i, 11, dt.date.fromisoformat(info["listed"]), "in", N_DATE)
            elif fp:
                f = f"=I{i}" + "".join(f"*F{r}" for c2, r in ca_split_rows.get(ca.new, []) if c2.ex > ca.ex) \
                    + "".join(f"/F{r}" for c2, r in ca_split_rows.get(ca.isin, []) if c2.ex > ca.ex)
                sca.put(i, 10, f, "calc", "0.####")
                if ca.action == "Demerger":
                    sca.put(i, 11, dt.date.fromisoformat(info["listed"]), "in", N_DATE)
            elif ca.action == "Demerger" and restored:
                sca.put(i, 10, dt.date.fromisoformat(info["listed"]), "in", N_DATE)
            elif ca.action == "Demerger":
                sca.put(i, 10, float(info["parent_close_before"]), "in", N_PX)
                sca.put(i, 11, float(info["parent_price_discovered"]), "in", N_PX)
                sca.put(i, 12, f"=(J{i}-K{i})/I{i}", "calc", N_PX)
                sca.put(i, 13, dt.date.fromisoformat(info["listed"]), "in", N_DATE)
        if fp and ca_split_rows:
            r0 = 4 + len(acts) + 2
            sca.put(r0, 1, "Splits and bonuses already in the price file's prices: they change no share "
                           "count; they only put the ratios above and the dividends into the file's shares",
                    "label")
            for isin, lst in ca_split_rows.items():
                for ca, r in lst:
                    nm = next((p["name"] for p in port_all if p["isin"] == isin), isin)
                    sca.put(r, 1, nm, "in")
                    sca.put(r, 2, isin, "in")
                    sca.put(r, 3, ca.action, "in")
                    sca.put(r, 4, ca.ex, "in", N_DATE)
                    sca.put(r, 6, ca.multiplier, "in", "0.####")
        note_row = 4 + len(acts) + 3 + sum(len(v) for v in ca_split_rows.values()) + 1 if fp else 5 + len(acts)
        sca.put(note_row, 1, (("The manager's method: prices exactly as in the price file; a merger swaps "
                "at the ratio announced, on the file's shares (column J = I), and a demerged company is "
                "credited on its listing day at the ratio announced. The file's prices are restated for "
                "the splits and bonuses listed above, which this does not allow for.") if mm else
                ("Prices are exactly as in the price file, which already includes every "
                "split and bonus, so those change no share count. A demerger or merger changes the number "
                "of shares on its date at the ratio announced (column I), put into the file's shares "
                "(column J). A company received in a demerger has no price until it lists: its shares "
                "count from the ex-date but are valued at nothing until the listing day.") if fp else
                "Splits and bonuses from NSE's corporate-action records; demerger and "
                "merger ratios as the schemes set them. Shares are the fund's real shares and prices are "
                "the prices shares traded at that day, so a corporate action is only a change in the share "
                "count." + (" The Price sheet multiplies the file's closes by column F for the days before "
                "a split or bonus. A company received in a demerger has no price until it lists: its "
                "shares count from the ex-date but are valued at nothing until the listing day."
                if restored else "")) + standin_said
                + (" None of the day's money goes into it before then; its share goes to the other "
                   "holdings by their weights." if standin_said else ""), "note")
        for c, w in enumerate([40, 14, 10, 11, 40, 10, 34, 14, 12, 14 if fp else 12, 12, 13, 11], 1):
            sca.ws.column_dimensions[L(c)].width = w
    # each period applies its own actions, on its own first block on or after
    # the date (the same day in every period that has it)
    for r in runs:
        r.act_block = {}
        for ca in r.acts:
            dx = next((d for d in r.days if d >= ca.ex), None)
            if dx is not None:
                r.act_block.setdefault(dx, []).append(ca)

    # ---------------- Dividend ----------------
    # by ex-date (the manager's files): one column per run day, holding the
    # dividends that went ex since the run day before it -- an ex-date on a
    # holiday is paid the next market day. Otherwise one column per month.
    months = []
    y, m = day0.year, day0.month
    while (y, m) <= (end.year, end.month):
        months.append(dt.date(y, m, calendar.monthrange(y, m)[1]))
        y, m = (y + (m == 12), 1 if m == 12 else m + 1)
    sd = Sheet(wb, "Dividend")
    sd.put(1, 1, "Dividend per share (Rs), by ex-date" if by_ex_date else
           "Dividend per share (Rs), by month", "title")
    sd.put(2, 1, "Dividends per share exactly as in 'Holiday NAV Dividend.xlsx', paid as declared on the "
                 "price file's shares (the manager's method). A dividend whose ex-date is not a NAV day is "
                 "not paid." if by_ex_date and mm else
                 "Dividends per share exactly as in 'Holiday NAV Dividend.xlsx'. The fund holds the "
                 "price file's shares, which already include later splits and bonuses, so each is divided "
                 "by those (table below; Reliance, Aug-2023: Rs 9 / 2). Paid in on the ex-date, on the "
                 "shares held that morning; an ex-date on a holiday is paid the next working day."
                 if by_ex_date and fp else
                 "Dividends per share as declared, from 'Holiday NAV Dividend.xlsx'. Paid in on the "
                 "ex-date, on the shares held that morning; an ex-date on a holiday is paid the next "
                 "working day." if by_ex_date else
                 "Dividends per share as declared, from 'Holiday NAV Dividend.xlsx', added up by the "
                 "month of their ex-date. Paid in on the month's last working day on the shares held "
                 "then. A blank month has no dividend." if restored else
                 "Monthly dividends from dividend.xlsx, per share held at the time: the file restates "
                 "every dividend to today's shares, so it is multiplied back by the splits and bonuses "
                 "since (Bajaj Finance, Jun-2023: 3.00 x 10 = Rs 30). Paid in on the month's last working "
                 "day. A blank month has no dividend data yet." if acts else
                 "Morningstar monthly dividends. Paid in on the month's last working day "
                 "on the shares held that morning. A blank month has no dividend data yet.", "note")
    sd.put(3, 1, "Instrument Name", "label", fill=HEAD)
    sd.put(3, 2, "ISIN", "label", fill=HEAD)
    div_rows = list(R1.sec_rows)
    seen = {p["isin"] for p in div_rows}
    for r in runs[1:]:
        for p in r.sec_rows:
            if p["isin"] not in seen:
                div_rows.append(p)
                seen.add(p["isin"])
    div_cols = days if by_ex_date else months
    div_fac = {}                                      # (row, col) -> divisor formula
    for j, me in enumerate(div_cols):
        sd.put(3, 3 + j, me, "label", N_DATE, HEAD)
    for i, p in enumerate(div_rows, start=4):
        sd.put(i, 1, p["name"], "in")
        sd.put(i, 2, p["isin"], "in")
        if by_ex_date:
            paid = divs.get(p["isin"], {})
            for j, d in enumerate(days):
                before = days[j - 1] if j else day0
                if fp:
                    # the file's amount as declared; its divisor goes in the
                    # table below (the splits and bonuses after the ex-date).
                    # The manager's method has the declared amounts already
                    # and divides by nothing.
                    hit = [(ex, x) for ex, x in paid.items() if before < ex <= d]
                    v = sum(x if mm else x * h.splits_after(splits_in_prices, p["isin"], ex) for ex, x in hit)
                    if v:
                        sd.put(i, 3 + j, v, "in", "#,##0.00")
                        rows_ = [] if mm else [r for ca, r in ca_split_rows.get(p["isin"], [])
                                               if ca.ex > max(e for e, _ in hit)]
                        if rows_:
                            div_fac[(i, j)] = "=" + "*".join(f"{q('Corporate Actions')}!$F${r}" for r in rows_)
                    continue
                v = sum(x for ex, x in paid.items() if before < ex <= d)
                if v:
                    sd.put(i, 3 + j, v * h.splits_after(acts, p["isin"], d), "in", "#,##0.00")
            continue
        for j, me in enumerate(months):
            v = divs.get(p["isin"], {}).get((me.year, me.month))
            if v:
                run_day = max([d for d in days if (d.year, d.month) == (me.year, me.month)], default=me)
                for ca in acts:
                    if ca.isin == p["isin"] and ca.action in ("Split", "Bonus") and ca.ex > run_day:
                        v *= ca.multiplier
                sd.put(i, 3 + j, v, "in", "#,##0.00")
    DL, DC = 3 + len(div_rows), L(2 + len(div_cols))
    DIV_DATA, DIV_ISIN, DIV_DATES = f"Dividend!$C$4:${DC}${DL}", f"Dividend!$B$4:$B${DL}", \
        f"Dividend!$C$3:${DC}$3"
    DIV_FAC = None
    if fp and by_ex_date and not mm:
        # same rows and columns as the table above: what each dividend is
        # divided by to be per share of the price file (blank = 1)
        F0 = DL + 3
        sd.put(F0 - 1, 1, "Divide the dividend by (splits and bonuses after its ex-date, already in "
                          "the price file's prices; blank = 1)", "label")
        for i, p in enumerate(div_rows, start=F0):
            sd.put(i, 1, p["name"], "in")
            sd.put(i, 2, p["isin"], "in")
        for (i, j), f in div_fac.items():
            sd.put(F0 + (i - 4), 3 + j, f, "calc", "0.####")
        DIV_FAC = f"Dividend!$C${F0}:${DC}${F0 + len(div_rows) - 1}"
    sd.ws.column_dimensions["A"].width = 36
    sd.ws.column_dimensions["B"].width = 14
    sd.ws.freeze_panes = "C4"

    # ---------------- Expense Ratio ----------------
    se = Sheet(wb, "Expense Ratio")
    se.put(1, 1, "Expense ratio, a year", "title")
    se.put(3, 1, "Month end", "label", fill=HEAD)
    se.put(3, 2, "Annual expense ratio", "label", fill=HEAD)
    for i, me in enumerate(months, start=4):
        se.put(i, 1, me, "in", N_DATE)
        v = expense_ratio.get((me.year, me.month))
        earlier = [k for k in expense_ratio if k < (me.year, me.month)]
        if v is None and i == 4 and earlier:
            # the first month has no row above to carry forward -- "=B3" is
            # the header, text, and every NAV after it was #VALUE! -- so it
            # takes the last month published before it, as the engine does
            # (holiday_nav._expense_ratio)
            k = max(earlier)
            se.put(i, 2, expense_ratio[k] / 100, "in", N_PCT,
                   comment=f"Not published for this month: {calendar.month_abbr[k[1]]}-{k[0]}'s, "
                           f"the last before it, is used.")
        elif v is None:
            se.put(i, 2, f"=B{i - 1}", "calc", N_PCT,
                   comment="Not published yet: the month before is carried forward.")
        else:
            se.put(i, 2, v / 100, "in", N_PCT)
    EL = 3 + len(months)
    se.ws.column_dimensions["A"].width = 14
    se.ws.column_dimensions["B"].width = 20
    ER = f"{q('Expense Ratio')}!$A$4:$B${EL}"

    # ---------------- Flows / NAVs ----------------
    sfl = Sheet(wb, "Flows")
    sfl.put(1, 1, "Net flows (Rs crore): money in less money out", "title")
    for c, t in enumerate(["Date", "Net flow (Cr)", "Where it comes from"], 1):
        sfl.put(3, c, t, "label", fill=HEAD)
    for i, d in enumerate(days, start=4):
        sfl.put(i, 1, d, "in", N_DATE)
        sfl.put(i, 2, flows.get(d, 0.0), "in", N_CR)
        how = src.get(d, "") if flows.get(d) else (src.get(d, "") if "none" in src.get(d, "") else "")
        if d in carried:
            how = (how + "; " if how else "") + "includes the flow of " + ", ".join(
                f"{x:%d-%b-%Y}" for x in carried[d]) + " (market shut)"
        sfl.put(i, 3, how, "in")
    sfl.put(len(days) + 5, 1, "Daily flows are today's AUM less yesterday's AUM grown at today's "
                              "NAV. Where only month-end AUM exists, the month's flow is worked "
                              "out the same way and booked on its last working day.", "note")
    sfl.ws.column_dimensions["A"].width = 13
    sfl.ws.column_dimensions["B"].width = 14
    sfl.ws.column_dimensions["C"].width = 46
    FLOWS = f"Flows!$A$4:$B${3 + len(days)}"

    sn = Sheet(wb, "NAVs")
    sn.put(1, 1, f"Actual NAV: {fund}", "title")
    sn.put(3, 1, "Date", "label", fill=HEAD)
    sn.put(3, 2, "NAV (Rs)", "label", fill=HEAD)
    for i, d in enumerate(all_days, start=4):
        sn.put(i, 1, d, "in", N_DATE)
        sn.put(i, 2, series[d].nav, "in", N_NAV)
    sn.put(len(all_days) + 5, 1, "AMFI daily NAV (Regular plan, growth).", "note")
    sn.ws.column_dimensions["A"].width = 13
    sn.ws.column_dimensions["B"].width = 12
    NAVS = f"NAVs!$A$4:$B${3 + len(all_days)}"

    # ---------------- Summary layout (the Working sheets look their dates up in it) ----
    if multi:
        # results (row 4 on), year by year, then one day table per period
        # a period the batch does not cut into years (r.split_years, set by
        # holiday_nav_batch.write_workbook: a one-year period would only repeat
        # its own result) has no rows there, in step with summary_grid
        fy_rows = {r.sheet: fiscal_years(r) for r in runs if getattr(r, "split_years", True)}
        Y0 = 6 + len(runs)                                    # "Year by year" label row
        T0 = Y0 + 2 + sum(len(v) for v in fy_rows.values()) + 3   # day tables: label row
        for k, r in enumerate(runs):
            r.tcol = 1 + 6 * k                                # Day, Date, Holiday, Actual, Edge
            r.trow0 = T0 + 2                                  # day 0's row
            r.days_tbl = (f"Summary!${L(r.tcol)}${r.trow0 + 1}:${L(r.tcol + 1)}$"
                          f"{r.trow0 + len(r.days)}")
    else:
        R1.days_tbl = f"Summary!$B$12:$C${11 + len(days)}"

    # ---------------- Portfolio and Working sheets, one set per period -------------
    # the close a share rebased after day 0 leaves at (holiday_nav.Rebased),
    # as the Price sheet would show it on its last trading day. Not looked up
    # on the rebase day: that day can be another period's day 0 (30-Sep-2024
    # is 2023-2026's run day and 2024-2025's day 0), whose Price column
    # holds only a close at most LOOKBACK_DAYS old -- blank for a share a
    # month without one, so the spread would be 0 and its value would leave
    # the workbook (and only the workbook) for good
    for r in runs:
        r.gone_px = {(e.day, e.isin): as_cell(e.isin, e.price, e.last) for e in r.rebased}
    spfs, working = [], []
    for r in runs:
        spfs.append(write_portfolio(wb, r, RULES, PL, PRICE_ISIN, L(3 + all_days.index(r.day0)),
                                    merger_effective, info_of))
        working += write_working(wb, r, multi, NAVS, FLOWS, ER, DIV_DATA, DIV_ISIN, DIV_DATES,
                                 DIV_FAC, PRICE_DATA, PRICE_ISIN, PRICE_DATES, act_row, by_ex_date, fp)

    # ---------------- Summary ----------------
    ssum = Sheet(wb, "Summary")
    if multi:
        write_summary_periods(ssum, runs, fy_rows, Y0, T0, NAVS, series, navs_ws=sn.ws, n_navs=len(all_days))
    else:
        write_summary(ssum, R1, NAVS)

    # ---------------- Process ----------------
    spr = Sheet(wb, "Process")
    last = days[-1]
    down = any(r.down for r in runs)
    whole0 = any(r.whole0 for r in runs)
    pub0 = any(r.pub0 for r in runs)
    slip = any(r.slip for r in runs)
    text = [
        ("Aim:", True),
        ("To compute the holiday NAV of the fund: what its NAV would have been if the day-0 "
         "holdings had simply been held. Compared with the actual NAV, it shows whether the "
         "fund manager's decisions since day 0 added value.", False),
        (("Periods of analysis: " + "; ".join(f"{r.label}, {r.day0:%d %b %Y} to {r.days[-1]:%d %b %Y}"
                                               for r in runs)
          + ". Each starts again from the fund's own portfolio on its day 0 and has a Working sheet of "
          "its own.") if multi else f"Period of analysis: {day0:%d %b %Y} to {last:%d %b %Y}.", False),
        *([("", False),
           ("Built the manager's way, as in the manager's own workbook: a merger swaps at the ratio "
            "announced, on the price file's shares, from the day it took effect; a demerged company is "
            "credited on its listing day at the ratio announced; dividends as declared, on the price "
            "file's shares, and only on a NAV day; the manager's daily flows.", True)] if mm and multi else
          [("", False),
           ("This version copies the manager's method, so it matches the manager's holiday NAV "
            "(to 30-Jun-2026, the manager's last day). It differs from the corrected workbook in five "
            "ways: the HDFC Ltd -> HDFC Bank swap at 1.68 on the price file's HDFC Bank price; demerged "
            "companies credited on their listing day at the ratio announced; dividends as declared on "
            "the price file's shares; no dividend whose ex-date is not a NAV day; and the manager's flows. "
            "'Parag Parikh - ours vs manager.xlsx' gives what each one costs.", True)] if mm else []),
        ("", False),
        ("Data:", True),
        (("1. Portfolio on each day 0" if multi else "1. Portfolio on day 0")
         + ": holdings, number of shares, market value (portfolio hn.xlsx).", False),
        (("2. Net flows: daily, from the 'Flows' sheet of the manager's Kotak Flexi workbook (a blank day "
          "is 0).") if any("Flows' sheet of the manager" in v for v in R1.src.values()) else
         ("2. Net flows: daily, from 'Equity_NAV_AUM_Netflow.xlsx'; the manager's Flows sheet has no "
          "usable column for this fund.") if R1.src and all("Equity_NAV_AUM_Netflow" in v for v in R1.src.values()) else
         ("2. Net flows: daily from the manager's workbook ("
          + " and ".join(f"'{x}' sheet" for x in R1.daily_sheets)
          + ") where it has them; otherwise worked out monthly from month-end AUM and NAV, and "
          "booked on the month's last working day. The Flows sheet says which, day by day."), False),
        (("3. Daily closing prices exactly as in 'Holiday NAV Prices.xlsx'; dividends from 'Holiday "
          "NAV Dividend.xlsx', per share in the price file's shares"
          + ("; overseas shares from the same file, on the same date"
             if has_overseas else "") + ".") if fp else
         ("3. Daily closing prices from 'Holiday NAV Prices.xlsx', multiplied back by later splits "
          "and bonuses; dividends per share as declared, from 'Holiday NAV Dividend.xlsx'"
          + ("; overseas shares from the same file, on the same date"
             if has_overseas else "") + ".") if restored else
         ("3. Daily closing prices (" + PRICE_SOURCE[prices].rstrip(".")
          + ") and monthly dividends per share (dividend.xlsx)"
          + ("; overseas shares from Yahoo Finance, in rupees at the previous US close"
             if has_overseas else "") + "."), False),
        ("4. Monthly expense ratio of the fund; actual NAV from AMFI.", False),
        ("", False),
        ("Assumptions:", True),
        (("1. Cash earns 4% a year, compounded every calendar day. Each day, cash = (yesterday's cash "
          "+ today's new cash + today's leftover) x the day's growth.") if R1.grow_new else
         ("1. Cash earns 4% a year, compounded every calendar day. Each day, cash = yesterday's cash "
          "x the day's growth + today's new cash + today's leftover."), False),
        ("2. The expense ratio is charged every calendar day, weekends included, on the fund's "
         "value at the previous close.", False),
        (("3. Dividends are paid in on their ex-date and put back into the same mix. A day the market "
          "was shut is not run, even if the fund published a NAV; its flow, and a dividend that goes ex "
          "that day, are dropped (the manager's method).") if by_ex_date and mm else
         ("3. Dividends are paid in on their ex-date (the next working day if it is a holiday) and put "
          "back into the same mix. A day the market was shut is not run, even if the fund published a "
          "NAV; its flow is booked on the next working day.") if by_ex_date else
         "3. Dividends are paid in on the month's last working day and put back into the same mix.", False),
        (("4. New money is split in yesterday's closing mix and buys whole shares at today's price, "
          "rounded toward zero (selling 2.3 shares' worth sells 2); the rupees left over go to cash."
          + (" On day 1 only, every holding but the first trades one share more than its money covers: "
             "a slip in the manager's sheet, kept on purpose." if slip else "")) if down else
         ("4. New money is split in yesterday's closing mix (each holding's % of the fund at yesterday's "
          "close) and buys whole shares at today's price; the rupees left over go to cash."), False),
        ("5. Day-0 rules: cash-like lines count as cash; a line with no price is left out and its "
         "value spread over the rest. After day 0, a share with no price for over a month is left out "
         "the same way on that day, and not bought back if it trades again; not a share with a merger, "
         "demerger or other corporate action due, nor a company waiting to list. Market holidays don't "
         "count, and a share listed outside India is never left out this way: its market's holidays "
         "can't be told from the prices.", False),
        *([("6. Prices are exactly the price file's, so a split or bonus changes nothing. A merger "
            "moves the old company's shares to the new one at the ratio announced, on the day it took "
            "effect, and the old company is 0 from then. A demerged company is credited on its listing "
            "day. A company with no price yet counts for nothing."
            + standin_process,
            False)]
          if acts and mm else
          [("6. Prices are exactly the price file's, which already includes every split and bonus, "
            "so those change nothing. A demerger or merger changes the number of shares on its date at "
            "its ratio, put into the file's shares (Corporate Actions sheet): a demerger gives the new "
            "company's shares = parent shares x ratio, the parent's unchanged; a merger gives the new "
            "company's shares = old shares x ratio and the old company's go to 0. A demerged company "
            "has no price until it lists, so it counts for nothing until then." + standin_process, False)]
          if acts and fp else
          [("6. Splits, bonuses, demergers and mergers change the number of shares at the ratio each "
            "was done in, on its ex-date (Corporate Actions sheet): a split or bonus multiplies the "
            "shares; a demerger gives the new company's shares = parent shares x ratio, the parent's "
            "shares unchanged; a merger gives the new company's shares = old shares x ratio and the "
            "old company's go to 0. Prices are the prices shares traded at that day."
            + (" A demerged company has no price until it lists, so it counts for nothing until "
               "then." if restored else "") + standin_process, False)] if acts else []),
        ("", False),
        ("Process (one block of columns a day on the Working sheets):", True),
        (("1. Day 0: " + " ".join(x for x in [
            ("The " + " and ".join(r.label for r in runs if r.whole0) + " period"
             + ("s start" if sum(r.whole0 for r in runs) > 1 else " starts")
             + " in whole shares, and what rounding cuts off is cash.") if whole0 else "",
            ("The " + " and ".join(r.label for r in runs if r.pub0) + " period"
             + ("s start" if sum(r.pub0 for r in runs) > 1 else " starts")
             + " from the published holdings, and cash gets that cut-off as well (counted twice, as in the "
             "manager's Sept-2024 and Sept-2025 sheets).") if pub0 else "",
            "Units = reported AUM / NAV on day 0."] if x)) if whole0 or pub0 else
         "1. Day 0: net assets = the holdings' market value; units = net assets / NAV on day 0.", False),
        ("2. Expense amount = annual expense ratio x calendar days / 365 x yesterday's net assets.", False),
        ("3. Dividends = dividend per share x shares held, on the ex-date." if by_ex_date else
         "3. Dividends = dividend per share x shares held, on the month's last working day.", False),
        ("4. Net flow after expense and dividends = net flow - expense + dividends.", False),
        ("5. Holding (%) before today's flow = the holding (%) at yesterday's close."
         + (" A company not listed yet gets 0, and the rest are scaled up to 100." if standin else ""), False),
        ("6. Additional flow in each share = holding (%) x net flow after expense and dividends.", False),
        (("7. Shares bought = additional flow / price, rounded toward zero to whole shares "
          "(ROUNDDOWN); the rupees left over go to cash.") if down else
         ("7. Shares bought = additional flow / price, rounded down to whole shares; the rupees left "
          "over go to cash."), False),
        ("8. Net assets = sum of final market values, cash included.", False),
        ("9. Growth factor = (net assets - net flow) / yesterday's net assets.", False),
        ("10. Holiday NAV = yesterday's holiday NAV x growth factor.", False),
        ("11. New units = net flow after expense and dividends / holiday NAV; total units = yesterday's "
         "units + new units.", False),
        ("12. Repeat for every working day. Each Working sheet is one period and starts from its own "
         "day-0 portfolio." if multi else
         "12. Repeat for every working day. Each Working sheet is one financial year and starts "
         "from the previous sheet's closing position.", False),
        ("", False),
        ("Final output (Summary):", True),
        ("For each period: holiday NAV and actual NAV for every day, growth of each, and the "
         "difference; and, for a period longer than a year, the same year by year." if multi else
         "Holiday NAV and actual NAV for every day, growth of each, and the difference.", False),
        ("If the holiday NAV grew more, the manager's decisions did not work out for that period; "
         "if it grew less, they added to performance.", False),
    ]
    for i, (t, bold) in enumerate(text, start=1):
        spr.put(i, 1, t, "label" if bold else "calc")
    spr.ws.column_dimensions["A"].width = 150

    # ---------------- order and save ----------------
    for s in [ssum, spr, *working, *spfs, sp, *([sca] if sca else []), sd, se, sfl, sn, sr, si]:
        s.flush()
    tail = ["Price"] + (["Corporate Actions"] if acts else []) + \
        ["Dividend", "Expense Ratio", "Flows", "NAVs", "Day 0 Rules", "Inputs"]
    if multi:
        order = [w.title for w in working] + ["Summary", "Process"] + [s.title for s in spfs] + tail
    else:
        # the Portfolio sheet's own title: holiday_nav_batch.workbook names
        # it by its day 0 even when a fund has one period (a fund launched
        # after Sept-2024 has only the Sept'25 one), where "Portfolio" was
        # assumed and the sheet was never found
        order = ["Summary", "Process"] + [w.title for w in working] + [s.title for s in spfs] + tail
    wb._sheets = [next(s for s in wb._sheets if s.title == t) for t in order]
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    wb.save(out)


def fiscal_years(r):
    """[(label, from, to)]: the period cut at each 31 March inside it -- or,
    for a period that starts at another month end (30-Sep-2023, the
    portfolio selection's), at each anniversary of that month end, labelled
    "Sep-2023 to Sep-2024" (holiday_nav_batch.years_of, which writes the same
    rows for the CSV)."""
    if r.day0.month != 3:
        import holiday_nav_batch
        return holiday_nav_batch.years_of(r.day0, r.end)
    last = r.days[-1]
    cuts = [r.day0] + [dt.date(y, 3, 31) for y in range(r.day0.year, r.end.year + 1)
                       if r.day0 < dt.date(y, 3, 31) < r.end] + [r.end]
    out = []
    for a, b in zip(cuts, cuts[1:]):
        fy = fy_of(a + dt.timedelta(days=1))
        out.append((f"FY 20{fy[2:4]}-{fy[5:7]}" + (" to date" if b > last and b.month != 3 else ""), a, b))
    return out


def write_portfolio(wb, r, RULES, PL, PRICE_ISIN, pcol, merger_effective, info_of):
    """The period's day-0 portfolio and what day 0 does with each line."""
    port, received, day0 = r.port, r.received, r.day0
    spf = Sheet(wb, r.pf)
    spf.put(1, 1, f"Portfolio on day 0 ({day0:%d-%b-%Y}) and what day 0 does with each line", "title")
    heads = ["Scheme Name", "Instrument Asset", "Instrument Asset type", "Instrument Name",
             "Company ISIN no", "Instrument SEBI Mcap Type", "No of Shares", "Market Value (Cr)",
             "Scheme AUM (Cr)", "Holding (%)", "Month End", "Day-0 rule", "Only if no price?",
             "Day-0 price", "Treatment", "Kept (Cr)", "Cash (Cr)", "Left out (Cr)",
             "Opening market value (Cr)", "Opening shares"]
    cut_cols = r.whole0 or r.pub0                             # whole shares worked out (U, V)
    if r.pub0:
        heads[-1] = "Whole shares (used where the published count is not)"
    if cut_cols:
        heads.append("Opening value, whole shares (Cr)")
    for c, t in enumerate(heads, 2):
        spf.put(3, c, t, "label", fill=HEAD, wrap=True)
    P0 = 4
    prow = {}
    for i, p in enumerate(port):
        row = P0 + i
        prow[id(p)] = row
        for c, k in enumerate(["scheme", "asset", "kind", "name", "isin", "mcap", "shares", "mv",
                               "aum", "weight", "month"], 2):
            fmt = {"shares": N_SH, "mv": N_CR, "aum": N_CR, "weight": N_W}.get(k)
            spf.put(row, c, p[k], "in", fmt)
        spf.put(row, 13, f'=IFERROR(VLOOKUP(D{row},{RULES},2,FALSE),"none")', "link")
        spf.put(row, 14, f'=IFERROR(VLOOKUP(D{row},{RULES},3,FALSE),"No")', "link")
        # blank, not 0, where the Price sheet has nothing for the day: Excel
        # gives INDEX of an empty cell as the number 0, so ISNUMBER below
        # would call the line priced -- 'keep' -- and its shares (U) would
        # divide by 0, taking every NAV of the period with it (LibreOffice
        # keeps it blank). 201 of the batch's fund-periods have such a line:
        # JSW Infrastructure, unlisted on 29-Sep-2023, alone in 70.
        px0 = f"INDEX(Price!${pcol}$4:${pcol}${PL},MATCH(F{row},{PRICE_ISIN},0))"
        # no close of its own by day 0 and not on this period's stand-in: a
        # company merged into before it listed, held by a portfolio dated
        # after the merger (Piramal Finance in Sept 2025), which day 0 leaves
        # out (holiday_nav_batch.inputs_for says why). The Price sheet is
        # shared by the periods, and for a longer one that receives the
        # company in the merger its day-0 column carries the old company's
        # close repeated (standin_cell): read here, it would keep the line
        # the run leaves out, and the sheet would no longer be the run.
        unpriced = (p["isin"] and p["isin"] not in r.inp.standin and not r.inp.strike_unlisted_at_first_close
                    and r.inp.prices.asof(p["isin"], day0)[0] is None)
        spf.put(row, 15, "" if unpriced else f'=IFERROR(IF({px0}="","",{px0}),"")', "link", N_PX)
        spf.put(row, 16, f'=IF(M{row}="cash","cash",IF(AND(M{row}="rebase",N{row}="No"),"rebase",'
                         f'IF(ISNUMBER(O{row}),"keep",IF(M{row}="none","cash","rebase"))))')
        spf.put(row, 17, f'=IF(P{row}="keep",I{row},0)', fmt=N_CR)
        spf.put(row, 18, f'=IF(P{row}="cash",I{row},0)', fmt=N_CR)
        spf.put(row, 19, f'=IF(P{row}="rebase",I{row},0)', fmt=N_CR)
    PLAST = P0 + len(port) - 1
    PT, PS, PCASH = PLAST + 1, PLAST + 2, PLAST + 3
    for i, p in enumerate(port):
        row = P0 + i
        spf.put(row, 20, f"=Q{row}*$I${PS}", fmt=N_CR)
        if cut_cols:
            # the manager's Portfolio sheet: whole shares, rounded down; what
            # the rounding cuts off is cash (PCASH)
            spf.put(row, 21, f'=IF(P{row}="keep",ROUNDDOWN(T{row}*{CR}/O{row},0),0)', fmt=N_SH)
            spf.put(row, 22, f'=IF(P{row}="keep",U{row}*O{row}/{CR},0)', fmt=N_CR)
        else:
            spf.put(row, 21, f'=IF(P{row}="keep",T{row}*{CR}/O{row},0)', fmt=N_SH)
    for i, p in enumerate(port):
        if p["isin"] in received:                             # received in a (de)merger
            row = P0 + i
            for c in (13, 14, 15):
                spf.put(row, c, "")
            spf.put(row, 16, received[p["isin"]])
            for c in (17, 18, 19, 20) + ((22,) if cut_cols else ()):
                spf.put(row, c, 0, fmt=N_CR)
            spf.put(row, 21, 0, fmt=N_SH)
    spf.put(PT, 2, "Total", "label")
    for col in "IQRST" + ("V" if cut_cols else ""):
        c = ord(col) - 64
        spf.put(PT, c, f"=SUM({col}{P0}:{col}{PLAST})", "key", N_CR)
    spf.put(PS, 2, "Spread factor: all lines / lines kept or held as cash", "label")
    spf.put(PS, 9, f"=I{PT}/(Q{PT}+R{PT})", "key", N_FAC)
    if cut_cols:
        # the manager's (cash + the cut-off) x the spread factor (holiday_nav.opening_book)
        spf.put(PCASH, 2, "Opening cash, with what whole shares cut off, after spreading (Cr)", "label")
        spf.put(PCASH, 9, f"=(R{PT}+T{PT}-V{PT})*I{PS}", "key", N_CR)
    else:
        spf.put(PCASH, 2, "Opening cash, after spreading (Cr)", "label")
        spf.put(PCASH, 9, f"=R{PT}*I{PS}", "key", N_CR)
    # merged into a company that had not listed yet (Piramal Enterprises)
    unlisted = ""
    for ca in r.acts:
        info = info_of(ca)
        if ca.action == "Merger" and info.get("listed"):
            old = next((p["name"] for p in port if p["isin"] == ca.isin), info["company"])
            listed = dt.date.fromisoformat(info["listed"])
            unlisted += (f" {old.split(' - ')[0].rstrip('.')} is 0 from {ca.ex:%d-%b-%Y}, when its merger "
                         + (f"took effect, and the fund holds {ca.new_name} instead: until it lists on "
                            f"{listed:%d-%b-%Y} it is {old.split(' - ')[0].rstrip('.')}'s last price, repeated, "
                            f"and gets none of the day's money." if ca.new in r.inp.standin else
                            f"took effect; the {ca.new_name} shares it became count for nothing until they "
                            f"list on {listed:%d-%b-%Y}."))
    # held on day 0 before it listed, on a stand-in (Piramal Finance in the
    # Sept-2025 portfolios)
    for p in port:
        if p["isin"] in r.inp.standin and p["isin"] not in received and \
                h.standin_price(r.inp, p["isin"], r.day0)[0] is not None:
            old_isin, _, since = r.inp.standin[p["isin"]]
            listed = r.inp.prices.first_after(p["isin"], since)[1]
            unlisted += (f" {p['name'].split(' - ')[0].rstrip('.')} had not listed on day 0: until it lists"
                         + (f" on {listed:%d-%b-%Y}" if listed else "")
                         + f" it is {h.STANDIN_MERGERS.get(old_isin, old_isin)}'s last price, repeated, and "
                           f"gets none of the day's money.")
    spf.put(PCASH + 2, 2, "A line with no price is left out and its value spread over the "
                          "rest, as the day-0 rules say."
                          + ((" HDFC Ltd is held as it is to 30-Jun-2023; from 1-Jul-2023, when the "
                              "merger took effect, it is 0 and the fund holds 42 HDFC Bank shares for "
                              "every 25, at HDFC Bank's prices (Corporate Actions)." if merger_effective else
                              " HDFC Ltd is held through its July 2023 merger: its own price "
                              "to 12-Jul-2023, then 42 HDFC Bank shares for every 25 (Corporate Actions).")
                             if r.has_hdfc_ltd else "")
                          + (" HDFC Ltd merged into HDFC Bank, so it is held as HDFC Bank from day 0: "
                             "the same day-0 value, in HDFC Bank shares at HDFC Bank's prices."
                             if r.inp.day0_swaps else "")
                          + unlisted
                          + (" Opening shares = opening market value / day-0 price, rounded down to "
                             "whole shares; what that cuts off is cash." if r.whole0 else
                             " The Working sheet starts from the published shares and values; what "
                             "whole shares would cut off is added to cash as well, as the manager's "
                             "Sept-2024 and Sept-2025 sheets do. Unlike his sheets, lines left out are "
                             "spread over the rest, and a line whose published count is 25% or more off "
                             "the close (a later split or spin-off) starts in whole shares." if r.pub0 else
                             " Opening shares = opening market value / day-0 price, so the "
                             "day-0 mix is exactly the reported one."), "note")
    for c, w in enumerate([3, 30, 10, 24, 40, 14, 11, 13, 13, 12, 9, 9, 9, 9, 10, 9, 12, 12, 12,
                           13, 14] + ([14] if cut_cols else []), 1):
        spf.ws.column_dimensions[L(c)].width = w
    spf.ws.freeze_panes = "F4"
    r.prow, r.PCASH, r.PS, r.PT, r.P0 = prow, PCASH, PS, PT, P0
    return spf


def write_working(wb, r, multi, NAVS, FLOWS, ER, DIV_DATA, DIV_ISIN, DIV_DATES, DIV_FAC,
                  PRICE_DATA, PRICE_ISIN, PRICE_DATES, act_row, by_ex_date, fp):
    """The period's Working sheet(s): one block of BW columns a day. One
    sheet per financial year for a single period; one sheet a period in a
    workbook of several (build_periods)."""
    fund, days, sec_rows, prow, PCASH = r.fund, r.days, r.sec_rows, r.prow, r.PCASH
    act_block = r.act_block
    PF = "Portfolio" if r.pf == "Portfolio" else q(r.pf)
    sheets = []
    if multi:
        sheets = [(r.sheet, list(days))]
        if B0 + BW * len(days) - 1 > 16_384:
            raise ValueError(f"{r.label}: {len(days)} days need {B0 + BW * len(days) - 1:,} columns; "
                             f"Excel has 16,384")
    else:
        for d in days:
            if not sheets or sheets[-1][0] != fy_of(d):
                sheets.append((fy_of(d), []))
            sheets[-1][1].append(d)
    gindex = {d: i + 1 for i, d in enumerate(days)}           # day number, 1 = first day
    n_sec = len(sec_rows)
    RC = R0 + n_sec                                           # the cash row
    first_sheet = sheets[0][0] if multi else f"Working {sheets[0][0]}"
    NAV0 = f"{q(first_sheet)}!$C$4"
    DAYS_TBL = r.days_tbl
    block_of = {}                                             # date -> (sheet, first col)
    working = []
    prev_sheet = None
    for fy, fy_days in sheets:
        name = fy if multi else f"Working {fy}"
        ws = Sheet(wb, name)
        working.append(ws)
        first = prev_sheet is None
        # ---- A:K, day 0 (first sheet) or brought forward (later sheets)
        ws.put(1, 1, f"{fund}: holiday NAV working, {r.label} ({r.day0:%d-%b-%Y} to {r.days[-1]:%d-%b-%Y})" if multi else
               f"{fund}: holiday NAV working, {fy}", "title")
        ws.put(3, 1, "Details:", "label")
        # day 1 is measured against the reported AUM (C3), as the manager's
        # sheets do, not the day-0 total (the 1-year sheets' counts the cut-off
        # cash twice; the reported AUM is the total rounded to 4 decimals)
        day0_vs_aum = first and (r.pub0 or r.aum0)
        if day0_vs_aum:
            ws.put(3, 2, f"Reported AUM on day 0 (Cr)", "label")
            ws.put(3, 3, f"={PF}!J{r.P0}" if r.aum0 else f"={PF}!I{r.PT}", "key", N_CR)
        if first:
            if not day0_vs_aum:
                ws.put(3, 2, f"Net assets on day 0 (Cr)", "label")
                ws.put(3, 3, f"=SUM(H{R0}:H{RC})", "key", N_CR)
            ws.put(3, 4, f"={r.day0_ref}", "link", N_DATE)
            ws.put(4, 2, "NAV on day 0", "label")
            ws.put(4, 3, f"=VLOOKUP(D3,{NAVS},2,FALSE)", "link", N_NAV)
            ws.put(5, 2, "Units on day 0 (crore)", "label")
            ws.put(5, 3, "=C3/C4", "calc", N_NAV)
        else:
            pn, pc = prev_sheet
            P = lambda col_off, row: f"{q(pn)}!{L(pc + col_off)}{row}"   # noqa: E731
            ws.put(3, 2, "Net assets brought forward (Cr)", "label")
            ws.put(3, 3, f"={P(9, 4)}", "link", N_CR)
            ws.put(3, 4, f"={P(1, 3)}", "link", N_DATE)
            ws.put(4, 2, "Holiday NAV brought forward", "label")
            ws.put(4, 3, f"={P(9, 7)}", "link", N_NAV)
            ws.put(5, 2, "Units brought forward (crore)", "label")
            ws.put(5, 3, f"={P(4, 10)}", "link", N_NAV)
        ws.put(3, 5, "No of stocks", "label")
        ws.put(3, 6, f'=COUNTIF(G{R0}:G{RC - 1},">0")')
        ws.put(4, 5, "Weight of stocks (%)", "label")
        ws.put(4, 6, f"=SUM(J{R0}:J{RC - 1})", fmt=N_W)
        ws.put(5, 5, "Cash (%)", "label")
        ws.put(5, 6, f"=J{RC}", fmt=N_W)
        ws.put(3, 8, "All amounts in crore except NAV, prices and share counts", "note")
        left = ["Scheme Name", "Instrument Asset", "Instrument Asset type", "Instrument Name",
                "Company ISIN no", "Instrument SEBI Mcap Type",
                "No of Shares" if first else "No of Shares brought forward",
                "Market Value" if first else "Market Value brought forward",
                "Scheme AUM", "Holding (%)", "Month End"]
        for c, t in enumerate(left, 1):
            ws.put(R0 - 1, c, t, "label", fill=HEAD, wrap=True)
        for i, p in enumerate(sec_rows):
            row, pr = R0 + i, prow[id(p)]
            for c, col in enumerate("BCDEFG", 1):
                ws.put(row, c, f"={PF}!{col}{pr}", "link")
            if first and r.pub0:
                # the published shares (spread) at the published value; whole
                # shares where none is published (holiday_nav.opening_book)
                # (a count 25% or more off the day-0 close is in another
                # basis and not used: holiday_nav.Inputs.day0_published)
                ratio = f"{PF}!I{pr}*{CR}/{PF}!H{pr}/{PF}!O{pr}"
                ok = (f'IFERROR(AND({PF}!P{pr}="keep",N({PF}!H{pr})>0,{ratio}>0.8,{ratio}<1.25),FALSE)')
                ws.put(row, 7, f"=IF({ok},{PF}!H{pr}*{PF}!$I${r.PS},{PF}!U{pr})", "link", N_SH, DAY0)
                ws.put(row, 8, f"=IF({ok},{PF}!T{pr},{PF}!V{pr})", "link", N_CR, DAY0)
            elif first:
                ws.put(row, 7, f"={PF}!U{pr}", "link", N_SH, DAY0)
                ws.put(row, 8, f"={PF}!{'V' if r.whole0 else 'T'}{pr}", "link", N_CR, DAY0)
            else:
                ws.put(row, 7, f"={q(pn)}!{L(pc + 12)}{row}", "link", N_SH)
                ws.put(row, 8, f"={q(pn)}!{L(pc + 16)}{row}", "link", N_CR)
            ws.put(row, 9, "=$C$3", fmt=N_CR)
            ws.put(row, 10, (f"=H{row}/SUM($H${R0}:$H${RC})*100" if day0_vs_aum else
                             f"=H{row}/$C$3*100"), fmt=N_W)
            ws.put(row, 11, f"={PF}!L{pr}", "link")
        ws.put(RC, 4, "Cash & cash equivalents (TREPS, reverse repo, net current assets, "
                      "and anything the day-0 rules count as cash)", "calc", wrap=True)
        ws.put(RC, 8, f"={PF}!I{PCASH}" if first else f"={q(pn)}!{L(pc + 16)}{RC}",
               "link", N_CR, DAY0 if first else None)
        ws.put(RC, 10, (f"=H{RC}/SUM($H${R0}:$H${RC})*100" if day0_vs_aum else
                        f"=H{RC}/$C$3*100"), fmt=N_W)
        for c, w in enumerate([30, 10, 20, 34, 14, 10, 13, 13, 11, 9, 9, 3], 1):
            ws.ws.column_dimensions[L(c)].width = w

        # ---- one block per day
        gone_on = {}                                          # date -> {isin: Rebased}
        for e in r.rebased:
            gone_on.setdefault(e.day, {})[e.isin] = e
        for k, d in enumerate(fy_days):
            c0 = B0 + BW * k
            col = lambda off: L(c0 + off)                     # noqa: E731
            M, N_, O, P_, Q_, R_, S, T, U, V, W, X, Y, Z, AA, AB, AC, AD = (col(i) for i in range(18))
            gi = gindex[d]                                    # noqa: F841
            block_of[d] = (name, c0)
            if k == 0:
                prev_date, prev_na, prev_nav, prev_units = "$D$3", "$C$3", "$C$4", "$C$5"
                prev_sh = lambda r_: f"$G{r_}"                # noqa: E731
                prev_w = lambda r_: f"$J{r_}"                 # noqa: E731
                prev_cash = f"$H{RC}"
                prev_idx = None if first else f"{q(pn)}!{L(pc + 9)}1"
            else:
                pcol = lambda off: L(c0 - BW + off)           # noqa: E731
                prev_date, prev_na, prev_nav, prev_units = (f"{pcol(1)}3", f"{pcol(9)}4",
                                                            f"{pcol(9)}7", f"{pcol(4)}10")
                prev_sh = lambda r_, pcol=pcol: f"{pcol(12)}{r_}"   # noqa: E731
                prev_w = lambda r_, pcol=pcol: f"{pcol(17)}{r_}"    # noqa: E731
                prev_cash = f"{pcol(16)}{RC}"
                prev_idx = f"{pcol(9)}1"
            # header
            ws.put(1, c0 + 8, "Day", "label")
            ws.put(1, c0 + 9, 1 if prev_idx is None else f"={prev_idx}+1", "key", "0")
            hdr = [
                (3, 0, "Date", f"=VLOOKUP({V}1,{DAYS_TBL},2,FALSE)", N_DATE, "link"),
                (4, 0, "Previous working day", f"={prev_date}", N_DATE, "calc"),
                (5, 0, "Calendar days since then", f"={N_}3-{N_}4", "0", "calc"),
                (6, 0, "Month end", f"=EOMONTH({N_}3,0)", N_DATE, "calc"),
                *([] if by_ex_date else [(7, 0, "Last working day of the month? (1 = yes)",
                 f"=IFERROR(IF(MONTH(VLOOKUP({V}1+1,{DAYS_TBL},2,FALSE))<>MONTH({N_}3),1,0),1)", "0", "link")]),
                (8, 0, "Annual growth rate on cash", f"={CASH_RATE}", N_PCT, "link"),
                (9, 0, "Cash growth for these days", f"=(1+{N_}8)^({N_}5/365)", N_FAC, "calc"),
                (3, 3, "Net flows for the day", f"=IFERROR(VLOOKUP({N_}3,{FLOWS},2,FALSE),0)", N_CR, "link"),
                (4, 3, "Annual expense ratio", f"=VLOOKUP({N_}6,{ER},2,FALSE)", N_PCT, "link"),
                (5, 3, "Expense ratio for these days", f"={Q_}4*{N_}5/365", "0.000000%", "calc"),
                (6, 3, "Expense amount", f"={Q_}5*{prev_na}", N_CR, "calc"),
                (7, 3, "Total amount of dividend received", f"=SUM({V}{R0}:{V}{RC - 1})", N_CR, "calc"),
                (8, 3, "Net flow after expense and dividends", f"={Q_}3-{Q_}6+{Q_}7", N_CR, "calc"),
                (9, 3, "New units allotted (crore)", f"={Q_}8/{V}7", N_NAV, "calc"),
                (10, 3, "Total units for the day (crore)", f"={prev_units}+{Q_}9", N_NAV, "calc"),
                (3, 8, "Net assets before flows",
                 f"=SUMPRODUCT({T}{R0}:{T}{RC - 1},{Z}{R0}:{Z}{RC - 1})/{CR}+{T}{RC}*{Z}{RC}", N_CR, "calc"),
                (4, 8, "Net assets", f"=SUM({AC}{R0}:{AC}{RC})", N_CR, "calc"),
                (5, 8, "Net assets excluding net flows", f"={V}4-{Q_}3", N_CR, "calc"),
                (6, 8, "Growth factor", f"={V}5/{prev_na}", N_FAC, "calc"),
                (7, 8, "Holiday NAV", f"={prev_nav}*{V}6", N_NAV, "key"),
                (8, 8, "Actual NAV", f"=VLOOKUP({N_}3,{NAVS},2,FALSE)", N_NAV, "link"),
                (9, 8, "Holiday NAV growth since day 0", f"={V}7/{NAV0}-1", N_RET, "link"),
                (10, 8, "Actual NAV growth since day 0", f"={V}8/{NAV0}-1", N_RET, "link"),
                (11, 8, "Manager's edge (actual - holiday)", f"={V}10-{V}9", N_RET, "key"),
            ]
            for row, off, label, f, fmt, style in hdr:
                ws.put(row, c0 + off, label, "label")
                ws.put(row, c0 + off + 1, f, style, fmt)
            # column headers
            heads = ["Scheme Name", "Instrument Asset", "Instrument Asset type", "Instrument Name",
                     "Company ISIN no", "Instrument SEBI Mcap Type",
                     "Holding (%) before today's flow", "No of Shares (start of day)",
                     "Dividend Received Per Share", "Total Value of Dividend",
                     "Additional Flow in the shares", "Additional No of Shares Bought",
                     "Total No of Shares after adjusting for Flows", "Price", "Market Value",
                     "Residual Value", "Final Market Value",
                     f'="Holding (%) as on "&TEXT({N_}3,"dd-mmm-yyyy")']
            for off, t in enumerate(heads):
                ws.put(R0 - 1, c0 + off, t, "link" if t.startswith("=") else "label", fill=HEAD, wrap=True)
            # holdings: yesterday's closing holding (%) -- the mix today's money
            # is split by -- and the start-of-day shares, after the day's
            # corporate actions
            # Every row of the old company, not the first: a portfolio can
            # list one ISIN twice, a futures line beside the shares (Quant
            # BFSI's Sept-2023 has Piramal Enterprises' futures first, which
            # the day-0 rules spread, so that row holds no shares), and the
            # engine's book is by ISIN. Taking the first row alone handed
            # Piramal Finance the futures row's 0 shares in 2023-2026 and the
            # sheet fell 3% below the engine on the merger day. The new
            # company's shares go to its first row only, so they are not
            # counted twice where it has two.
            rows_of = lambda isin: [R0 + j for j, q_ in enumerate(sec_rows) if q_["isin"] == isin]  # noqa: E731
            wexpr, sexpr = [], []
            for i in range(n_sec):
                row = R0 + i
                weight = prev_w(row)
                for ca in act_block.get(d, []):
                    if ca.action == "Merger":
                        if sec_rows[i]["isin"] == ca.isin:
                            weight = "0"
                        elif sec_rows[i]["isin"] == ca.new and row == rows_of(ca.new)[0]:
                            weight = f"{prev_w(row)}+" + "+".join(prev_w(r_) for r_ in rows_of(ca.isin))
                # a company demerged today takes its share of the parent's
                # weight by their value at today's prices, all of one parent's
                # at once (holiday_nav.Inputs.demerger_split): shares T x price Z
                if r.dsplit:
                    news_of = {}
                    for ca in act_block.get(d, []):
                        if ca.action == "Demerger" and rows_of(ca.new):
                            news_of.setdefault(ca.isin, []).append(rows_of(ca.new)[0])
                    for old_isin, nrows in news_of.items():
                        olds = rows_of(old_isin)
                        val = lambda rr: f"{T}{rr}*{Z}{rr}"            # noqa: E731
                        total = "(" + "+".join(val(x) for x in olds + nrows) + ")"
                        if total == "()":
                            continue
                        if sec_rows[i]["isin"] == old_isin:
                            weight = f"({weight})*(" + "+".join(val(x) for x in olds) + f")/{total}"
                        elif row in nrows:
                            weight = (f"{weight}+(" + "+".join(prev_w(x) for x in olds)
                                      + f")*{val(row)}/{total}")
                start = f"{prev_sh(row)}"
                for ca in act_block.get(d, []):
                    k_ = act_row[ca]
                    if ca.action in ("Split", "Bonus") and sec_rows[i]["isin"] == ca.isin:
                        start = f"{start}*'Corporate Actions'!$F${k_}"
                    elif ca.action == "Merger" and sec_rows[i]["isin"] == ca.isin:
                        start = "0"
                    elif ca.action in ("Demerger", "Merger") and sec_rows[i]["isin"] == ca.new \
                            and row == rows_of(ca.new)[0]:
                        old = rows_of(ca.isin)
                        sh = prev_sh(old[0]) if len(old) == 1 else "(" + "+".join(map(prev_sh, old)) + ")"
                        ratio = f"'Corporate Actions'!${'J' if fp else 'I'}${k_}"
                        start = (f"{start}+ROUNDDOWN({sh}*{ratio},0)" if r.dsplit and ca.action == "Demerger"
                                 else f"{start}+{sh}*{ratio}")
                wexpr.append(weight)
                sexpr.append(start)
            # a share with no price for more than a month leaves the fund today
            # (holiday_nav.Assumptions.stale): its shares and holding (%) go
            # to 0, everything else's holding (%) is scaled back up to 100,
            # and its value at the last close (its price here, the Price
            # sheet carrying that close) is spread with the day's money -- in
            # the money each row gets (W), not in the day's flow (Q8), so it
            # issues no units and the NAV does not see it
            gone = gone_on.get(d, {})
            g_rows = [i for i in range(n_sec) if sec_rows[i]["isin"] in gone]
            # a company on a stand-in price, not listed yet (holiday_nav.
            # Inputs.standin: Piramal Finance) gets none of the day's money:
            # its holding (%) is 0 here and the rest are scaled back up to
            # 100, as for a share that leaves -- but it keeps its shares and
            # its value (the Price sheet repeats the old company's close)
            f_rows = [i for i in range(n_sec) if i not in g_rows
                      and h.standin_price(r.inp, sec_rows[i]["isin"], d)[0] is not None]
            money = f"{Q_}$8"
            rescale = lambda w: w                             # noqa: E731
            if g_rows or f_rows:
                lost = "+".join(f"({wexpr[i]})" for i in g_rows + f_rows)
                rescale = lambda w, lost=lost: f"({w})/(100-({lost}))*100"   # noqa: E731
            if g_rows:
                money = f"({Q_}$8+{Q_}$11)"
                ws.put(11, c0 + 3, "No price for over a month: value spread over the rest", "label")
                ws.put(11, c0 + 4, "=(" + "+".join(f"({sexpr[i]})*{Z}{R0 + i}" for i in g_rows) + f")/{CR}",
                       "calc", N_CR)
            for i in range(n_sec):
                row = R0 + i
                for off, src_col in enumerate("ABCDEF"):
                    ws.put(row, c0 + off, f"=${src_col}{row}")
                e = gone.get(sec_rows[i]["isin"])
                ws.put(row, c0 + 6, "=0" if e or i in f_rows else "=" + rescale(wexpr[i]), fmt=N_W, comment=(
                    "Not listed yet: valued at the old company's last price, and none of today's money goes "
                    "into it. Its share goes to the other holdings by their weights." if i in f_rows else None))
                ws.put(row, c0 + 7, "=0" if e else "=" + sexpr[i], fmt=N_SH, comment=(
                    f"No price since {e.last:%d-%b-%Y}, more than a month: left out from today and "
                    f"its value spread over the rest." if e else None))
                dm = f"MATCH($E{row},{DIV_ISIN},0),MATCH({N_}$3,{DIV_DATES},0)"
                ws.put(row, c0 + 8, (f"=IFERROR(INDEX({DIV_DATA},{dm})/IF(N(INDEX({DIV_FAC},{dm}))=0,1,"
                                     f"INDEX({DIV_FAC},{dm})),0)") if DIV_FAC else
                                    f"=IFERROR(INDEX({DIV_DATA},MATCH($E{row},{DIV_ISIN},0),"
                                    f"MATCH({N_}$3,{DIV_DATES},0)),0)" if by_ex_date else
                                    f"=IF({N_}$7=1,IFERROR(INDEX({DIV_DATA},MATCH(${'E'}{row},{DIV_ISIN},0),"
                                    f"MATCH({N_}$6,{DIV_DATES},0)),0),0)", "link", "#,##0.00;-#,##0.00;-")
                ws.put(row, c0 + 9, f"={U}{row}*{T}{row}/{CR}", fmt=N_CR)
                ws.put(row, c0 + 10, f"={S}{row}/100*{money}", fmt=N_CR)
                # the manager's day-1 slip (holiday_nav.Inputs.day1_roundup):
                # ROUNDUP in every row but the first, the cash still worked
                # out on ROUNDDOWN (AB)
                slip = r.slip and first and k == 0 and sec_rows[i]["isin"] != r.first_row
                ws.put(row, c0 + 11, (f"=IF({Z}{row}=0,0,ROUNDUP({W}{row}*{CR}/{Z}{row},0))" if slip else
                                      f"=IF({Z}{row}=0,0,ROUNDDOWN({W}{row}*{CR}/{Z}{row},0))" if r.down else
                                      f"=IF({Z}{row}=0,0,INT({W}{row}*{CR}/{Z}{row}))"), fmt=N_SH)
                ws.put(row, c0 + 12, f"={T}{row}+{X}{row}", fmt=N_SH)
                ws.put(row, c0 + 13, f"=IFERROR(INDEX({PRICE_DATA},MATCH($E{row},{PRICE_ISIN},0),"
                                     f"MATCH({N_}$3,{PRICE_DATES},0)),0)", "link", N_PX)
                if e:                                         # the close it leaves at (write_book)
                    ws.put(row, c0 + 13, r.gone_px[(d, e.isin)], "in", N_PX,
                           comment=f"Its last close, {e.last:%d-%b-%Y}: the price it leaves the fund at.")
                ws.put(row, c0 + 14, f"={Y}{row}*{Z}{row}/{CR}", fmt=N_CR)
                ws.put(row, c0 + 15, (f"=IF({Z}{row}=0,{W}{row},{W}{row}-ROUNDDOWN({W}{row}*{CR}/{Z}{row},0)"
                                      f"*{Z}{row}/{CR})" if slip else
                                      f"={W}{row}-{X}{row}*{Z}{row}/{CR}"), fmt=N_CR)
                ws.put(row, c0 + 16, f"={AA}{row}", fmt=N_CR)
                ws.put(row, c0 + 17, f"={AC}{row}/{V}$4*100", fmt=N_W)
            # cash
            row = RC
            ws.put(row, c0 + 3, "Cash & cash equivalents (amounts in Cr; 'Price' = growth for the days)",
                   wrap=True)
            ws.put(row, c0 + 6, "=" + rescale(prev_w(row)), fmt=N_W)
            ws.put(row, c0 + 7, f"={prev_cash}", fmt=N_CR)
            ws.put(row, c0 + 8, "-")
            ws.put(row, c0 + 9, "-")
            ws.put(row, c0 + 10, f"={S}{row}/100*{money}", fmt=N_CR)
            ws.put(row, c0 + 13, f"={N_}9", fmt=N_FAC)
            # everything in cash today grows by today's factor, the money that
            # arrived today (its flow share W, the leftovers AB) included --
            # holiday_nav.Assumptions.new_cash_grows, which says why -- or, as
            # the manager's large-cap workbooks have it, only yesterday's cash
            # T grows and today's joins after (holiday_nav.Inputs.new_cash_grows)
            ws.put(row, c0 + 14, f"=({T}{row}+{W}{row})*{Z}{row}" if r.grow_new else
                   f"={T}{row}*{Z}{row}+{W}{row}", fmt=N_CR)
            ws.put(row, c0 + 15, f"=SUM({AB}{R0}:{AB}{row - 1})", fmt=N_CR)
            ws.put(row, c0 + 16, f"={AA}{row}+{AB}{row}*{Z}{row}" if r.grow_new else
                   f"={AA}{row}+{AB}{row}", fmt=N_CR)
            ws.put(row, c0 + 17, f"={AC}{row}/{V}$4*100", fmt=N_W)
            for off, w in enumerate([22, 9, 12, 26, 13, 9, 10, 13, 20, 13, 11, 11, 13, 10, 11, 10, 11, 11, 2, 2]):
                ws.ws.column_dimensions[L(c0 + off)].width = w
        prev_sheet = (name, B0 + BW * (len(fy_days) - 1))
    r.block_of, r.NAV0 = block_of, NAV0
    return working


def write_summary(ssum, r, NAVS):
    """One period: the day-by-day rows, the results by financial year, a chart."""
    fund, day0, days, block_of, NAV0 = r.fund, r.day0, r.days, r.block_of, r.NAV0
    last_col = L(2 + len(days))
    ssum.put(1, 1, f"Holiday NAV: {fund}, {day0:%d-%b-%Y} to {days[-1]:%d-%b-%Y}", "title")
    ssum.put(2, 1, "Day", "label")
    ssum.put(3, 1, "Date", "label")
    ssum.put(3, 2, "=C11", "link", N_DATE)
    labels = ["Holiday NAV", "Actual NAV", "Holiday NAV growth", "Actual NAV growth",
              "Manager's edge (actual - holiday)"]
    for i, t in enumerate(labels, start=4):
        ssum.put(i, 1, t, "label")
    ssum.put(4, 2, f"={NAV0}", "link", N_NAV)
    ssum.put(5, 2, f"=VLOOKUP(B3,{NAVS},2,FALSE)", "link", N_NAV)
    for j, d in enumerate(days):
        c = 3 + j
        cl, pl = L(c), L(c - 1)
        ssum.put(2, c, 1 if j == 0 else f"={pl}2+1", fmt="0")
        ssum.put(3, c, f"=VLOOKUP({cl}$2,$B$12:$C${11 + len(days)},2,FALSE)", fmt=N_DATE)
        sh, c0 = block_of[d]
        ssum.put(4, c, f"={q(sh)}!{L(c0 + 9)}7", "link", N_NAV)
        ssum.put(5, c, f"=VLOOKUP({cl}3,{NAVS},2,FALSE)", "link", N_NAV)
        ssum.put(6, c, f"={cl}4/$B$4-1", fmt=N_RET)
        ssum.put(7, c, f"={cl}5/$B$5-1", fmt=N_RET)
        ssum.put(8, c, f"={cl}7-{cl}6", "key", N_RET)
    ssum.put(10, 3, "days", "label")
    ssum.put(11, 2, 0, fmt="0")
    ssum.put(11, 3, "=Inputs!$B$5", "link", N_DATE)
    for i, d in enumerate(days):
        row = 12 + i
        ssum.put(row, 2, f"=B{row - 1}+1", fmt="0")
        ssum.put(row, 3, d, "in", N_DATE)
    # results table
    heads = ["Period", "From", "To", "Actual NAV growth", "Holiday NAV growth",
             "Manager's edge", "What it says"]
    for c, t in enumerate(heads, 5):
        ssum.put(11, c, t, "label", fill=HEAD, wrap=True)
    periods = [("FY 2023-24", dt.date(2023, 3, 31), dt.date(2024, 3, 31), False),
               ("FY 2024-25", dt.date(2024, 3, 31), dt.date(2025, 3, 31), False),
               ("FY 2025-26", dt.date(2025, 3, 31), dt.date(2026, 3, 31), False),
               ("FY 2026-27 to date", dt.date(2026, 3, 31), "=C" + str(11 + len(days)), False),
               ("Whole period", "=C11", "=C" + str(11 + len(days)), False),
               ("Your own period (edit the dates)", dt.date(2024, 3, 31), dt.date(2026, 3, 31), True)]
    D3 = f"$B$3:${last_col}$3"
    for i, (lab, a, b, custom) in enumerate(periods, start=12):
        ssum.put(i, 5, lab)
        for c, v in ((6, a), (7, b)):
            ssum.put(i, c, v, "link" if isinstance(v, str) else "in", N_DATE, YELLOW if custom else None)
        for c, row in ((8, 5), (9, 4)):
            rng = f"$B${row}:${last_col}${row}"
            ssum.put(i, c, f"=INDEX({rng},MATCH(G{i},{D3},1))/INDEX({rng},MATCH(F{i},{D3},1))-1",
                     fmt=N_RET)
        ssum.put(i, 10, f"=H{i}-I{i}", "key", N_RET)
        ssum.put(i, 11, f'=IF(J{i}>0,"The manager\'s trades added value",'
                        f'"Leaving the day-0 holdings alone would have done better")')
    ssum.put(19, 5, "Each period runs from the last working day on or before 'From' to the "
                    "last on or before 'To'.", "note")
    for c, w in zip("ABCDEFGHIJK", (30, 12, 12, 2, 30, 12, 12, 12, 12, 12, 52)):
        ssum.ws.column_dimensions[c].width = w
    ch = LineChart()
    ch.title = "Actual NAV vs holiday NAV"
    ch.height, ch.width = 9, 24
    ch.y_axis.title = "Rs"
    ch.y_axis.scaling.min = int(min(r.inp.series[d].nav for d in r.all_days) * 0.9 // 100 * 100)
    ch.x_axis.number_format = "mmm-yy"
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.add_data(Reference(ssum.ws, min_col=1, min_row=4, max_col=2 + len(days), max_row=5),
                from_rows=True, titles_from_data=True)
    ch.set_categories(Reference(ssum.ws, min_col=2, min_row=3, max_col=2 + len(days), max_row=3))
    ssum.ws.add_chart(ch, "E21")


# the note under "Year by year", word for word holiday_nav_batch.summary_grid's
YEARS_NOTE = ("A year runs from the last working day on or before 'From' to the last on or before 'To'. "
              "These years keep the period's day-0 holdings; a one-year period starts from that year's own.")


def write_summary_periods(ssum, runs, fy_rows, Y0, T0, NAVS, series, navs_ws=None, n_navs=0):
    """Several periods: the result of each, each year by year, a chart of the
    actual NAV and every period's holiday NAV, and one day table a period (the
    Working sheets read their dates from it)."""
    fund, last = runs[0].fund, max(r.days[-1] for r in runs)
    ssum.put(1, 1, f"Holiday NAV: {fund}, {len(runs)} period{'s' if len(runs) > 1 else ''} to {last:%d-%b-%Y}",
             "title")
    ssum.put(2, 1, "Each period starts from the fund's own portfolio on its day 0. The manager's edge "
                   "is the actual NAV's growth less the holiday NAV's.", "note")
    heads = ["Period", "Day 0", "Last day", "NAV on day 0", "Actual NAV, last day",
             "Holiday NAV, last day", "Actual NAV growth", "Holiday NAV growth", "Manager's edge",
             "What it says"]
    for c, t in enumerate(heads, 1):
        ssum.put(4, c, t, "label", fill=HEAD, wrap=True)
    say = lambda c: (f'=IF({c}>0,"The manager\'s trades added value",'          # noqa: E731
                     f'"Leaving the day-0 holdings alone would have done better")')
    for k, r in enumerate(runs):
        row = 5 + k
        sh, c0 = r.block_of[r.days[-1]]
        ssum.put(row, 1, f"{r.label} (sheet '{r.sheet}')")
        ssum.put(row, 2, f"={r.day0_ref}", "link", N_DATE)
        ssum.put(row, 3, f"={q(sh)}!{L(c0 + 1)}3", "link", N_DATE)
        ssum.put(row, 4, f"={r.NAV0}", "link", N_NAV)
        ssum.put(row, 5, f"={q(sh)}!{L(c0 + 9)}8", "link", N_NAV)
        ssum.put(row, 6, f"={q(sh)}!{L(c0 + 9)}7", "link", N_NAV)
        ssum.put(row, 7, f"=E{row}/D{row}-1", fmt=N_RET)
        ssum.put(row, 8, f"=F{row}/D{row}-1", fmt=N_RET)
        ssum.put(row, 9, f"=G{row}-H{row}", "key", N_RET)
        ssum.put(row, 10, say(f"I{row}"))

    # year by year, read off each period's day table
    ssum.put(Y0, 1, "Year by year", "label")
    for c, t in enumerate(["Period", "Year", "From", "To", "Actual NAV growth", "Holiday NAV growth",
                           "Manager's edge", "What it says"], 1):
        ssum.put(Y0 + 1, c, t, "label", fill=HEAD, wrap=True)
    row = Y0 + 2
    for r in runs:
        a, b = r.trow0, r.trow0 + len(r.days)
        dates = f"${L(r.tcol + 1)}${a}:${L(r.tcol + 1)}${b}"
        for lab, frm, to in fy_rows.get(r.sheet, ()):
            ssum.put(row, 1, r.label)
            ssum.put(row, 2, lab)
            ssum.put(row, 3, frm, "in", N_DATE)
            ssum.put(row, 4, to, "in", N_DATE)
            for c, off in ((5, 3), (6, 2)):                  # actual, holiday
                rng = f"${L(r.tcol + off)}${a}:${L(r.tcol + off)}${b}"
                ssum.put(row, c, f"=INDEX({rng},MATCH(D{row},{dates},1))/"
                                 f"INDEX({rng},MATCH(C{row},{dates},1))-1", fmt=N_RET)
            ssum.put(row, 7, f"=E{row}-F{row}", "key", N_RET)
            ssum.put(row, 8, say(f"G{row}"))
            row += 1
    ssum.put(row, 1, YEARS_NOTE, "note")

    # one day table a period
    for r in runs:
        c = r.tcol
        ssum.put(T0, c, f"{r.label}, from {r.day0:%d-%b-%Y}", "label")
        for off, t in enumerate(["Day", "Date", "Holiday NAV", "Actual NAV", "Manager's edge"]):
            ssum.put(T0 + 1, c + off, t, "label", fill=HEAD, wrap=True)
        D, T, H, A = (L(c + i) for i in range(4))
        a = r.trow0
        ssum.put(a, c, 0, fmt="0")
        ssum.put(a, c + 1, f"={r.day0_ref}", "link", N_DATE)
        ssum.put(a, c + 2, f"={r.NAV0}", "link", N_NAV)
        ssum.put(a, c + 3, f"=VLOOKUP({T}{a},{NAVS},2,FALSE)", "link", N_NAV)
        ssum.put(a, c + 4, f"=({A}{a}/{A}${a}-1)-({H}{a}/{H}${a}-1)", fmt=N_RET)
        for i, d in enumerate(r.days, start=1):
            row = a + i
            sh, c0 = r.block_of[d]
            ssum.put(row, c, f"={D}{row - 1}+1", fmt="0")
            ssum.put(row, c + 1, d, "in", N_DATE)
            ssum.put(row, c + 2, f"={q(sh)}!{L(c0 + 9)}7", "link", N_NAV)
            ssum.put(row, c + 3, f"=VLOOKUP({T}{row},{NAVS},2,FALSE)", "link", N_NAV)
            ssum.put(row, c + 4, f"=({A}{row}/{A}${a}-1)-({H}{row}/{H}${a}-1)", "key", N_RET)
    for c in range(1, 6 * len(runs) + 1):
        ssum.ws.column_dimensions[L(c)].width = {1: 30, 10: 46}.get(c, 13)

    # the actual NAV against each period's holiday NAV, on one date axis
    ch = ScatterChart()
    ch.title = "Actual NAV and the holiday NAV of each period"
    ch.style = 13
    ch.height, ch.width = 10, 26
    ch.y_axis.title = "Rs"
    ch.x_axis.number_format = "mmm-yy"
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    lo = min(series[d].nav for r in runs for d in r.all_days)
    ch.y_axis.scaling.min = int(lo * 0.9 // 10 * 10)
    ch.x_axis.scaling.min = (runs[0].day0 - dt.date(1899, 12, 30)).days
    ch.x_axis.scaling.max = (last - dt.date(1899, 12, 30)).days
    # The actual NAV from the NAVs sheet, every day: the first period's day
    # table covers them all only while every period runs to one end. A fund
    # with no Sept'23 portfolio starts with 2024-2025, which stops a year short.
    if navs_ws is not None and n_navs:
        actual = [(Reference(navs_ws, min_col=1, min_row=4, max_row=3 + n_navs),
                   Reference(navs_ws, min_col=2, min_row=4, max_row=3 + n_navs), "Actual NAV")]
    else:
        R1 = runs[0]
        actual = [(Reference(ssum.ws, min_col=R1.tcol + 1, min_row=R1.trow0, max_row=R1.trow0 + len(R1.days)),
                   Reference(ssum.ws, min_col=R1.tcol + 3, min_row=R1.trow0, max_row=R1.trow0 + len(R1.days)),
                   "Actual NAV")]
    holiday = [(Reference(ssum.ws, min_col=r.tcol + 1, min_row=r.trow0, max_row=r.trow0 + len(r.days)),
                Reference(ssum.ws, min_col=r.tcol + 2, min_row=r.trow0, max_row=r.trow0 + len(r.days)),
                f"Holiday NAV, {r.label}") for r in runs]
    for xs, ys, title in actual + holiday:
        s = Series(ys, xs, title=title)
        s.marker = Marker(symbol="none")
        s.smooth = False
        ch.series.append(s)
    ssum.ws.add_chart(ch, "L4")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--fund", default="HDFC Flexi Cap Fund(G)")
    ap.add_argument("--day0", default="2023-03-31")
    ap.add_argument("--end", default="2026-07-31")
    ap.add_argument("--prices", default="hnav", choices=sorted(h.PRICE_FILES),
                    help="which Morningstar export the Indian closes come from")
    ap.add_argument("--out", default=None)
    ap.add_argument("--manager-method", action="store_true",
                    help="copy the manager's own workbook's method (with --file-prices)")
    ap.add_argument("--file-prices", action="store_true",
                    help="use 'Holiday NAV Prices.xlsx' exactly as it is: no price moves for a split or bonus")
    ap.add_argument("--merger-effective", action="store_true",
                    help="swap a merger's shares on the day it took effect (HDFC Ltd: 1-Jul-2023)")
    ap.add_argument("--merged-from-day0", action="store_true",
                    help="hold a company that later merged away as the company it merged into, "
                         "from day 0 (HDFC Ltd as HDFC Bank)")
    ap.add_argument("--periods", default=None,
                    help="several day 0s, comma separated (2023-03-31,2024-03-31,2025-03-31): one "
                         "workbook, one Working sheet a period, each to --end")
    a = ap.parse_args(argv)
    day0, end = dt.date.fromisoformat(a.day0), dt.date.fromisoformat(a.end)
    if a.periods:
        day0s = sorted(dt.date.fromisoformat(x) for x in a.periods.split(","))
        out = a.out or os.path.join(h.DATA, "results", f"Holiday_NAV_{a.fund.split('(')[0].strip()}_"
                                    + "+".join(f"{d:%b%y}" for d in day0s) + f"-{end:%b%y}.xlsx")
        build_periods(a.fund, day0s, end, out, a.prices, a.merged_from_day0, a.merger_effective,
                      a.file_prices, a.manager_method)
        print(out)
        return
    out = a.out or os.path.join(h.DATA, "results",
                                f"Holiday_NAV_{a.fund.split('(')[0].strip()}_{day0:%b%y}-{end:%b%y}.xlsx")
    build(a.fund, day0, end, out, a.prices, a.merged_from_day0, a.merger_effective, a.file_prices,
          a.manager_method)
    print(out)


if __name__ == "__main__":
    main()
