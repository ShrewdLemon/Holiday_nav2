"""Holiday NAV: what the fund would be worth if its manager had stopped trading.

Freeze the disclosed portfolio on day 0 and let only the things the manager
does not control move it:

  * prices          every holding is marked to its daily close;
  * investor money  each day's net flow buys (or sells) MORE OF THE SAME
                    portfolio, in the proportions it has that morning, and
                    creates (or cancels) units at the day's holiday NAV;
  * expenses        the month's expense ratio is charged on the holiday AUM;
  * dividends       paid in, and put back into the same portfolio;
  * cash            earns a flat rate (4% a year unless told otherwise).

The actual NAV over the same days is the fund with the manager's decisions in
it. Actual ahead of holiday = the trades since day 0 added value; behind = they
cost money. That is the whole idea; everything below is bookkeeping.

WHERE THIS CAME FROM. The manager's workbook (Holiday_NAV_HDFC Flexi_-new.xlsx)
does this twice: once in Excel, as a 20-column block per trading day chained
across 16,370 columns, and once as a run pasted in as values in its 'IT' and
'IT summary' sheets (the "IT run" below; the file does not say who made it or
what IT stands for). The Excel side shows #N/A from day 1 -- its holdings carry
the FUND's ISIN (INF879O01019) in the stock ISIN column, so no price is ever
found. The IT run works, and this engine reproduces it (see match_it() and
tests/test_holiday_nav.py) before departing from it in five places, each one a
setting on Assumptions so the effect of every departure can be measured alone:

  1. day_count      IT charges 1/365 of the expense ratio per TRADING day and
                    grows cash per trading day: ~250 accruals a year, so the
                    holiday fund pays ~2/3 of its fee. The real fund accrues
                    TER every calendar day. We count calendar days.
  2. cash_compounds IT values cash at quantity x 1.000107 -- one day's interest,
                    once, never compounded. We compound.
  3. dividends      IT pays a month's dividends in on the 28th, and only when
                    the 28th is a trading day: Jul-2024 and Jun-2025 (28th on a
                    Sunday/Saturday) were never paid in at all. We pay each
                    month in on its last trading day, every month.
  4. leftover       buying whole shares leaves rupees over each day. IT parks
                    them in a "Rounding Residual Cash" line whose value only
                    ever holds TODAY's leftover, so yesterday's drop out of AUM.
                    We keep them, in cash.
  5. units_from     IT sizes the opening units off the fund's reported AUM but
                    marks the holdings at their disclosed value, which is not
                    the same number (50,787.94 vs 50,839.90 Cr for HDFC Flexi
                    on 31-Mar-2024): the holiday NAV opens 0.1% ABOVE the
                    actual NAV before any price has moved. We size units off
                    the holdings, so both NAVs start equal.

UNITS. Money is in rupees crore (Cr) like every input sheet; 1 Cr = 1e7 Rs.
Shares are counts, prices are Rs per share, NAV is Rs per unit, units are in
crore (Cr / Rs-per-unit = crore units).

SHARE COUNTS ARE ANCHORED ON VALUE. The holdings file and the Morningstar price
export are both split- and bonus-adjusted to the date of export (HDFC Bank's
65.4M shares at Rs 723.95 = its disclosed 4,734.6 Cr, though it closed at
Rs 1,447.90 that day: the 2025 1:1 bonus is already in both). Rather than trust
that every vendor adjusted the same way, each line's day-0 share count is its
DISCLOSED MARKET VALUE / its day-0 close in the price series used here. That
makes day-0 weights exactly the disclosed weights, and keeps shares, prices and
per-share dividends in one basis whatever basis that is. Lines where the
disclosed count disagrees with that by more than 2% are reported, because that
is where a vendor's adjustment and ours part company.
"""
import argparse
import bisect
import calendar
import csv
import dataclasses
import datetime as dt
import gzip
import math
import os
import re
import sys
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(os.path.dirname(HERE), "datadump", "holiday-nav")

CR = 1e7                                   # rupees in a crore

# How old a day-0 close may be and still strike a position at. Day 0 is a
# month-end, often a weekend or holiday (31-Mar-2024 was a Sunday, 29-Mar Good
# Friday); a week covers that and refuses a close from a name that stopped
# trading long before.
LOOKBACK_DAYS = 7


# --------------------------------------------------------------------------
# The assumptions: every place the method has a choice to make
# --------------------------------------------------------------------------

@dataclasses.dataclass(frozen=True)
class Assumptions:
    cash_rate_pct: float = 4.0             # a year, on everything held as cash
    day_count: str = "calendar"            # "calendar" | "trading" (see 1.)
    cash_compounds: bool = True            # False = IT's flat one-day factor (2.)
    dividends: str = "month_end"           # "month_end" | "none" (3.)
    leftover: str = "cash"                 # "cash" | "drop" (4.)
    units_from: str = "holdings"           # "holdings" | "reported_aum" (5.)
    # A close more than this many months old is too old (stale): past the
    # same date that many months on, as Excel's EDATE counts (a close of
    # 31-Jan is good to 28-Feb), the Indian market's holidays not counted.
    # Ten days until asked, Oct-2026: "change the 10 days to 1 month".
    max_stale_months: int = 1
    # What a held share whose last close is more than max_stale_months old
    # becomes. "rebase" (asked for, Oct-2026: "if the price is more than 10
    # days old then rebase it the way the manager does", since made a month):
    # on the first run day its close is that old, it leaves the fund and its value at that last
    # close is spread over everything else, cash included, pro rata -- day 0's
    # rebase (opening_book), done on the day -- and it is never bought back.
    # Until then it is carried at its last close. Market holidays are not
    # counted, and a share listed outside India is never rebased (run, which
    # says why); nor is a share whose gap is a corporate action's, or a
    # company waiting to list (run, `waiting`).
    # "carry": carried at its last close however old, with a note (the
    # engine before Oct-2026).
    stale: str = "rebase"
    # Cash that arrives today -- cash's share of the day's net flow, and the
    # rupees left over from buying whole shares -- earns today's growth too,
    # so the day's cash is (yesterday's cash + today's additions) x growth.
    # Strictly, money paid in at today's close has not earned the days since
    # yesterday's (a Monday inflow would collect Saturday's and Sunday's
    # interest); it was asked for anyway (Oct-2026), so that
    # every rupee in cash grows by the same factor on the day it is counted.
    # The effect is a few paise a day on a fund of thousands of crores.
    # False = additions join after the day's growth (IT's run, and ours
    # before Oct-2026).
    new_cash_grows: bool = True
    # What new units are issued for. "flow_after_costs" (asked for, Oct-2026)
    # issues them for the day's net flow after expense and dividends --
    # the workbook's "Net flow after expense and dividends" / holiday NAV,
    # as the manager's own sheet did. "flow" issues them for the flow alone.
    # The holiday NAV is the same either way: it is worked out from the
    # day's growth (net assets less the flow, over yesterday's net assets),
    # not from units. But under "flow_after_costs" units x holiday NAV is no
    # longer the fund's net assets: the expense is taken out of net assets
    # AND out of the units, and dividends are paid in AND create units.
    units_for: str = "flow_after_costs"
    # Which mix the day's money is split by. "yesterday" (asked for,
    # Oct-2026, and the manager's own sheet's): each holding's share of the
    # fund at YESTERDAY's close, cash included -- the holding % column of the
    # previous day. "today": its share at today's prices before the flow.
    # The two differ by one day's price moves, so "yesterday" leans new money
    # a little toward what fell today and away from what rose.
    weights: str = "yesterday"

    def __post_init__(self):
        for field, ok in (("day_count", ("calendar", "trading")),
                          ("dividends", ("month_end", "none")),
                          ("leftover", ("cash", "drop")),
                          ("units_from", ("holdings", "reported_aum")),
                          ("units_for", ("flow_after_costs", "flow")),
                          ("weights", ("yesterday", "today")),
                          ("stale", ("rebase", "carry"))):
            if getattr(self, field) not in ok:
                raise ValueError(f"{field} must be one of {ok}")


def match_it():
    """The IT run's choices, so its numbers can be reproduced to the paisa.

    Dividends are off rather than 'on the 28th': IT's dividend amounts do not
    come from dividend.xlsx (May-2024 pays in 182.2 Cr where the file gives
    154.0 Cr for the same shares), so they cannot be rebuilt from our inputs.
    Before the first 28th that paid anything (28-May-2024) the two agree.
    """
    return Assumptions(day_count="trading", cash_compounds=False, new_cash_grows=False, units_for="flow",
                       dividends="none", leftover="drop", units_from="reported_aum")


# --------------------------------------------------------------------------
# Inputs, as plain structures (tests build these by hand)
# --------------------------------------------------------------------------

@dataclasses.dataclass
class Line:
    """One row of the day-0 disclosed portfolio."""
    isin: str | None
    name: str
    asset_type: str
    shares: float | None                    # as disclosed; may be None (cash)
    market_value: float                     # Cr, as disclosed


@dataclasses.dataclass(frozen=True)
class Rule:
    """What day 0 does with an asset type (Day 0 Adjustments workbook).

    treatment: "keep" (hold and price it), "cash", or "rebase" (drop it and
    spread its value pro rata over everything kept). only_if_unpriced: the
    workbook's "- if ISIN not available" rows: the treatment applies only to a
    line that has no price; a line that is priced is simply kept.
    """
    treatment: str
    only_if_unpriced: bool = False


@dataclasses.dataclass
class Day:
    nav: float | None                       # actual NAV, Rs
    aum: float | None = None                # actual AUM, Cr
    flow: float | None = None               # net flow, Cr (+ in, - out)


class PriceBook:
    """Daily closes by ISIN, with 'last close on or before'."""

    def __init__(self, by_isin):
        self._d = {}
        for isin, series in by_isin.items():
            ds = sorted(series)
            self._d[isin] = (ds, [series[d] for d in ds])

    def __contains__(self, isin):
        return isin in self._d

    def asof(self, isin, day):
        """(close, date it is from) for the last close on or before `day`."""
        ds, ps = self._d.get(isin, ((), ()))
        i = bisect.bisect_right(ds, day) - 1
        return (ps[i], ds[i]) if i >= 0 else (None, None)

    def first_after(self, isin, day):
        ds, ps = self._d.get(isin, ((), ()))
        i = bisect.bisect_right(ds, day)
        return (ps[i], ds[i]) if i < len(ds) else (None, None)


@dataclasses.dataclass
class Inputs:
    fund: str
    day0: dt.date
    lines: list                             # [Line]
    prices: PriceBook
    series: dict                            # {date: Day}
    expense_ratio: dict                     # {(year, month): annual %}
    dividends: dict                         # {isin: {(year, month): Rs/share}}
    rules: dict                             # {asset type: Rule}
    corporate_actions: list = dataclasses.field(default_factory=list)   # [CorporateAction]
    # the days the Indian market was open (None: every day the fund has a NAV).
    # A fund publishes a NAV on 31 March even when the market is shut that day
    # (31-Mar-2025, Id; 31-Mar-2026, Mahavir Jayanti; 31-Mar-2024, a Sunday),
    # on the last closes it has; the holiday fund does not trade on a day the
    # market does not open, and any flow of that day is booked on the next.
    market_days: frozenset | None = None
    # "month": dividends {isin: {(y, m): Rs}}, paid on the month's last working
    # day; "ex_date": {isin: {date: Rs}}, paid on the ex-date (or the first
    # market day after it), on the shares held that morning
    dividends_by: str = "month"
    # merge_from_day0 (load_inputs): {old ISIN: (merger CorporateAction, old
    # company's day-0 close, new company's day-0 close)} for each merged-away
    # company that is held as the company it merged into from day 0
    day0_swaps: dict = dataclasses.field(default_factory=dict)
    # file_prices (load_inputs): the price file's closes used exactly as they
    # are; the splits and bonuses they are restated for are kept here, out of
    # corporate_actions, since on those prices they change nothing
    file_prices: bool = False
    splits_in_prices: list = dataclasses.field(default_factory=list)
    # manager_method (load_inputs): a flow on a day the run skips is dropped,
    # not booked on the next run day, as the manager's workbook has it
    manager_method: bool = False
    # a day-0 line with no close on or before day 0 but one later (a demerged
    # company or an IPO allotment that lists after the month end) is struck at
    # that first close (True), or counts as having no price, so the day-0
    # rules leave it out and spread its value over the rest (False: the
    # manager's rule, Oct-2026, "until the company gets listed do not use any
    # price" -- holiday_nav_batch.py). Bajel Projects, demerged from Bajaj
    # Electricals ex 14-Sep-2023, sat in 16 funds' Sept-2023 portfolios and
    # first traded on 19-Dec-2023: struck at its first close, the holiday fund
    # would value it on 29-Sep-2023 at a price three months in the future.
    strike_unlisted_at_first_close: bool = True
    # How a day's money becomes whole shares. "floor": rounded down toward
    # minus infinity, so the rupees left over are never negative -- on a sale
    # of 2.3 shares' worth the fund sells 3 and keeps the change. "down": the
    # manager's sheet, =ROUNDDOWN(money x 10^7 / price, 0), toward zero -- it
    # sells 2, and cash goes a few rupees short (asked for, Oct-2026). Over
    # three years of outflows the two differ by a share a holding a sale day:
    # Kotak Flexi's manager holds 1.7% more MRF than "floor" would, and the
    # 3-year holiday NAV is 0.0018 lower for it. See excel_rounddown for why
    # the rounding is Excel's and not Python's.
    shares_rounding: str = "floor"
    # Day 0 in whole shares (True: the manager's Portfolio sheet, "Opening
    # shares" =ROUNDDOWN(opening market value x 10^7 / day-0 price, 0), the
    # cut-off fractions held as cash, so day 0 still adds up to the AUM) or in
    # the fractional shares that make each line exactly its reported value
    # (False). Asked for with shares_rounding="down", Oct-2026. The two are a
    # few rupees a line apart -- one MRF share, Rs 1.4 lakh, is the most.
    day0_whole_shares: bool = False
    # Day 0 as the manager's 1-year sheets have it ('1 Yr (24-25', '1 yr
    # (25-26)' in his Kotak Flexi workbook; asked for, Oct-2026): the
    # PUBLISHED share counts at the published values -- so a line whose
    # published value is not shares x the price file's close starts at its
    # own price (Bharti Airtel partly paid: Rs 1,307.40 on 30-Sep-2024, the
    # file's close Rs 1,312.75) -- while cash still gets the rupees whole
    # shares would have cut off (Portfolio!AM103 = (cash + AZ102) x AM102):
    # they are counted twice, Rs 1.46 lakh in that fund's 2024-25 sheet, one
    # MRF share. Day 1 is then measured against the reported AUM (C3), not
    # the day-0 total, so the double count is a gain on day 1 (day0_aum).
    # Two things are NOT copied, as neither came up in his Kotak or Axis
    # sheets and both would wreck other funds: (1) those sheets take each
    # line's published value unspread (Portfolio!AM, not AX) while the cash
    # is spread, so a fund with lines the day-0 rules leave out (futures, an
    # unpriced REIT) would lose their value on day 1 -- 107 of the batch's
    # one- and two-year runs have such lines; here the published values are
    # spread as the 3-year sheet spreads them. (2) A published count far off
    # the price file's close -- its value over it 25% or more away from the
    # close -- is in another basis: the file restates prices for a later
    # split, bonus or spin-off, and ACE restates Indian share counts but not
    # overseas ones, so Nippon India Japan Equity's Tokyo Electron (6,100
    # shares published at Rs 14,949, the file's Rs 2,966 after its 1:5 split)
    # would lose four fifths of its value overnight. 53 lines in the batch's
    # Sept'24/25 portfolios (splits x2 to x15, Corteva's spin-off x6.7);
    # they start in whole shares at the close. Smaller gaps -- 157 Indian
    # lines whose close the file restated 2-5% for a later rights issue, a
    # few holdings valued at a discount -- keep the published count, as his
    # sheets would, and carry the gap into day 1. Exclusive with
    # day0_whole_shares.
    day0_published: bool = False
    # The manager's sheet on day 1 only: shares bought = ROUNDUP (away from
    # zero) in every holding row but the first (cells X19 down), the first
    # (X18) and every later day ROUNDDOWN -- while the cash beside them is
    # always worked out on ROUNDDOWN (AB = W - ROUNDDOWN(...) x Z). On an
    # outflow day 1 each of those holdings sells one share whose money never
    # reaches cash: Rs 2.16 lakh in Kotak Flexi's 3-year sheet, half of it one
    # MRF share. A slip in the sheet, copied because it was asked for
    # (Oct-2026). "First" is the first kept line of the day-0 portfolio.
    day1_roundup: bool = False
    # Whether the cash that arrives today -- cash's share of the day's flow,
    # the rupees whole shares leave -- earns today's growth; None leaves it to
    # Assumptions.new_cash_grows. The manager's large-cap workbooks (Oct-2026)
    # grow only yesterday's cash and add today's after: their Cash row's
    # "Market Value" is yesterday's x the day's growth factor + its share of
    # the flow, and the leftovers ("Residual Value") join ungrown (DSP Large
    # Cap, 3-Oct-2023: 116.5500 x 1.00042991 - 0.0407 - 0.0014). His Kotak
    # Flexi workbook grew today's too. It is a few thousand rupees a day on a
    # fund of thousands of crores -- Rs 1,811 on DSP's first day -- and it is
    # what kept the batch from his large-cap holiday NAVs past the fourth
    # decimal.
    new_cash_grows: bool | None = None
    # A demerger as the manager's large-cap workbooks (Oct-2026) do it: the
    # new company's shares are ROUNDDOWN(shares held x ratio) -- 564,346 ITC
    # Hotels for DSP Large Cap's 5,643,464 ITC, not 564,346.4 -- and on the
    # day they are credited the parent's holding (%) from yesterday, the
    # weight that splits the day's money, is shared between the two by their
    # value at that day's prices: ITC Hotels took 3.81% of ITC's 5.536%
    # (0.2112), so that day's flow bought 2,013 of its shares. Without it the
    # new company gets none of the day's money until the next day's mix
    # includes it, the parent buys its share instead, and the fund carries a
    # sliver more of the parent than his sheet for the rest of the run -- a
    # few parts in ten million that rise and fall with the two prices, the
    # last thing keeping the batch from his holiday NAVs at the fifth
    # decimal. False: shares x ratio unrounded and no split (his Kotak Flexi
    # workbook, and the engine before).
    demerger_split: bool = False
    # The AUM the portfolio reports for day 0 (Cr), when day 1 is measured
    # against it, as the manager's sheets measure it (C3, the portfolio's
    # 'Scheme AUM'): units = it / NAV on day 0, and day 1's growth and fee are
    # on it. It is the holdings' total rounded to 4 decimals -- Axis Flexi
    # Cap's Sept-2023 portfolio reports 10,971.8086 Cr against holdings of
    # 10,971.808604 -- so it moves the holiday NAV by a few parts in ten
    # billion, but with it the run gives the manager's figure to the last
    # digit. None: units from the day-0 holdings (or, with day0_published,
    # their published total).
    day0_aum: float | None = None
    # {isin: [dates]}: corporate actions known for a share that this run does
    # not apply -- one dated after the period ends, a merger-sheet row with no
    # ISIN or ratio for the new company, a partly paid share with no ordinary
    # share in the price file, a merger NSE lists that the sheet lacks
    # (holiday_nav_batch.pending_actions). Used for one thing: a share with
    # one after its last close is waiting on it and is not rebased
    # (Assumptions.stale), so whether it is cannot turn on where the period
    # happens to end or on a gap in the merger sheet.
    pending: dict = dataclasses.field(default_factory=dict)
    # {new isin: (old isin, new shares per old share, the day the merger took
    # effect)}: a company a merger hands over before it has listed, valued
    # from that day until its own first close at the old company's last close
    # / the ratio -- the old company's price repeated until the new one's
    # comes (asked for, Oct-2026, for Piramal Enterprises -> Piramal Finance,
    # effective 16-Sep-2025, first traded 7-Nov-2025: "repeat the price until
    # the new share price comes"; which mergers: STANDIN_MERGERS). Until it
    # has a close of its own it is bought and sold with none of the day's
    # money -- nobody could trade it -- and its share of that money goes to
    # everything else in proportion to their weights, cash included (run,
    # asked for with it: "the flows that flow into Piramal should be
    # distributed over the portfolio according to the assigned weights of
    # the stocks"). It applies wherever the company
    # is held: received in the merger during the run, or a day-0 line of a
    # portfolio dated between the merger and the listing (25 funds' Sept-2025
    # portfolios hold Piramal Finance at Rs 1,124.20 on 30-Sep-2025, which is
    # exactly Piramal Enterprises' last close of 22-Sep: the funds themselves
    # carried that price). Before, such a company counted for nothing until
    # it listed (the manager's rule for a demerged company, which still holds
    # for one): over the seven weeks Piramal Finance waited, the holiday fund
    # was short by the whole stake (9.1% of Quant BFSI on its Sept-2024 day 0)
    # while the actual fund was not, and a period that ended inside the wait
    # (2024-2025, to 30-Sep-2025) never got it back. A day-0 line left out
    # for want of a price was spread over the rest instead.
    standin: dict = dataclasses.field(default_factory=dict)
    # A merger's new shares in whole shares, as the manager's Saved-format
    # workbook (Dec-2026, "Holiday_NAV_Working_Saved format.xlsb") credits
    # them: ROUNDDOWN(ROUND(old shares x ratio, 8), 0), the same rounding as a
    # demerger (whole_entitlement). False: old shares x ratio unrounded, the
    # engine before. Asked for, Dec-2026, to match that workbook.
    merger_whole_shares: bool = False
    # Where a share rebased after day 0 (Assumptions.stale) goes. True: as
    # the Saved-format workbook does it, into the holdings still priced that
    # day only -- whole extra shares of each, in proportion to their value at
    # the previous close, the rupees whole shares leave to cash -- and its
    # weight in the day's money likewise over those holdings, none to cash.
    # False: over everything, cash included, pro rata with the day's flow
    # (the engine before). Asked for, Dec-2026, to match that workbook; the
    # trigger stays a month without a close (Assumptions.max_stale_months),
    # not the workbook's first day without one, as the user chose.
    rebase_into_holdings: bool = False


def whole_entitlement(x):
    """Whole new shares from a merger or demerger: the Saved-format workbook's
    ROUNDDOWN(ROUND(x, 8), 0). The ROUND rescues a count a hair under a whole
    number by more than excel_rounddown's 15 significant digits forgive:
    999,999.999999998 is 1,000,000 here and 999,999 under ROUNDDOWN alone.
    A single shares x ratio product is never that far off -- 6,000,000 x 1/6
    is exactly 1,000,000.0 in floating point, and excel_rounddown already
    gets it right, though this docstring gave it as the case the ROUND is for
    until a test showed otherwise (Dec-2026) -- but the workbook rounds this
    way, so the run does too, and the two agree on any count it gets."""
    return excel_rounddown(round(x, 8))


def excel_rounddown(x):
    """Excel's =ROUNDDOWN(x, 0): toward zero, on x cut to 15 significant
    digits first. 1839.39e7 / 138.3 is 132,999,999.99999999 as a double, and
    math.trunc makes it 132,999,999; Excel and LibreOffice show and use the
    15 digits they keep, 133,000,000 (Bharat Electronics in Kotak Flexi's
    Sept-2023 portfolio, one share too few otherwise). The manager's sheets
    are worked out that way, and so are the workbooks this repo writes, so
    the CSVs must be too or they stop tying out with them."""
    return math.trunc(float(f"{x:.15g}"))


def excel_roundup(x):
    """Excel's =ROUNDUP(x, 0): away from zero, on the same 15 digits."""
    v = float(f"{x:.15g}")
    return int(math.copysign(math.ceil(abs(v)), v))


@dataclasses.dataclass(frozen=True)
class CorporateAction:
    """A split, bonus, demerger or merger of a holding
    (holiday_nav_supplements: corporate-actions.csv), applied to the share
    count on its ex-date at the ratio it was done in:

      split / bonus   shares x multiplier
      demerger        new company's shares += parent's shares x new_per_old
      merger          new company's shares += old shares x new_per_old;
                      the old company's go to 0

    This is only right when the shares are the fund's real ones and the
    prices are the actual closes (prices="nse"). A price file restated for
    later corporate actions (Morningstar's) already folds them into its
    prices, so on it they are not applied (see load_inputs).
    """
    isin: str
    action: str                             # "Split" | "Bonus" | "Demerger" | "Merger"
    ex: dt.date
    multiplier: float = 1.0
    new: str | None = None
    new_name: str | None = None
    new_per_old: float | None = None
    # file_prices (load_inputs): the ratio as the scheme set it, when
    # new_per_old has been put into the price file's shares
    announced_per_old: float | None = None
    listed: dt.date | None = None           # a demerged company's first close (corporate-actions.csv)


# --------------------------------------------------------------------------
# Day 0: from disclosed lines to a book of positions
# --------------------------------------------------------------------------

CASH = "CASH"                               # the one pooled cash position


def months_after(d, n):
    """`d` moved on `n` calendar months, the day cut to the month's last if
    it has fewer -- Excel's EDATE: 31-Jan-2025 -> 28-Feb-2025."""
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    return dt.date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def _months(n):
    return "a month" if n == 1 else f"{n} months"


def overseas_isin(isin):
    """A share listed outside India, by its ISIN's country (Assumptions.stale
    does not rebase one: run says why). Only a real ISIN -- two letters, a
    check digit last -- counts: the placeholders ACE gives a delisted Indian
    company (EQ816301XXXX, Western Paques) and the tests' toy ISINs are
    Indian."""
    return len(isin) == 12 and isin[:2].isalpha() and isin[:2] != "IN" and isin[-1].isdigit()


def standin_price(inp, isin, day):
    """(price, date of the old company's close it comes from) for a company
    a merger handed over before it listed (Inputs.standin), on a day it has
    no close of its own yet -- else (None, None). The old company's last
    close on or before `day` / the ratio: a line of N old shares became
    N x ratio new ones, and is worth what the N were. However old that close
    is: the new company has no price of its own to go stale, and the old one
    stopped because it merged, not because nobody would trade it."""
    if isin not in inp.standin or inp.prices.asof(isin, day)[0] is not None:
        return None, None
    old, ratio, since = inp.standin[isin]
    p, when = inp.prices.asof(old, day)
    if p is None or day < since or not ratio:
        return None, None
    return p / ratio, when


@dataclasses.dataclass(frozen=True)
class Rebased:
    """A share rebased after day 0 (Assumptions.stale): on `day` it left the
    fund at its last close `price`, from `last`, and its `cr` was spread over
    the rest."""
    day: dt.date
    isin: str
    name: str
    last: dt.date
    price: float
    cr: float


def opening_book(inp, notes, day0_px=None):
    """{isin|CASH: shares} on day 0, plus the closes they were struck at.
    day0_px, if given, is filled with {isin: price} for the lines that start
    at a price other than their day-0 close (Inputs.day0_published).

    Each line is sorted by its rule into kept (priced holdings), cash, or
    rebase. Rebased value is then spread over everything kept, cash included,
    pro rata -- i.e. the rest of the portfolio is scaled back up to 100%.
    """
    kept = defaultdict(float)               # isin -> Cr
    kept_shares = defaultdict(float)        # isin -> published shares of the lines kept
    names = {}
    cash_cr = 0.0
    rebase_cr = 0.0
    p0 = {}
    for ln in inp.lines:
        price, when = (inp.prices.asof(ln.isin, inp.day0) if ln.isin else (None, None))
        if price is not None and (inp.day0 - when).days > LOOKBACK_DAYS:
            price = None                     # a close from weeks ago is no close
        if price is None and ln.isin:
            # merged into before it listed: the old company's last close
            # (Inputs.standin) -- before a first close in the future, and not
            # held to LOOKBACK_DAYS: Piramal Enterprises last traded on
            # 22-Sep-2025, eight days before the Sept-2025 portfolios' day 0
            price, when = standin_price(inp, ln.isin, inp.day0)
            if price is not None:
                old = inp.standin[ln.isin][0]
                notes.append(f"{ln.name}: not listed on {inp.day0}; priced at {STANDIN_MERGERS.get(old, old)}'s "
                             f"last close ({when}, Rs {price:g}) until it lists")
        if price is None and ln.isin in inp.prices and inp.strike_unlisted_at_first_close:
            # listed after day 0's last close (a fresh listing or a demerger
            # stub): strike it at its first close, and say so
            price, when = inp.prices.first_after(ln.isin, inp.day0)
            if price is not None:
                notes.append(f"{ln.name}: no close on/before {inp.day0}, "
                             f"struck at its first ({when}, Rs {price:g})")
        priced = price is not None
        rule = inp.rules.get(ln.asset_type.strip())
        treat = _treatment(rule, priced)
        if rule is None:
            notes.append(f"{ln.name}: asset type {ln.asset_type!r} has no day-0 "
                         f"rule; {'kept, it is priced' if priced else 'held as cash'}")
            treat = "keep" if priced else "cash"
        if treat == "keep" and not priced:
            notes.append(f"{ln.name} ({ln.isin}): {ln.asset_type} with no price; rebased")
            treat = "rebase"
        if treat == "keep":
            kept[ln.isin] += ln.market_value
            # only the kept lines' shares: a futures line carries its
            # underlying's ISIN, and its contracts are not the fund's shares
            kept_shares[ln.isin] += ln.shares or 0.0
            names[ln.isin] = ln.name
            p0[ln.isin] = price
            if ln.shares:
                implied = ln.market_value * CR / price
                if abs(implied / ln.shares - 1) > 0.02:
                    notes.append(f"{ln.name}: disclosed {ln.shares:,.0f} shares, value "
                                 f"implies {implied:,.0f} at Rs {price:g} -- adjustment basis differs")
        elif treat == "cash":
            cash_cr += ln.market_value
        else:
            rebase_cr += ln.market_value

    base = sum(kept.values()) + cash_cr
    if base <= 0:
        raise ValueError("nothing on day 0 could be priced or held as cash")
    scale = (base + rebase_cr) / base
    book = {isin: mv * scale * CR / p0[isin] for isin, mv in kept.items()}
    book[CASH] = cash_cr * scale * CR       # cash is held in rupees at index 1.0
    if inp.day0_whole_shares and inp.day0_published:
        raise ValueError("day0_whole_shares and day0_published are two ways to start; pick one")
    if inp.day0_whole_shares or inp.day0_published:
        # the manager's Portfolio sheet: whole shares, rounded down, the
        # rupees cut off held as cash. Its opening cash is (cash lines + the
        # cut-off) x the spread factor -- R102 x I102 with R102 = R101 + V102
        # -- and the cut-off is already in spread rupees, so it is spread a
        # second time; copied as it is (the factor is 1 for most funds, and
        # the cut-off a few rupees).
        whole, cut = {}, 0.0
        for isin, mv in kept.items():
            whole[isin] = excel_rounddown(book[isin])
            cut += mv * scale - whole[isin] * p0[isin] / CR
        book[CASH] = (cash_cr + cut) * scale * CR
        if inp.day0_whole_shares:
            book.update(whole)
        else:
            # the 1-year sheets: published shares at the published value
            # (Inputs.day0_published says what is and is not copied: a count
            # 25% or more off the close is in another basis)
            for isin, mv in kept.items():
                sh = kept_shares.get(isin, 0.0)
                p_pub = mv * CR / sh if sh > 0 else None
                if p_pub is not None and 0.8 < p_pub / p0[isin] < 1.25:
                    book[isin] = sh * scale
                    if day0_px is not None:
                        day0_px[isin] = p_pub
                else:
                    book[isin] = whole[isin]
                    notes.append(f"{names.get(isin, isin)}: " + (
                        "no share count published" if p_pub is None else
                        f"published share count far off the price file's close (x{p_pub / p0[isin]:.3g}, "
                        f"a later split, bonus or spin-off)") + "; started in whole shares at that close")
    if rebase_cr:
        notes.append(f"rebased {rebase_cr:,.2f} Cr over the rest (x{scale:.6f})")
    return book, names


def _treatment(rule, priced):
    if rule is None:
        return None
    if rule.only_if_unpriced:
        return "keep" if priced else rule.treatment
    return rule.treatment


# --------------------------------------------------------------------------
# The daily loop
# --------------------------------------------------------------------------

def run(inp, a=Assumptions(), end=None, rebased=None):
    """Run the holiday fund from day 0 to `end` (default: the last series day).

    Returns (rows, notes): one dict per day, day 0 first, and plain-English
    notes about anything the data made us decide (stale closes, rebased lines,
    months with no expense ratio). `rebased`, if a list, is filled with a
    Rebased for each share rebased after day 0 (Assumptions.stale), in the
    order they happened -- the working file puts each on its day's block.
    """
    notes = []
    days = run_days(inp, end)
    if inp.day0 not in inp.series or inp.series[inp.day0].nav is None:
        raise ValueError(f"no actual NAV on day 0 ({inp.day0})")
    if inp.shares_rounding not in ("floor", "down"):
        raise ValueError(f"shares_rounding must be 'floor' or 'down', not {inp.shares_rounding!r}")
    flows, _ = run_flows(inp, days, notes)
    er_missing = set()

    day0_px = {}
    book, names = opening_book(inp, notes, day0_px)
    # the manager's first holding row (Inputs.day1_roundup)
    first_row = next((ln.isin for ln in inp.lines if ln.isin in book), None)
    nav0 = inp.series[inp.day0].nav
    cash_index = 1.0                         # value of Rs 1 of day-0 cash

    px = {}                                  # isin -> the close `value` last used
    # a company received in a demerger has no price until it lists (the
    # manager's rule, Oct-2026): its shares are held from the ex-date but
    # count for nothing, and nothing is bought of it, until its first close.
    # The value that left the parent on the ex-date comes back on the
    # listing day. (A price file that carries a value before listing --
    # prices-extra.csv on the NSE basis -- is used as given.) The same went
    # for a company a merger hands over before it has listed, until Oct-2026;
    # one with a stand-in (Inputs.standin: Piramal Finance, merged into on
    # 16-Sep-2025, first traded 7-Nov-2025) is now worth the old company's
    # last close until then, and only one without counts for nothing. Never
    # PriceBook.first_after's 7-Nov close from 16-Sep -- a price nobody could
    # have traded at then.
    demerged = {ca.new for ca in inp.corporate_actions if ca.action in ("Demerger", "Merger")}
    standin_seen = {}                        # isin -> (first day on a stand-in, its last, old close's date)

    # A held share with no close on a run day after day 0 is valued at its last
    # close (prices.asof) for up to a month (max_stale_months); on the first run day its
    # close is older than that it is rebased (Assumptions.stale). Both decided
    # with the user, Oct-2026, after going through the manager's three
    # workbooks: their sheet has no rule for a missing price after day 0 --
    # its price is an exact INDEX/MATCH on the day, so a gap makes
    # ROUNDDOWN(money*10^7/price) divide by zero and every later day errors.
    # It never came up in those workbooks because the funds hold only Indian
    # shares that trade every day; the one time a line stopped (Bharti
    # partly-paid) the manager swapped it into the ordinary share by hand,
    # which holiday_nav_batch.conversion does here. Ours hit a gap in 273
    # fund-periods, nearly all overseas shares on their own market's holidays
    # (Microsoft: 25 days over 3 years), where the last close is the price the
    # fund itself would mark at -- which is why a short gap is carried, not
    # rebased: a rebase sells a share the fund still holds and never buys it
    # back, so rebasing on one US holiday would change the fund's mix for the
    # rest of the period. A month, as asked (ten days at first, then "change
    # the 10 days to 1 month"), market holidays not counted (asked for,
    # Oct-2026: "exempt market holidays"), which is two rules because only
    # one market's holidays are known here:
    #   * an Indian share: a weekday the Indian market was shut
    #     (Inputs.market_days) is not counted: each moves the limit a day
    #     later (National Highways Infra Trust, last close 26-Sep-2023, is
    #     rebased on Mon 30-Oct, not Fri 27-Oct, for Gandhi Jayanti and
    #     Dussehra).
    #   * a share listed outside India is never rebased this way. Its
    #     market's holidays are in no input, and the prices cannot tell a
    #     holiday from a stop. It was decided at ten days, when it mattered:
    #     every gap of more than ten days an overseas share has in the price
    #     data, Sept-2023 to Oct-2026, is a holiday --
    #     Taiwan shut 22-Jan to 3-Feb-2025 and 11-Feb to 23-Feb-2026 for the
    #     Lunar New Year (TSMC and 24 others, 12 days each), Shenzhen for
    #     its own (Midea, CATL, 11 days), Jakarta 28-Mar to 7-Apr-2025 for
    #     Nyepi and Eid -- while all 79 of the Indian shares' are shares that
    #     stopped. Overseas is by ISIN country (overseas_isin): the code is
    #     the issuer's, not always the market's (Bizlink, a Taiwan listing,
    #     is KY), which would only go wrong for an Indian listing with a
    #     foreign ISIN; in the portfolios every line called domestic has an
    #     IN ISIN or a placeholder, and every overseas or ADR line a foreign
    #     one. Bank Central Asia is the case this was asked for:
    #     the only Jakarta share in the price file, so no other share shows
    #     the market was shut; counted in calendar days it was rebased on
    #     7-Apr-2025, a day before it traded again, and moved Franklin Asian
    #     Equity's 2023-2026 holiday NAV by 5.8 points. No holiday lasts a
    #     month, so at a month this only keeps an overseas share that has
    #     truly stopped at its last close, as before -- none in the data has.
    # In the batch of Oct-2026 a month rebases 3 lines in 3 fund-periods:
    # National Highways Infra Trust, 2.3% of SBI Infrastructure, in 2023-2026
    # and 2023-2024 (no trade from 26-Sep to 28-Nov-2023), and Poddar
    # Housing, 0.01% of Bandhan Flexi Cap, which last traded on 30-Jun-2025.
    # Ten days rebased 8, most of them thinly traded shares that were back
    # within two to five weeks (Cube Highways Trust, City Online, Sparkle
    # Gold Rock).
    # Only a share that has simply stopped trading is rebased; one whose
    # gap is a corporate action's is left to it (asked for, Oct-2026: "this
    # condition applies to only stock with no corporate actions", "do not
    # apply this condition for merger and demerger waiting to be listed").
    # So a share with any corporate action of its own -- merger, partly paid
    # conversion, demerger, split, bonus, restated into the prices or not,
    # applied by this run or only known of (Inputs.pending) -- dated after
    # its last close is carried at that close however old: a merging company
    # can stop trading days before its swap, and a demerger parent can be
    # waiting on its child's listing. Whatever the action's date: cut at the
    # run's end, a company suspended ahead of a merger due just after 30-Sep
    # would be rebased in the one-year period and swapped in 2023-2026, and
    # 2023-2024 would stop being 2023-2026's first year day for day. A company received in a merger or demerger has no close until
    # it lists and counts for nothing until then, or is on its stand-in
    # (`demerged`, above), so it is never rebased while it waits. None of the 10 lines the batch rebases has
    # any corporate action; and no merger in the batch finds its company more
    # than a day without a close on the swap day (each partly paid share
    # closes for the last time the day before it becomes an ordinary share),
    # so this guards a company suspended early, not a case seen yet.
    last_day = days[-1] if days else inp.day0
    shut = (None if inp.market_days is None else
            {d for d in (inp.day0 + dt.timedelta(n) for n in range((last_day - inp.day0).days + 1))
             if d.weekday() < 5 and d not in inp.market_days})      # Indian holidays in the run

    def too_old(day, when):
        """Whether a close from `when` is more than max_stale_months old on
        `day`: past the same date that many months on (months_after), the
        Indian market's holidays in between not counted -- each one moves the
        limit a day later."""
        limit = (months_after(when, a.max_stale_months) - when).days
        n = (day - when).days
        if n <= limit:
            return False
        return n - (sum(1 for d in shut if when < d < day) if shut else 0) > limit

    waiting = defaultdict(list)                  # isin -> its corporate actions' dates
    for ca in list(inp.corporate_actions) + list(inp.splits_in_prices):
        waiting[ca.isin].append(ca.ex)
        if ca.new:
            waiting[ca.new].append(ca.ex)
    for isin, ds in inp.pending.items():
        waiting[isin] += ds

    def value(day, idx):
        stale = []
        total = book[CASH] * idx
        for isin, sh in book.items():
            if isin == CASH:
                continue
            p, when = inp.prices.asof(isin, day)
            if p is None and isin in inp.standin:
                # not listed yet: the old company's price repeated, never
                # stale and never rebased (standin_price says why)
                p, when = standin_price(inp, isin, day)
                if p is not None:
                    first, _, _ = standin_seen.get(isin, (day, None, None))
                    standin_seen[isin] = (first, day, when)
                    px[isin] = p
                    total += sh * p
                    continue
            if p is None and isin in demerged:
                px[isin] = 0.0
                continue
            if p is None:
                p, when = inp.prices.first_after(isin, day)
            if too_old(day, when):
                stale.append(isin)
            px[isin] = p
            total += sh * p
        return total / CR, stale

    holdings_cr, _ = value(inp.day0, cash_index)
    if day0_px:                              # published prices (Inputs.day0_published)
        px.update(day0_px)
        holdings_cr = (sum(sh * px[i] for i, sh in book.items() if i != CASH) + book[CASH]) / CR

    def mix(total):
        """Each holding's share of the fund at the closes value() last used."""
        w = {isin: sh * px[isin] / CR / total for isin, sh in book.items() if isin != CASH}
        w[CASH] = book[CASH] * cash_index / CR / total
        return w

    w_prev = mix(holdings_cr)                # yesterday's mix; day 0's to start

    def later(isin, day):
        """Splits and bonuses of `isin` after `day`, multiplied together.
        dividend.xlsx restates every dividend per share to today's share
        (Bajaj Finance's Rs 30 of Jun-2023 reads 3.0 after its 1:2 split and
        4:1 bonus of Jun-2025), so a dividend on the shares held THEN is the
        file's amount x the splits and bonuses still to come. Demergers do not
        restate dividends, so they are not in it. 1.0 on a restated price
        file, where the share counts are in that same basis."""
        return splits_after(inp.corporate_actions, isin, day)
    if a.units_from == "holdings":
        # his sheets measure day 1 against the reported AUM (C3) -- 3-year
        # and 1-year alike -- so what the 1-year sheets count twice on day 0
        # shows up as day 1's gain (Inputs.day0_aum)
        aum0 = (inp.day0_aum if inp.day0_aum is not None else
                sum(ln.market_value for ln in inp.lines) if inp.day0_published else holdings_cr)
        units = aum0 / nav0
    else:
        aum0 = inp.series[inp.day0].aum
        if aum0 is None:
            raise ValueError("units_from='reported_aum' needs an AUM on day 0")
        units = aum0 / nav0
    aum_prev = units * nav0                  # what the fund is, for day 1's fee
    prev_nav = nav0

    month_ends = _last_day_of_each_month(days, inp.series)
    rows = [_row(inp.day0, inp.series[inp.day0].nav,
                 nav0 if inp.day0_published or inp.day0_aum is not None else holdings_cr / units,
                 holdings_cr,
                 units, 0.0, 0.0, 0.0, book[CASH] * cash_index / CR, 0)]
    stale_seen = defaultdict(int)
    prev = inp.day0
    for day in days:
        gap = (day - prev).days if a.day_count == "calendar" else 1
        step = (1 + a.cash_rate_pct / 100) ** (gap / 365)
        cash_index = cash_index * step if a.cash_compounds else step

        # corporate actions: the share count changes at the ratio they were
        # done in (CorporateAction); a merged company's weight goes with it
        credited = []                         # (parent, new) demerged today (Inputs.demerger_split)
        for ca in inp.corporate_actions:
            if not (prev < ca.ex <= day and book.get(ca.isin)):
                continue
            if ca.action in ("Split", "Bonus"):
                book[ca.isin] *= ca.multiplier
            elif ca.action == "Demerger":
                got = book[ca.isin] * ca.new_per_old
                if inp.demerger_split:
                    got = whole_entitlement(got) if inp.merger_whole_shares else excel_rounddown(got)
                    credited.append((ca.isin, ca.new))
                book[ca.new] = book.get(ca.new, 0.0) + got
            elif ca.action == "Merger":
                got = book.pop(ca.isin) * ca.new_per_old
                if inp.merger_whole_shares:
                    got = whole_entitlement(got)
                book[ca.new] = book.get(ca.new, 0.0) + got
                w_prev[ca.new] = w_prev.get(ca.new, 0.0) + w_prev.pop(ca.isin, 0.0)
            if ca.new:
                names.setdefault(ca.new, ca.new_name)
            notes.append(f"{ca.ex}: {names.get(ca.isin, ca.isin)}: {ca.action.lower()}"
                         + (f" into {ca.new_name}" if ca.action == "Merger" else "")
                         + (f", {ca.new_name}" if ca.action == "Demerger" else ""))

        # a share with no close for more than a month (max_stale_months) leaves the fund
        # today at its last close, and that money is spread over the rest
        # with the day's flow: pro rata to yesterday's mix without it (or, on
        # weights="today", today's), cash included, in whole shares, the
        # rupees left over to cash. It is a move inside the fund -- no units
        # are issued for it and the NAV does not see it, but for those
        # rupees, which earn the day's cash growth like any other cash
        # (Assumptions.new_cash_grows).
        spread = 0.0
        if a.stale == "rebase":
            out = {}
            for isin in [i for i in book if i != CASH and book[i] and not overseas_isin(i)]:
                p, when = inp.prices.asof(isin, day)
                if p is None or not too_old(day, when) or any(x > when for x in waiting[isin]):
                    continue
                cr = book.pop(isin) * p / CR
                out[isin] = w_prev.pop(isin, 0.0)
                spread += cr
                if rebased is not None:
                    rebased.append(Rebased(day, isin, names.get(isin, isin), when, p, cr))
                notes.append(f"{day}: {names.get(isin, isin)} ({isin}): no close since {when}, more than "
                             f"{_months(a.max_stale_months)} not counting holidays; its {cr:,.2f} Cr spread over "
                             f"the rest")
            lost = sum(out.values())
            if out and lost < 1 and not inp.rebase_into_holdings:
                w_prev = {k: v / (1 - lost) for k, v in w_prev.items()}
        grows = a.new_cash_grows if inp.new_cash_grows is None else inp.new_cash_grows
        grow = step if grows else 1.0

        before, stale = value(day, cash_index)
        for s in stale:
            stale_seen[s] += 1
        # a company demerged today takes its share of the parent's weight
        # from yesterday, by their value at today's prices
        # (Inputs.demerger_split) -- before the day's money is split by it.
        # Several out of one parent on one day share it all at once, each by
        # its value over the parent's and all of theirs together: Vedanta's
        # four on 15-Jun-2026, split one after another, each took a share of
        # what the last had left the parent and missed his sheet by 1e-5.
        news_of = defaultdict(list)
        for old, new in credited:
            news_of[old].append(new)
        for old, news in news_of.items():
            vo = book.get(old, 0.0) * (px.get(old) or 0.0)
            vn = {n: book.get(n, 0.0) * (px.get(n) or 0.0) for n in news}
            total = vo + sum(vn.values())
            if total > 0 and old in w_prev:
                w = w_prev[old]
                w_prev = {**w_prev, old: w * vo / total}
                for n, v in vn.items():
                    w_prev[n] = w_prev.get(n, 0.0) + w * v / total

        # today's rebase into the holdings still priced today, not cash
        # (Inputs.rebase_into_holdings), after the day's corporate actions as
        # the Saved-format workbook orders them: each survivor takes the
        # rebased value in proportion to its value at the previous close
        # (w_prev), as whole extra shares at today's close, the rupees left
        # over going to cash; and the rebased weight in the day's money goes
        # to the same holdings in the same proportion. With no priced holding
        # left, the whole value goes to cash, as the workbook does.
        if spread and inp.rebase_into_holdings:
            surv = [k for k in book if k != CASH and book[k] > 0 and px.get(k) and w_prev.get(k, 0.0) > 0]
            s = sum(w_prev[k] for k in surv)
            left = spread
            if s > 0:
                for k in surv:
                    share = w_prev[k] / s
                    n = math.floor(spread * share * CR / px[k])
                    book[k] += n
                    left -= n * px[k] / CR
                    w_prev[k] += lost * share
            book[CASH] += left * grow * CR / cash_index
            spread = 0.0

        er = _expense_ratio(inp.expense_ratio, day, er_missing)
        expense = er / 100 * gap / 365 * aum_prev

        divs = 0.0
        if a.dividends != "none" and inp.dividends_by == "ex_date":
            divs = sum(sh * later(isin, day) * sum(v for ex, v in inp.dividends.get(isin, {}).items()
                                                   if prev < ex <= day)
                       for isin, sh in book.items() if isin != CASH) / CR
        elif a.dividends == "month_end" and day in month_ends:
            ym = (day.year, day.month)
            divs = sum(sh * inp.dividends.get(isin, {}).get(ym, 0.0) * later(isin, day)
                       for isin, sh in book.items() if isin != CASH) / CR

        flow = flows.get(day, 0.0)
        invest = flow - expense + divs        # Cr to put to work (or raise) today
        put = invest + spread                 # ... and what today's rebase frees

        # buy/sell in the mix Assumptions.weights says (yesterday's close by
        # default), cash included. Whole shares at today's price, rounded as
        # Inputs.shares_rounding says: floor() leaves rupees over that are
        # never negative, whichever way the money goes; the manager's
        # ROUNDDOWN sells a share less and leaves cash a little short.
        w_now = mix(before) if a.weights == "today" else w_prev
        # a company on a stand-in price (Inputs.standin) has not listed, so
        # none of today's money buys or sells it: its share goes to
        # everything else in proportion to their weights, cash included --
        # the rest scaled back up to 100%, as a rebase does. It would
        # otherwise trade at a price nobody could deal at; on the merger
        # day itself, the old company's weight it takes over goes the same
        # way.
        waits = [i for i in book if i != CASH and standin_price(inp, i, day)[0] is not None]
        lost = sum(w_now.get(i, 0.0) for i in waits)
        if waits and lost < 1:
            w_now = {k: v / (1 - lost) for k, v in w_now.items() if k not in waits}
        whole = excel_rounddown if inp.shares_rounding == "down" else math.floor
        spent = 0.0
        for isin in list(book):
            if isin == CASH:
                continue
            w = w_now.get(isin, 0.0)
            x = put * w * CR / px[isin] if px[isin] else 0.0
            n = n_cash = whole(x) if px[isin] else 0
            if inp.day1_roundup and day == days[0] and isin != first_row and x:
                n = excel_roundup(x)          # the sheet's day-1 slip: cash still on n_cash
            book[isin] += n
            spent += n_cash * px[isin] / CR
        w_cash = w_now.get(CASH, 0.0)
        added = put * w_cash                  # Cr: cash's share of today's money
        spent += added
        if a.leftover == "cash":
            added += put - spent              # ... and the rupees whole shares left
        book[CASH] += added * grow * CR / cash_index

        after, _ = value(day, cash_index)
        w_prev = mix(after)
        # flow is neutral to the NAV by construction: strip it out, and what
        # moved the fund is prices, the fee and the dividends.
        # the day's growth, as the workbook has it: net assets less the flow,
        # over yesterday's net assets (aum_prev starts as units x NAV on day
        # 0, so day 1 is (after - flow) / units whichever way units are sized)
        nav = prev_nav * (after - flow) / aum_prev
        units += (invest if a.units_for == "flow_after_costs" else flow) / nav
        prev_nav = nav
        aum_prev = after
        rows.append(_row(day, inp.series[day].nav, nav, after, units, flow,
                         expense, divs, book[CASH] * cash_index / CR, len(stale)))
        prev = day

    for ym, used in sorted(er_missing):
        notes.append(f"no expense ratio for {ym[0]}-{ym[1]:02d}; used {used[0]}-{used[1]:02d}'s")
    for isin, n in sorted(stale_seen.items(), key=lambda x: -x[1]):
        notes.append(f"{names.get(isin, isin)} ({isin}): close more than {_months(a.max_stale_months)} "
                     f"old on {n} day(s), last close carried")
    for isin, (first, last, when) in sorted(standin_seen.items()):
        old = inp.standin[isin][0]
        notes.append(f"{names.get(isin, isin)} ({isin}): not listed from {first} to {last}; valued at "
                     f"{STANDIN_MERGERS.get(old, old)}'s last close (from {when}), and none of the day's "
                     f"money went into it")
    return rows, notes


def run_days(inp, end=None):
    """The days the holiday fund is run on: after day 0, up to `end`, with an
    actual NAV, and -- when Inputs.market_days is given -- the market open."""
    return sorted(d for d, x in inp.series.items()
                  if d > inp.day0 and (end is None or d <= end) and x.nav is not None
                  and (inp.market_days is None or d in inp.market_days))


def run_flows(inp, days, notes=None):
    """({run day: net flow Cr}, {run day: [days whose flow it carries]}).

    A flow on a day the run skips (a NAV published with the market shut) is
    money that came in all the same: it is booked on the next run day, never
    dropped. A skipped day after the last run day has nowhere to go and is
    left out, as any day after the run's end is."""
    notes = [] if notes is None else notes
    raw = _flows(inp.series, notes)
    out = {d: raw.get(d, 0.0) for d in days}
    carried = defaultdict(list)
    ds = sorted(days)
    for d, f in sorted(raw.items()):
        if d in out or not f or d <= inp.day0 or not ds or d > ds[-1]:
            continue
        if inp.manager_method:
            notes.append(f"{d}: market shut; its flow of {f:,.2f} Cr dropped (manager's method)")
            continue
        nxt = ds[bisect.bisect_right(ds, d)]
        out[nxt] += f
        carried[nxt].append(d)
        notes.append(f"{d}: market shut; its flow of {f:,.2f} Cr booked on {nxt}")
    return out, dict(carried)


def _row(day, actual, holiday, aum, units, flow, expense, divs, cash, stale):
    return {"date": day, "actual_nav": actual, "holiday_nav": holiday,
            "holiday_aum_cr": aum, "units_cr": units, "flow_cr": flow,
            "expense_cr": expense, "dividends_cr": divs, "cash_cr": cash,
            "stale_prices": stale}


def _flows(series, notes):
    """{date: Cr}. A day with NAV and AUM but no flow gets the flow they imply:
    today's AUM less what yesterday's AUM became at today's NAV -- the same
    derivation the IT run's 'Expected AUM' column shows."""
    out = {}
    prev = None
    derived = 0
    for d in sorted(series):
        x = series[d]
        if x.flow is not None:
            out[d] = x.flow
        elif prev is not None and None not in (x.aum, x.nav, prev.aum, prev.nav):
            out[d] = x.aum - prev.aum * x.nav / prev.nav
            derived += 1
        prev = x
    if derived:
        notes.append(f"{derived} day(s) of flow worked out from AUM and NAV")
    return out


def _expense_ratio(table, day, missing):
    """This month's annual expense ratio; the last one before it if the month
    is missing, recorded in `missing` as (month, month used) for the notes."""
    ym = (day.year, day.month)
    if ym in table:
        return table[ym]
    earlier = [k for k in table if k < ym]
    if not earlier:
        raise ValueError(f"no expense ratio on or before {ym}")
    k = max(earlier)
    missing.add((ym, k))
    return table[k]


def _last_day_of_each_month(days, series):
    """The run day each month's dividends land on: its last trading day.

    A month the run stops part-way through is left out -- its dividends may
    have gone ex after the last day we hold the fund -- unless no later day of
    that month exists in the series either (the data simply ends there).
    """
    last = {}
    for d in days:
        last[(d.year, d.month)] = d
    out = set()
    for ym, d in last.items():
        month_end = dt.date(ym[0], ym[1], calendar.monthrange(*ym)[1])
        later_in_month = any(d < s <= month_end for s in series)
        if not later_in_month:
            out.add(d)
    return out


# --------------------------------------------------------------------------
# Reading the input workbooks
# --------------------------------------------------------------------------

def _xlsx_rows(path, sheet=None):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active if sheet is None else wb[sheet]
    return list(ws.iter_rows(values_only=True)), wb.sheetnames


def _header_index(row):
    return {str(v).strip(): i for i, v in enumerate(row) if v is not None}


def load_rules(path):
    """Day 0 Adjustments: Asset Type -> Treatment.

    'Domestic Equities' -> 'Domestic Equities' means keep it; 'Cash', 'Rebase'
    are what they say; a blank treatment (Rights) means keep if it has its own
    price, else rebase -- the workbook's 'add it to the original shares', which
    cannot be done without a rights-to-parent map, comes to the same weight.
    """
    rows, _ = _xlsx_rows(path)
    out = {}
    for r in rows:
        if not r or r[1] in (None, "Asset Type ") or str(r[1]).strip() == "Asset Type":
            continue
        name = str(r[1]).strip()
        treat = (str(r[2]).strip() if r[2] else "")
        cond = bool(re.search(r"if ISIN not available", name, re.I))
        name = re.sub(r"\s*-\s*if ISIN not available\s*$", "", name, flags=re.I).strip()
        if treat.lower() == "cash":
            rule = Rule("cash", cond)
        elif treat.lower() == "rebase":
            rule = Rule("rebase", cond)
        elif treat == "" or treat == name:
            # kept; opening_book rebases a kept line it cannot price
            rule = Rule("keep")
        else:
            raise ValueError(f"day-0 rule for {name!r} says {treat!r}: "
                             "expected Cash, Rebase, the type's own name, or blank")
        out[name] = rule
    return out


def isin_fixes(data=DATA):
    """{instrument name: ISIN} for lines the holdings file sends without one
    (isin-fixes.csv, written by holiday_nav_supplements.py)."""
    path = os.path.join(data, "isin-fixes.csv")
    if not os.path.exists(path):
        return {}
    with open(path, newline="", encoding="utf-8") as fh:
        return {r["name"]: r["isin"] for r in csv.DictReader(fh)}


def load_holdings(path, fund, day0):
    """The fund's disclosed lines for day 0's month, from 'portfolio hn.xlsx'.

    Sheets are one per March ('Mar 24' ...); the one whose PD_Month End is
    day 0's yyyymm is used. The stock's own ISIN is 'PD_Company ISIN no' -- NOT
    'SD_Scheme ISIN', the fund's, which is the column the workbook's Excel side
    picked up and why it never found a price. A line with no ISIN at all (some
    overseas names) takes one from isin-fixes.csv by name.
    """
    import openpyxl
    fixes = isin_fixes(os.path.dirname(path))
    want = day0.year * 100 + day0.month
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        h = _header_index(next(it))
        lines = []
        for r in it:
            if r[h["Scheme Name"]] != fund or r[h["PD_Month End"]] != want:
                continue
            lines.append(Line(
                isin=(r[h["PD_Company ISIN no"]] or fixes.get(r[h["PD_Instrument Name"]])),
                name=r[h["PD_Instrument Name"]],
                asset_type=r[h["PD_Instrument Asset type"]] or "",
                shares=r[h["PD_No of Shares"]],
                market_value=float(r[h["PD_Market Value"]] or 0.0)))
        if lines:
            return lines
    raise ValueError(f"no holdings for {fund!r} at {want} in {path}")


def load_expense_ratio(path, fund):
    """{(y, m): annual %}: one row per fund, one column per yyyymm."""
    rows, _ = _xlsx_rows(path)
    hdr = rows[0]
    for r in rows[1:]:
        if r[0] == fund:
            return {(int(c) // 100, int(c) % 100): float(v)
                    for c, v in zip(hdr[2:], r[2:]) if c is not None and v not in (None, "")}
    raise ValueError(f"{fund!r} not in {path}")


def load_dividends(path):
    """{isin: {(y, m): Rs per share}} from Morningstar's monthly export.

    Header found by its 'ISIN' cell; the row under it carries each column's
    month-end as a date. Names are listed once per exchange with the same
    amounts; the first non-empty value per ISIN and month is kept.
    """
    rows, _ = _xlsx_rows(path)
    hi = next(i for i, r in enumerate(rows) if r and "ISIN" in r)
    isin_col = rows[hi].index("ISIN")
    months = {j: (d.year, d.month) for j, d in enumerate(rows[hi + 1])
              if isinstance(d, dt.datetime)}
    out = defaultdict(dict)
    for r in rows[hi + 2:]:
        isin = r[isin_col] if len(r) > isin_col else None
        if not isinstance(isin, str) or not isin.strip():
            continue
        for j, ym in months.items():
            v = r[j] if j < len(r) else None
            if isinstance(v, (int, float)) and v and ym not in out[isin.strip()]:
                out[isin.strip()][ym] = float(v)
    # names the export does not carry (holiday_nav_supplements.py): overseas
    # shares and merged-away companies. Fills gaps only.
    extra = os.path.join(os.path.dirname(path), "dividends-extra.csv")
    if os.path.exists(extra):
        with open(extra, newline="", encoding="utf-8") as fh:
            for r in csv.DictReader(fh):
                ym = (int(r["yyyymm"]) // 100, int(r["yyyymm"]) % 100)
                out[r["isin"]].setdefault(ym, float(r["amount"]))
    return dict(out)


# The price files a run can take its Indian closes from. Both are Morningstar
# daily-close exports, adjusted to their own export date: prices.csv.gz is the
# Price sheet inside the manager's Holiday NAV workbook (holiday_nav_extract.py),
# prices-allstocks.csv.gz the separate "All stocks prices HH" export
# (holiday_nav_allstocks.py, exported 23-Sep-2026), which is what Parag Parikh
# Flexi Cap is priced from.
#
# prices-hnav.csv.gz is the manager's "Holiday NAV Prices.xlsx"
# (holiday_nav_hnav_inputs.py): restated for splits and bonuses like the other
# two, but run on actual prices -- load_prices(restore=...) multiplies each
# close back up by the splits and bonuses after it, which gives NSE's close.
PRICE_FILES = {"workbook": "prices.csv.gz", "allstocks": "prices-allstocks.csv.gz",
               "nse": "nse-closes.csv", "hnav": "prices-hnav.csv.gz"}

# the price files whose closes are NSE's actual ones once load_prices has
# restored them, and so the ones a run applies corporate actions on
ACTUAL_PRICES = ("nse", "hnav")


def splits_after(actions, isin, day):
    """The splits and bonuses of `isin` after `day`, multiplied together:
    what a close or dividend restated to today's shares is multiplied by to
    be per share held on `day`."""
    m = 1.0
    for ca in actions:
        if ca.isin == isin and ca.action in ("Split", "Bonus") and ca.ex > day:
            m *= ca.multiplier
    return m


def load_prices(path, isins=None, fallback=None, restore=None, extra_fills_only=False,
                us_close_next_day=False, use_extra=True):
    """PriceBook from prices.csv.gz (or prices-allstocks.csv.gz, which adds an
    exchange column); only `isins` if given (a fund holds ~50 of the export's
    6,000-odd names, and the file is 8.6M rows).

    restore: [CorporateAction] -- the file is restated for these splits and
    bonuses, and each close is multiplied back by the ones after its day, so
    the book holds the price the shares actually traded at that day.
    extra_fills_only: prices-extra.csv only fills the days BEFORE the file's
    first close for an ISIN (a demerged company before it lists) instead of
    replacing the ISIN's whole series.
    us_close_next_day: a US share's close on day d is used from the file's
    next day on. "Holiday NAV Prices.xlsx" dates a US close by the US day,
    and New York closes after Mumbai: an Indian fund's NAV for 31-Jul-2026 is
    struck on Microsoft's 30-Jul close, because 31-Jul's is not known until
    the night after. Left on its own date the holiday fund books every US move
    a day before the actual fund does -- a timing gap, not performance, and on
    31-Jul-2026 (Amazon's results, +15% overnight) it is worth ~2 pts of edge
    in Parag Parikh. Shifted, the file's numbers are exactly the Yahoo closes
    the earlier runs used. Tokyo closes before Mumbai, so Suzuki stays as is."""
    by = defaultdict(dict)

    def read(p, only):
        with (gzip.open(p, "rt", encoding="utf-8") if p.endswith(".gz") else open(p, encoding="utf-8")) as fh:
            next(fh)
            for line in fh:
                isin, d, close = line.rstrip("\n").split(",")[:3]
                if only is None or isin in only:
                    by[isin][dt.date.fromisoformat(d)] = float(close)

    read(path, isins)
    if us_close_next_day:
        # dated the next CALENDAR day, not the file's next date for the
        # share: around a US holiday that next date is days later (Thursday
        # 3-Jul-2025's close would wait for Monday 7-Jul), and India's
        # Friday 4-Jul would get Wednesday's close. asof() then gives each
        # Indian day the last US close before it, holidays on either side.
        for isin in [i for i in by if i.startswith("US")]:
            by[isin] = {d + dt.timedelta(days=1): c for d, c in by[isin].items()}
    if restore:
        for isin in {ca.isin for ca in restore if ca.action in ("Split", "Bonus")} & set(by):
            by[isin] = {d: c * splits_after(restore, isin, d) for d, c in by[isin].items()}
    # nse-closes.csv has no partly-paid shares and nothing NSE does not list:
    # those come from the Morningstar export (no corporate actions on them)
    if fallback and isins is not None:
        read(fallback, {i for i in isins if i not in by})
    # holiday_nav_supplements.py's prices, which WIN over the export for every
    # ISIN they cover -- the whole series, never interleaved day by day:
    #   * overseas shares: Yahoo Finance closes in rupees at the previous US
    #     close. The "All stocks" export lists some of them too, but in its own
    #     currency conversion and on the US date; a fund values them the
    #     Indian way, and that is what the supplements build.
    #   * HDFC Ltd (merged into HDFC Bank, Jul-2023): its own NSE close to its
    #     last trading day, then HDFC Bank's close x the merger ratio. An export
    #     that still lists it stops at the merger and would carry that last
    #     close flat for three years.
    # use_extra=False: the manager's own file and nothing else -- it has the
    # overseas closes and HDFC Ltd's, and a demerged company has no price
    # until it lists (run() values it at nothing until then)
    extra = os.path.join(os.path.dirname(path), "prices-extra.csv")
    if use_extra and os.path.exists(extra):
        more = defaultdict(dict)
        with open(extra, newline="", encoding="utf-8") as fh:
            for r in csv.DictReader(fh):
                if isins is None or r["isin"] in isins:
                    more[r["isin"]][dt.date.fromisoformat(r["date"])] = float(r["close"])
        if extra_fills_only:
            # the manager's file has its own overseas closes and HDFC Ltd's;
            # what it lacks is a demerged company before it lists
            for isin, series in more.items():
                first = min(by[isin]) if by.get(isin) else None
                by[isin].update({d: c for d, c in series.items() if first is None or d < first})
        else:
            by.update(more)
    return PriceBook(by)


def load_dividends_hnav(path, actions):
    """{isin: {ex-date: Rs per share}} from dividends-hnav.csv ("Holiday NAV
    Dividend.xlsx", holiday_nav_hnav_inputs.py): one amount per ex-date, as
    declared (Inputs.dividends_by = "ex_date").

    run() takes dividends restated to today's shares, as dividend.xlsx states
    them, and multiplies them by the splits and bonuses after the day it pays
    them in. So each amount here is divided by the splits and bonuses after
    its ex-date: run() then gives back the declared amount -- and, for an
    ex-date on a holiday paid the next market day, divides it by a split that
    fell in between, when the shares held are already the post-split ones."""
    out = defaultdict(lambda: defaultdict(float))
    with open(path, newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            d = dt.date.fromisoformat(r["ex_date"])
            out[r["isin"]][d] += float(r["amount"]) / splits_after(actions, r["isin"], d)
    return {isin: dict(v) for isin, v in out.items()}


def _declared_on_run_days(path, series, day0, data):
    """manager_method: {isin: {ex-date: Rs per share as declared}}, keeping
    only ex-dates that are run days -- the manager's sheet finds a dividend
    by its exact date, so one that goes ex on a day with no NAV is never paid."""
    md = load_market_days(os.path.join(data, PRICE_FILES["nse"]))
    run = {d for d, x in series.items() if d > day0 and x.nav is not None and d in md}
    out = defaultdict(lambda: defaultdict(float))
    with open(path, newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            d = dt.date.fromisoformat(r["ex_date"])
            if d in run:
                out[r["isin"]][d] += float(r["amount"])
    return {isin: dict(v) for isin, v in out.items()}


def load_market_days(path):
    """The days NSE traded: every date nse-closes.csv has a close on."""
    with open(path, newline="", encoding="utf-8") as fh:
        return frozenset(dt.date.fromisoformat(r["date"]) for r in csv.DictReader(fh))


def load_corporate_actions(path, held):
    """[CorporateAction] from corporate-actions.csv for the ISINs in `held`
    and for any company a demerger or merger of one of them hands over."""
    if not os.path.exists(path):
        return []
    with open(path, newline="", encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    num = lambda v: float(v) if v not in ("", None) else None   # noqa: E731
    keep, isins = [], set(held)
    for r in sorted(rows, key=lambda r: r["ex_date"]):
        if r["isin"] in isins:
            keep.append(CorporateAction(isin=r["isin"], action=r["action"],
                                        ex=dt.date.fromisoformat(r["ex_date"]),
                                        multiplier=num(r["multiplier"]) or 1.0,
                                        new=r["new_isin"] or None, new_name=r["new_company"] or None,
                                        new_per_old=num(r["new_per_old"]),
                                        listed=dt.date.fromisoformat(r["listed"]) if r.get("listed") else None))
            if r["new_isin"]:
                isins.add(r["new_isin"])
    return keep


def load_series(path, fund):
    """{date: Day} and {date: reference holiday NAV} from fund-series.csv."""
    series, ref = {}, {}
    num = lambda s: float(s) if s not in ("", None) else None   # noqa: E731
    with open(path, newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            if r["fund"] != fund:
                continue
            d = dt.date.fromisoformat(r["date"])
            series[d] = Day(nav=num(r["nav"]), aum=num(r["aum"]), flow=num(r["flow"]))
            if num(r.get("reference_holiday_nav")):
                ref[d] = num(r["reference_holiday_nav"])
    if not series:
        raise ValueError(f"{fund!r} not in {path}")
    return series, ref


def merge_from_day0(lines, actions, prices, day0):
    """Hold a company that later merged away as the company it merged into,
    from day 0 (the manager's rule, Oct-2026: "HDFC Ltd merged with HDFC
    Bank and the company doesn't exist -- use HDFC Bank's prices and shares,
    not HDFC Ltd's").

    Day 0 stays as disclosed (the manager, Oct-2026: "day 0 should be kept
    the same"): the line keeps its day-0 market value, and that value buys
    the new company's shares at the new company's day-0 close. HDFC Ltd in
    Parag Parikh: Rs 2,526.39 Cr / HDFC Bank's Rs 1,609.55 = 1,56,96,241 HDFC
    Bank shares -- not HDFC Ltd's 96,22,504 x 42/25 = 1,61,65,807, which would
    be worth Rs 75.6 Cr more than the line disclosed (HDFC Ltd traded 2.9%
    below its swap value on 31-Mar-2023) and change day 0's net assets and
    units. The merger is then no longer a corporate action, and the old
    company's prices and dividends are unused.

    Returns (lines, actions without those mergers, {old ISIN: (action, old
    close, new close)})."""
    swaps = {}
    for ca in actions:
        if ca.action == "Merger" and ca.ex > day0:
            p_old, _ = prices.asof(ca.isin, day0)
            p_new, _ = prices.asof(ca.new, day0)
            if p_old and p_new:
                swaps[ca.isin] = (ca, p_old, p_new)
    out = []
    for ln in lines:
        if ln.isin not in swaps:
            out.append(ln)
            continue
        ca, p_old, p_new = swaps[ln.isin]
        out.append(dataclasses.replace(
            ln, isin=ca.new, shares=ln.market_value * CR / p_new,
            name=f"{ca.new_name} (was {ln.name.split(' - ')[0].rstrip('.')}: "
                 f"merged {ca.ex:%b-%Y}, {ca.new_per_old:g} shares per share)"))
    return out, [ca for ca in actions if ca.isin not in swaps], swaps


# The day each merger took effect, where it is not the day the old company
# stopped trading. HDFC Ltd -> HDFC Bank took effect on 1-Jul-2023 (the
# companies' announcement of 30-Jun-2023); HDFC Ltd traded on to 12-Jul and
# the record date for the swap was 13-Jul, which is corporate-actions.csv's
# ex-date. load_inputs(merger_effective=True) swaps on the effective date.
# Piramal Enterprises -> Piramal Finance, 1 for 1: effective 16-Sep-2025
# (merger_demerger_final.xlsx, the manager's sheet); PEL traded on to
# 22-Sep and the record date was 23-Sep, corporate-actions.csv's ex-date.
MERGER_EFFECTIVE = {"INE001A01036": dt.date(2023, 7, 1),
                    "INE140A01024": dt.date(2025, 9, 16)}

# The mergers whose new company, until it lists, is valued at the old
# company's last close (Inputs.standin): the old company's ISIN and the name
# the pages call it by (a Sept-2025 portfolio holds only the new company,
# so has no line to take the old one's name from). Asked
# for Piramal Enterprises -> Piramal Finance only (Oct-2026). The one other
# merger in the batch's portfolios that hands over a company before it
# lists is Max Ventures -> Max Estates (effective 31-Jul-2023, Max Estates
# first traded 30-Oct-2023), held unlisted in 26 Sept-2023 portfolios: left
# as it was -- no price on day 0, so left out and spread over the rest --
# until it is asked for too.
STANDIN_MERGERS = {"INE140A01024": "Piramal Enterprises Ltd"}


def to_file_shares(actions):
    """(demergers and mergers with their ratio in the price file's shares,
    the splits and bonuses) -- for a run on "Holiday NAV Prices.xlsx" as it
    is, restated for every later split and bonus (file_prices).

    On those prices a split or bonus changes nothing: the fund holds the
    FILE's shares (day-0 value / the file's day-0 close), already as many as
    every later split and bonus will make them, and the price never jumps.
    A demerger or merger is not in the prices, so it still changes the share
    count -- but in file shares, which are the real shares x the splits and
    bonuses still to come. So the scheme's ratio is multiplied by the new
    company's splits and bonuses after the ex-date and divided by the old
    one's:
        Reliance -> Jio Financial, 1 for 1: Reliance's prices are halved for
        its 1:1 bonus of Oct-2024 and Jio's are not, so 0.5 Jio share per
        Reliance share in the file -- the same Rs value as 1 for 1 at the
        prices actually traded.
        HDFC Ltd -> HDFC Bank, 42 for 25 (1.68): HDFC Bank's prices are
        halved for its 1:1 bonus of Aug-2025, so 3.36.
    """
    splits = [ca for ca in actions if ca.action in ("Split", "Bonus")]
    out = []
    for ca in actions:
        if ca.action not in ("Demerger", "Merger"):
            continue
        k = splits_after(splits, ca.new, ca.ex) / splits_after(splits, ca.isin, ca.ex)
        out.append(dataclasses.replace(ca, new_per_old=ca.new_per_old * k,
                                       announced_per_old=ca.new_per_old))
    return out, splits


def load_inputs(fund, day0, data=DATA, prices="nse", merged_from_day0=False,
                merger_effective=False, file_prices=False, manager_method=False):
    """merged_from_day0: a company held on day 0 that later merged away is
    held as the company it merged into from day 0 (merge_from_day0).
    merger_effective: a merger swaps the shares on the day it took effect
    (MERGER_EFFECTIVE) instead of the record date -- the manager's rule for
    Parag Parikh (Oct-2026): the day-0 portfolio as it is until 30-Jun-2023,
    HDFC Ltd at 0 and HDFC Bank x 42/25 from 1-Jul-2023, at HDFC Bank's
    prices, though HDFC Ltd still traded to 12-Jul.
    file_prices (prices="hnav" only): the manager's rule (Oct-2026), "no
    price difference for any corporate action -- the prices as they are in
    Holiday NAV Prices": the file's closes are used exactly as they are, not
    multiplied back for later splits and bonuses, and the share counts are
    in the file's terms (to_file_shares).
    manager_method (with file_prices): copies the manager's own Parag Parikh
    workbook ("Holiday_NAV_Parag parikh Flexi_.xlsx", Oct-2026), which the
    manager asked to be matched alongside the corrected run. Five choices,
    each reproduced here because the manager's sheet makes it, not because
    it is right -- the comparison workbook says what each one costs:
      1. a merger's ratio as announced, on the price file's shares (HDFC Bank
         1.68 per HDFC Ltd share though the file halves HDFC Bank's price
         for its Aug-2025 bonus; right is 3.36);
      2. a demerged company credited only on its listing day, at the
         announced ratio on the parent's file shares (Jio 1 per Reliance
         file share; right is 0.5);
      3. dividends as declared, paid on the file's shares, not divided by
         later splits and bonuses;
      4. a dividend whose ex-date is not a run day not paid at all;
      5. the manager's own daily flows (manager-flows.csv, from their Flows
         sheet) to the last day it has one, a blank being 0, and a flow on
         a day the market was shut dropped, not booked on the next day.
    With all five the run matches the manager's holiday NAV on every day to
    within 0.01 bp."""
    series, ref = load_series(os.path.join(data, "fund-series.csv"), fund)
    # holiday_nav_series.py: AMFI's NAV for every day, and flows for the days
    # the manager's workbook does not cover. A day both have keeps the
    # workbook's daily FLOW (never replaced by a monthly one worked out from
    # AUM) but takes AMFI's NAV, the official one.
    extra = os.path.join(data, "fund-series-extra.csv")
    if os.path.exists(extra):
        try:
            more, _ = load_series(extra, fund)
        except ValueError:
            more = {}
        for d, x in more.items():
            if d not in series:
                series[d] = x
            elif x.nav is not None:
                series[d].nav = x.nav
    lines = load_holdings(os.path.join(data, "portfolio hn.xlsx"), fund, day0)
    held = {ln.isin for ln in lines if ln.isin}
    # corporate actions only on the actual-price basis (CorporateAction)
    actions = load_corporate_actions(os.path.join(data, "corporate-actions.csv"), held) \
        if prices in ACTUAL_PRICES else []
    if merger_effective:
        actions = [dataclasses.replace(ca, ex=MERGER_EFFECTIVE[ca.isin])
                   if ca.action == "Merger" and ca.isin in MERGER_EFFECTIVE else ca
                   for ca in actions]
        actions.sort(key=lambda ca: ca.ex)
    all_actions = actions                   # dividends are restated by every split
    # what happened on or before day 0 is already in the day-0 portfolio. A
    # run from 31-Mar-2024 holds no Reliance it could get Jio Financial for
    # (Jul-2023), and if the action were kept the Working sheet would apply it
    # on the first block on or after its date -- day 1 -- crediting Jio shares
    # a year late (holiday_nav_working_xlsx.py places an action on the first
    # run day >= its ex-date). The earlier splits still restate the price
    # file's closes and dividends, so those keep all_actions.
    actions = [ca for ca in actions if ca.ex > day0]
    wanted = held | {ca.new for ca in actions if ca.new}
    hnav = prices == "hnav"
    file_prices = file_prices and hnav
    splits = []
    if file_prices:
        actions, splits = to_file_shares(actions)
    book = load_prices(os.path.join(data, PRICE_FILES[prices]), wanted,
                       fallback=os.path.join(data, PRICE_FILES["allstocks"]) if prices == "nse" else None,
                       restore=all_actions if hnav and not file_prices else None,
                       extra_fills_only=hnav, use_extra=not hnav,
                       # the manager's choice (Oct-2026): a US close on its own date,
                       # the same date as the Indian closes beside it
                       us_close_next_day=False)
    if manager_method and file_prices:
        actions = sorted([dataclasses.replace(ca, new_per_old=ca.announced_per_old,
                                              ex=ca.listed if ca.action == "Demerger" and ca.listed else ca.ex)
                          for ca in actions], key=lambda ca: ca.ex)
        mf = os.path.join(data, "manager-flows.csv")
        theirs = {}
        with open(mf, newline="", encoding="utf-8") as fh:
            for r in csv.DictReader(fh):
                if r["fund"] == fund:
                    theirs[dt.date.fromisoformat(r["date"])] = float(r["flow_cr"]) if r["flow_cr"] else None
        last = max((d for d, f in theirs.items() if f is not None), default=None)
        for d, x in series.items():
            if last and day0 < d <= last:
                x.flow = theirs.get(d) or 0.0
    swaps = {}
    if merged_from_day0:
        lines, actions, swaps = merge_from_day0(lines, actions, book, day0)
    # merged into a company that lists only later (corporate-actions.csv's
    # `listed`: Piramal Finance): the old company's price repeated until
    # then (Inputs.standin), at the ratio the run swaps at -- in the price
    # file's shares on file_prices
    standin = {ca.new: (ca.isin, ca.new_per_old, ca.ex) for ca in actions
               if ca.action == "Merger" and ca.isin in STANDIN_MERGERS and ca.listed and ca.listed > ca.ex
               and ca.new_per_old}
    return Inputs(
        fund=fund, day0=day0, lines=lines, corporate_actions=actions, day0_swaps=swaps,
        file_prices=file_prices, splits_in_prices=splits, standin=standin,
        prices=book,
        series=series,
        expense_ratio=load_expense_ratio(os.path.join(data, "Expense Ratio 1.xlsx"), fund),
        # the manager's dividend file goes with the manager's price file
        # restated to today's shares by every split and bonus, which on file
        # prices are exactly the file's shares (run()'s later() is then 1)
        dividends=(_declared_on_run_days(os.path.join(data, "dividends-hnav.csv"), series, day0, data)
                   if manager_method and file_prices else
                   load_dividends_hnav(os.path.join(data, "dividends-hnav.csv"), all_actions) if hnav
                   else load_dividends(os.path.join(data, "dividend.xlsx"))),
        manager_method=manager_method and file_prices,
        dividends_by="ex_date" if hnav else "month",
        market_days=load_market_days(os.path.join(data, PRICE_FILES["nse"])) if hnav else None,
        rules=load_rules(os.path.join(data, "Day 0 Adjustements for Holiday NAV 1.xlsx")),
    ), ref


# --------------------------------------------------------------------------
# Reading the answer
# --------------------------------------------------------------------------

def period(rows, start, end):
    """Actual and holiday return between the last rows on/before two dates,
    and the manager's edge: actual minus holiday, in percentage points."""
    def at(d):
        cand = [r for r in rows if r["date"] <= d]
        return cand[-1] if cand else None
    a, b = at(start), at(end)
    if a is None or b is None or a is b:
        return None
    act = b["actual_nav"] / a["actual_nav"] - 1
    hol = b["holiday_nav"] / a["holiday_nav"] - 1
    return {"from": a["date"], "to": b["date"], "actual": act, "holiday": hol,
            "edge_pts": (act - hol) * 100}


def write_rows(rows, path):
    cols = list(rows[0])
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=cols)
        w.writeheader()
        for r in rows:
            w.writerow({k: (v.isoformat() if isinstance(v, dt.date) else
                            (round(v, 6) if isinstance(v, float) else v)) for k, v in r.items()})


def main(argv=None):
    ap = argparse.ArgumentParser(description="Holiday NAV for one fund from one day 0.")
    ap.add_argument("--fund", default="HDFC Flexi Cap Fund(G)")
    ap.add_argument("--day0", default="2024-03-31", help="the disclosed portfolio's date")
    ap.add_argument("--end", default=None)
    ap.add_argument("--match-it", action="store_true",
                    help="IT's choices (trading-day fees, flat cash, no dividends...)")
    ap.add_argument("--data", default=DATA)
    ap.add_argument("--prices", default="workbook", choices=sorted(PRICE_FILES),
                    help="which Morningstar export the Indian closes come from")
    ap.add_argument("--out", default=None, help="CSV of the daily rows")
    a = ap.parse_args(argv)

    day0 = dt.date.fromisoformat(a.day0)
    end = dt.date.fromisoformat(a.end) if a.end else None
    inp, ref = load_inputs(a.fund, day0, a.data, a.prices)
    rows, notes = run(inp, match_it() if a.match_it else Assumptions(), end)

    for n in notes:
        print("note:", n, file=sys.stderr)
    last = rows[-1]["date"]
    print(f"\n{a.fund}  day 0 {day0}  ->  {last}  ({len(rows) - 1} trading days)")
    windows = [(day0, last)]
    y = day0.year + (1 if day0.month >= 4 else 0)
    while dt.date(y, 3, 31) < last:          # each Indian financial year inside
        windows.append((max(day0, dt.date(y - 1, 3, 31)), dt.date(y, 3, 31)))
        y += 1
    for s, e in windows:
        p = period(rows, s, e)
        if p:
            print(f"  {p['from']} -> {p['to']}:  actual {p['actual']:+.2%}  "
                  f"holiday {p['holiday']:+.2%}  manager's edge {p['edge_pts']:+.2f} pts")
    if ref:
        diffs = [abs(r["holiday_nav"] - ref[r["date"]]) for r in rows if r["date"] in ref]
        if diffs:
            print(f"  vs IT's holiday NAV: max |diff| {max(diffs):.4f}, "
                  f"last day ours {rows[-1]['holiday_nav']:.4f} / IT {ref.get(last, float('nan')):.4f}")
    out = a.out or os.path.join(a.data, "results",
                                f"{re.sub(r'[^A-Za-z0-9]+', '-', a.fund).strip('-')}"
                                f"_{day0}{'_it' if a.match_it else ''}.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    write_rows(rows, out)
    print(f"  daily rows -> {os.path.relpath(out)}")


if __name__ == "__main__":
    main()
