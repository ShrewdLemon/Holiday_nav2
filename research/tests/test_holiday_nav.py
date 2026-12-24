"""Holiday NAV: the bookkeeping, held to answers that can be worked on paper.

The method is small; what goes wrong in it is bookkeeping -- a flow that moves
the NAV, a fee charged on the wrong number of days, cash that stops earning, a
dividend that lands on a weekend and is never paid in. Each of those happened
in the manager's workbook or in the IT run it carries, and each has a test
here on a toy fund where the right answer is arithmetic.

The last test runs the real HDFC Flexi Cap inputs with IT's own choices and
holds the result to IT's published holiday NAV. It needs prices.csv.gz, which
is regenerated from the Release workbook (holiday_nav_extract.py) rather than
committed, and is skipped without it.
"""
import dataclasses
import datetime as dt
import math
import os
import sys

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "pipeline"))
import holiday_nav as h                                    # noqa: E402

D0 = dt.date(2024, 3, 28)                    # a Thursday
KEEP = {"Equity": h.Rule("keep"), "Cash": h.Rule("cash"),
        "REIT": h.Rule("rebase", only_if_unpriced=True), "AIF": h.Rule("rebase")}
QUIET = h.Assumptions(cash_rate_pct=0.0)     # no cash interest unless a test wants it


def trading_days(start, n):
    out, d = [], start
    while len(out) < n:
        d += dt.timedelta(days=1)
        if d.weekday() < 5:
            out.append(d)
    return out


def fund(lines, prices, days, *, nav0=10.0, flows=None, er=0.0, divs=None, rules=KEEP):
    """A toy fund: `prices` is {isin: close or [close per day incl. day 0]}."""
    book = {}
    for isin, p in prices.items():
        ps = p if isinstance(p, list) else [p] * (len(days) + 1)
        book[isin] = dict(zip([D0] + days, ps))
    series = {D0: h.Day(nav=nav0)}
    for d in days:
        series[d] = h.Day(nav=nav0, flow=(flows or {}).get(d, 0.0))
    months = {(d.year, d.month) for d in [D0] + days}
    return h.Inputs(fund="toy", day0=D0, lines=lines, prices=h.PriceBook(book),
                    series=series, expense_ratio={m: er for m in months},
                    dividends=divs or {}, rules=rules)


def stock(isin, cr, shares=None, kind="Equity"):
    return h.Line(isin=isin, name=isin, asset_type=kind, shares=shares, market_value=cr)


def cash(cr):
    return h.Line(isin=None, name="TREPS", asset_type="Cash", shares=None, market_value=cr)


# --------------------------------------------------------------------------

def test_nothing_moves_so_the_nav_does_not():
    days = trading_days(D0, 5)
    rows, _ = h.run(fund([stock("A", 60.0), cash(40.0)], {"A": 100.0}, days), QUIET)
    assert all(r["holiday_nav"] == pytest.approx(10.0, abs=1e-12) for r in rows)


def test_the_nav_follows_the_frozen_portfolio_at_its_day0_weights():
    """60% in A, 40% in B. A doubles, B is flat: the fund is up 60%."""
    days = trading_days(D0, 1)
    rows, _ = h.run(fund([stock("A", 60.0), stock("B", 40.0)],
                         {"A": [100.0, 200.0], "B": 50.0}, days), QUIET)
    assert rows[-1]["holiday_nav"] == pytest.approx(16.0)


def test_a_flow_buys_more_of_the_same_and_does_not_move_the_nav():
    """The same price path with and without a 500 Cr inflow on a 100 Cr fund:
    the NAV must not care, and the units must grow by flow / NAV.

    'Not care' to within whole-share rounding: the few rupees a flow cannot
    buy a whole share with sit in cash, which does not move with A and B, so
    the two paths part by a few parts in 1e8 after the flow. A flow that moved
    the NAV for real would show at 1e-2.

    This holds when money is split by TODAY's mix (weights="today"). Split
    by yesterday's (the default, as asked for), a flow tilts the fund back
    toward yesterday's weights and does move the NAV a little -- see the
    next test."""
    days = trading_days(D0, 3)
    px = {"A": [100.0, 110.0, 99.0, 120.0], "B": [20.0, 19.0, 22.0, 21.0]}
    lines = [stock("A", 70.0), stock("B", 30.0)]
    today = dataclasses.replace(QUIET, weights="today")
    still, _ = h.run(fund(lines, px, days), today)
    busy, _ = h.run(fund(lines, px, days, flows={days[1]: 500.0}), today)
    for a, b in zip(still, busy):
        assert b["holiday_nav"] == pytest.approx(a["holiday_nav"], rel=1e-6)
    nav = busy[2]["holiday_nav"]
    assert busy[2]["units_cr"] - busy[1]["units_cr"] == pytest.approx(500.0 / nav)


def test_new_units_are_for_the_flow_after_expense_and_dividends():
    """New units = (flow - expense + dividends) / holiday NAV, as the
    workbook's Q8/V7; the holiday NAV itself does not depend on it."""
    days = trading_days(D0, 2)
    inp = fund([stock("A", 100.0)], {"A": [100.0, 103.0, 101.0]}, days,
               flows={days[0]: 40.0, days[1]: -15.0}, er=1.5)
    costs, _ = h.run(inp, QUIET)
    plain, _ = h.run(inp, dataclasses.replace(QUIET, units_for="flow"))
    for a, b in zip(costs, plain):
        assert a["holiday_nav"] == pytest.approx(b["holiday_nav"], rel=1e-12)
    for prev, r in zip(costs, costs[1:]):
        assert r["units_cr"] - prev["units_cr"] == pytest.approx(
            (r["flow_cr"] - r["expense_cr"] + r["dividends_cr"]) / r["holiday_nav"], rel=1e-12)


def test_by_default_money_is_split_by_yesterdays_mix():
    """Day 1: A doubles, B is flat, so yesterday's 50/50 is 67/33 today, and
    100 Cr comes in on a 100 Cr fund. Day 2: A falls back to 100.
    Yesterday's mix puts 50 Cr in each: day 2 is 175 Cr, NAV 15 x 175/250 = 10.5.
    Today's mix puts 66.7 / 33.3: day 2 is 166.7 Cr, NAV 10.0."""
    days = trading_days(D0, 2)
    inp = fund([stock("A", 50.0), stock("B", 50.0)], {"A": [100.0, 200.0, 100.0], "B": 100.0}, days,
               flows={days[0]: 100.0})
    yday, _ = h.run(inp, QUIET)
    tday, _ = h.run(inp, dataclasses.replace(QUIET, weights="today"))
    assert yday[2]["holiday_nav"] == pytest.approx(10.5, rel=1e-6)
    assert tday[2]["holiday_nav"] == pytest.approx(10.0, rel=1e-6)


def test_an_outflow_sells_whole_shares_and_never_overdraws():
    """Selling floors the share count, so slightly more is raised than asked;
    the rupees over go to cash and every position stays positive."""
    days = trading_days(D0, 1)
    inp = fund([stock("A", 50.0), stock("B", 50.0)], {"A": 333.0, "B": 77.0}, days,
               flows={days[0]: -60.0})
    rows, _ = h.run(inp, QUIET)
    assert rows[-1]["holiday_aum_cr"] == pytest.approx(40.0, abs=1e-6)
    assert rows[-1]["cash_cr"] >= 0.0
    assert rows[-1]["holiday_nav"] == pytest.approx(10.0, rel=1e-9)


def test_excel_rounddown_cuts_to_15_digits_then_toward_zero():
    """133,000,000 is 132,999,999.99999999 as a double; Excel says 133,000,000."""
    assert h.excel_rounddown(1839.39 * 1e7 / 138.3) == 133_000_000
    assert h.excel_rounddown(294.772 * 1e7 / 1228.21666666667) == 2_399_999
    assert h.excel_rounddown(-0.172981985466709 * 1e7 / 796.76) == -2171     # toward zero, not -2172


def test_whole_entitlement_rounds_to_8_places_before_cutting_to_whole_shares():
    """A merger's or demerger's new shares, as the Saved-format workbook
    (Dec-2026) credits them: ROUNDDOWN(ROUND(old x ratio, 8), 0). A count a
    hair under a whole number, further off than excel_rounddown's 15
    significant digits forgive, is the whole number; ROUNDDOWN alone would
    credit a share short. Everything else is still cut, never rounded up."""
    assert h.excel_rounddown(999_999.999999998) == 999_999               # the share it would lose
    assert h.whole_entitlement(999_999.999999998) == 1_000_000
    assert h.whole_entitlement(6_000_000 * (1 / 6)) == 1_000_000         # exact in floating point anyway
    assert h.whole_entitlement(1001 * 1.5) == 1501                      # 1501.5: still cut, not rounded up
    assert h.whole_entitlement(7 * (1 / 52)) == 0


def test_rounddown_sells_a_share_less_and_leaves_cash_a_little_short():
    """The manager's ROUNDDOWN: 900,900.9 shares' worth to raise sells 900,900,
    not 900,901; the fund is worth the same either way, cash just ends a few
    rupees below zero instead of above."""
    days = trading_days(D0, 1)
    inp = fund([stock("A", 50.0), stock("B", 50.0)], {"A": 333.0, "B": 77.0}, days,
               flows={days[0]: -60.0})
    floor_rows, _ = h.run(inp, QUIET)
    down_rows, _ = h.run(dataclasses.replace(inp, shares_rounding="down"), QUIET)
    for rows in (floor_rows, down_rows):
        assert rows[-1]["holiday_aum_cr"] == pytest.approx(40.0, abs=1e-9)
        assert rows[-1]["holiday_nav"] == pytest.approx(10.0, rel=1e-12)
    assert floor_rows[-1]["cash_cr"] >= 0.0
    assert -1e-4 < down_rows[-1]["cash_cr"] < 0.0
    with pytest.raises(ValueError):
        h.run(dataclasses.replace(inp, shares_rounding="nearest"), QUIET)


def test_day0_in_whole_shares_puts_what_rounding_cuts_off_in_cash():
    """10 Cr at Rs 3,000 is 33,333.33 shares: 33,333 of them, and the Rs 1,000
    the third of a share was worth is cash -- day 0 still adds up."""
    days = trading_days(D0, 1)
    inp = fund([stock("A", 10.0), cash(1.0)], {"A": 3000.0}, days)
    frac, _ = h.opening_book(inp, [])
    whole, _ = h.opening_book(dataclasses.replace(inp, day0_whole_shares=True), [])
    assert frac["A"] == pytest.approx(10.0 * h.CR / 3000.0)
    assert whole["A"] == 33_333
    assert whole[h.CASH] == pytest.approx(1.0 * h.CR + 1_000.0)
    rows, _ = h.run(dataclasses.replace(inp, day0_whole_shares=True), QUIET)
    assert rows[0]["holiday_aum_cr"] == pytest.approx(11.0, abs=1e-9)


def test_day1_roundup_slip_sells_a_share_more_with_no_cash_for_it():
    """The manager's day 1: ROUNDUP in every row but the first, the cash on
    ROUNDDOWN -- B sells one share more than ROUNDDOWN would and the fund is
    one B share (Rs 77) poorer for it; A, the first row, is untouched."""
    days = trading_days(D0, 2)
    base = dict(shares_rounding="down")
    inp = fund([stock("A", 50.0), stock("B", 50.0)], {"A": 333.0, "B": 77.0}, days,
               flows={days[0]: -60.0, days[1]: -6.0})
    plain, _ = h.run(dataclasses.replace(inp, **base), QUIET)
    slip, _ = h.run(dataclasses.replace(inp, day1_roundup=True, **base), QUIET)
    assert plain[1]["holiday_aum_cr"] - slip[1]["holiday_aum_cr"] == pytest.approx(77.0 / h.CR, rel=1e-6)
    assert slip[1]["cash_cr"] == pytest.approx(plain[1]["cash_cr"])     # the cash never sees it
    # day 2 rounds down again: no new loss, only the old one carried
    assert (plain[2]["holiday_aum_cr"] - slip[2]["holiday_aum_cr"]) < 2 * 77.0 / h.CR


def test_day0_from_published_holdings_counts_the_cut_off_twice():
    """The manager's 1-year sheets: 3,333 published shares worth 10 Cr start
    at Rs 30,003 a share (not the Rs 30,000 close), and cash also gets the
    Rs 10,000 a whole-share count would have cut off -- counted twice, then a
    gain on day 1, which is measured against the reported AUM."""
    days = trading_days(D0, 1)
    inp = fund([stock("A", 10.0, shares=3333), cash(1.0)], {"A": [30000.0, 30000.0]}, days)
    pub = dataclasses.replace(inp, day0_published=True)
    px0 = {}
    book, _ = h.opening_book(pub, [], px0)
    assert book["A"] == 3333
    assert px0["A"] == pytest.approx(10.0 * h.CR / 3333)
    assert book[h.CASH] == pytest.approx(1.0 * h.CR + (10.0 * h.CR - 3333 * 30000.0))
    rows, _ = h.run(pub, QUIET)
    assert rows[0]["holiday_nav"] == 10.0
    after = (3333 * 30000.0 + book[h.CASH]) / h.CR          # day 1 at the Rs 30,000 close
    assert rows[1]["holiday_nav"] == pytest.approx(10.0 * after / 11.0)
    with pytest.raises(ValueError):
        h.opening_book(dataclasses.replace(pub, day0_whole_shares=True), [])


def test_published_day0_ignores_futures_and_counts_in_another_basis():
    """A futures line carries its share's ISIN: its contracts are not the
    fund's shares. And a published count 25% or more off the close (a later
    split restated in prices, not in the count) starts in whole shares at
    the close instead."""
    days = trading_days(D0, 1)
    rules = dict(KEEP, Futures=h.Rule("rebase"))
    inp = fund([stock("A", 10.0, shares=3333), stock("A", 2.0, shares=900, kind="Futures"),
                stock("B", 6.0, shares=1000), cash(1.0)],
               {"A": 30000.0, "B": 12000.0}, days, rules=rules)       # B: 1,000 at Rs 60,000 published
    notes = []
    book, _ = h.opening_book(dataclasses.replace(inp, day0_published=True), notes)
    assert book["A"] == pytest.approx(3333 * (19.0 / 17.0))        # spread for the futures left out
    assert book["B"] == h.excel_rounddown(6.0 * (19.0 / 17.0) * h.CR / 12000.0)
    assert any("far off the price file's close" in n for n in notes)


def test_leftover_rupees_are_kept_not_lost():
    """Conservation: with leftovers kept, the fund after the day is exactly
    what it was worth before, less the fee, plus the flow."""
    days = trading_days(D0, 1)
    inp = fund([stock("A", 100.0)], {"A": 1234.5}, days, flows={days[0]: 7.77}, er=1.5)
    rows, _ = h.run(inp, QUIET)
    before = rows[0]["holiday_aum_cr"]
    assert rows[1]["holiday_aum_cr"] == pytest.approx(
        before - rows[1]["expense_cr"] + 7.77, abs=1e-9)
    dropped, _ = h.run(inp, dataclasses.replace(QUIET, leftover="drop"))
    assert dropped[1]["holiday_aum_cr"] < rows[1]["holiday_aum_cr"]


def test_the_fee_accrues_every_calendar_day_not_every_trading_day():
    """Thursday -> Friday -> Monday: 1 + 3 calendar days of a 3.65% fee is 4
    days' worth; per trading day it would be 2. The real fund accrues TER on
    weekends too, so charging per trading day under-charges the holiday fund
    by about a third and flatters it against the manager."""
    days = trading_days(D0, 2)                # Fri 29-Mar, Mon 1-Apr
    assert [d.weekday() for d in days] == [4, 0]
    inp = fund([cash(100.0)], {}, days, er=3.65)
    cal, _ = h.run(inp, QUIET)
    trd, _ = h.run(inp, dataclasses.replace(QUIET, day_count="trading"))
    charged = lambda rows: sum(r["expense_cr"] for r in rows)   # noqa: E731
    assert charged(cal) == pytest.approx(100.0 * 0.0365 * 4 / 365, rel=1e-3)
    assert charged(trd) == pytest.approx(100.0 * 0.0365 * 2 / 365, rel=1e-3)


def test_cash_compounds_to_its_annual_rate_over_a_year():
    days = trading_days(D0, 300)
    inp = fund([cash(100.0)], {}, days)
    a = h.Assumptions(cash_rate_pct=4.0)
    rows, _ = h.run(inp, a)
    years = (rows[-1]["date"] - D0).days / 365
    assert rows[-1]["holiday_nav"] == pytest.approx(10.0 * 1.04 ** years, rel=1e-12)
    flat, _ = h.run(inp, dataclasses.replace(a, cash_compounds=False))
    # IT's flat factor: one day's interest, then nothing more, ever
    assert flat[-1]["holiday_nav"] < 10.0 * 1.001


def test_cash_added_today_grows_with_the_rest_of_cash():
    """(Yesterday's cash + today's cash share of the flow + today's leftover)
    x today's growth: every rupee in cash on a day grows by that day's factor.
    Thursday -> Friday, one calendar day at 4%, 100 Cr of cash, 50 Cr in."""
    days = trading_days(D0, 1)
    inp = fund([cash(100.0)], {}, days, flows={days[0]: 50.0})
    step = 1.04 ** (1 / 365)
    grown, _ = h.run(inp, h.Assumptions(cash_rate_pct=4.0))
    assert grown[1]["cash_cr"] == pytest.approx((100.0 + 50.0) * step, rel=1e-12)
    after, _ = h.run(inp, h.Assumptions(cash_rate_pct=4.0, new_cash_grows=False))
    assert after[1]["cash_cr"] == pytest.approx(100.0 * step + 50.0, rel=1e-12)


def test_the_inputs_can_add_todays_new_cash_after_the_days_growth():
    """Inputs.new_cash_grows=False, as the manager's large-cap workbooks: only
    yesterday's cash earns the day's growth, today's 50 Cr joins after it --
    whatever the Assumptions say."""
    days = trading_days(D0, 1)
    inp = dataclasses.replace(fund([cash(100.0)], {}, days, flows={days[0]: 50.0}), new_cash_grows=False)
    rows, _ = h.run(inp, h.Assumptions(cash_rate_pct=4.0))
    assert rows[1]["cash_cr"] == pytest.approx(100.0 * 1.04 ** (1 / 365) + 50.0, rel=1e-12)


def test_a_demerger_split_is_whole_shares_and_takes_its_share_of_the_parents_weight_that_day():
    """Inputs.demerger_split, as the manager's large-cap workbooks: P's
    5,000,005 shares demerge C 1 for 10 -- 500,000 whole shares, not
    500,000.5 -- and on that day P's weight from yesterday is shared with C
    by value at that day's prices (P 80, C 20), so C buys its part of the
    day's 10 Cr. Day 3 C doubles: the fund gains C's shares x 20."""
    days = trading_days(D0, 3)
    inp = fund([stock("P", 50.00005), cash(50.0)], {"P": 100.0}, days, flows={days[1]: 10.0})
    inp.prices = h.PriceBook({"P": dict(zip([D0] + days, [100.0, 100.0, 80.0, 80.0])),
                              "C": {days[1]: 20.0, days[2]: 40.0}})
    inp.corporate_actions = [h.CorporateAction(isin="P", action="Demerger", ex=days[1], new="C", new_name="C",
                                               new_per_old=0.1)]
    w_p = 50.00005 / 100.00005                       # P's weight at day 1's close
    vo, vc = 5_000_005 * 80.0, 500_000 * 20.0
    bought = math.floor(10.0 * w_p * vc / (vo + vc) * 1e7 / 20.0)
    rows, _ = h.run(dataclasses.replace(inp, demerger_split=True), QUIET)
    assert (rows[3]["holiday_aum_cr"] - rows[2]["holiday_aum_cr"]) * 1e7 / 20.0 == pytest.approx(500_000 + bought)
    plain, _ = h.run(inp, QUIET)                     # unrounded, and none of the day's money
    assert (plain[3]["holiday_aum_cr"] - plain[2]["holiday_aum_cr"]) * 1e7 / 20.0 == pytest.approx(500_000.5)


def test_corporate_actions_change_the_share_count_at_their_ratio():
    """Real shares at actual prices: P (100) demerges C 1 for 1 on day 2 --
    P closes at 80, C is valued at 20, the fund is flat, and P's own share
    count does not change. Day 3: P has a 1:1 bonus (price 40, shares x2,
    flat again) and C rises to 30: +10%. O merges into N 42 for 25 on day 2,
    N at 60 against O's 100.8: flat."""
    days = trading_days(D0, 3)
    book = {"P": dict(zip([D0] + days, [100.0, 100.0, 80.0, 40.0])),
            "C": {days[1]: 20.0, days[2]: 30.0},
            "O": {D0: 100.8, days[0]: 100.8},
            "N": {d: 60.0 for d in [D0] + days}}
    inp = fund([stock("P", 50.0), stock("O", 50.0)], {"P": 100.0, "O": 100.8}, days)
    inp.prices = h.PriceBook(book)
    inp.corporate_actions = [
        h.CorporateAction(isin="P", action="Demerger", ex=days[1], new="C", new_name="C", new_per_old=1.0),
        h.CorporateAction(isin="O", action="Merger", ex=days[1], new="N", new_name="N", new_per_old=42 / 25),
        h.CorporateAction(isin="P", action="Bonus", ex=days[2], multiplier=2.0)]
    rows, notes = h.run(inp, QUIET)
    assert rows[2]["holiday_nav"] == pytest.approx(10.0, rel=1e-12)
    # day 3: P 40 Cr (2x the shares at 40), C 15 Cr (30 a share), N 50 Cr: 105 Cr
    assert rows[3]["holiday_nav"] == pytest.approx(10.5, rel=1e-12)
    assert sum("demerger" in n for n in notes) == 1 and sum("merger into" in n for n in notes) == 1


def test_dividends_land_on_each_months_last_trading_day_even_when_the_28th_is_not_one():
    """July 2024: the 28th was a Sunday. IT paid a month's dividends in on the
    28th, so July's were never paid at all. Here July's land on Wed 31-Jul."""
    d0 = dt.date(2024, 6, 28)
    days = []
    d = d0
    while d < dt.date(2024, 8, 5):
        d += dt.timedelta(days=1)
        if d.weekday() < 5:
            days.append(d)
    inp = fund([stock("A", 100.0, shares=1e6)], {"A": 1000.0}, days,
               divs={"A": {(2024, 7): 50.0}})
    inp = dataclasses.replace(inp, day0=d0,
                              series={**{d0: h.Day(nav=10.0)}, **{x: h.Day(nav=10.0, flow=0.0) for x in days}},
                              prices=h.PriceBook({"A": {x: 1000.0 for x in [d0] + days}}))
    rows, _ = h.run(inp, QUIET)
    paid = {r["date"]: r["dividends_cr"] for r in rows if r["dividends_cr"]}
    assert list(paid) == [dt.date(2024, 7, 31)]
    assert paid[dt.date(2024, 7, 31)] == pytest.approx(1e6 * 50.0 / 1e7)  # 5 Cr
    assert rows[-1]["holiday_nav"] == pytest.approx(10.5)                   # 105 / 10 units
    none, _ = h.run(inp, dataclasses.replace(QUIET, dividends="none"))
    assert none[-1]["holiday_nav"] == pytest.approx(10.0)


def test_a_month_the_run_stops_inside_pays_no_dividend():
    """Its dividends may have gone ex after the last day we hold the fund."""
    days = trading_days(D0, 30)
    inp = fund([stock("A", 100.0, shares=1e6)], {"A": 1000.0}, days,
               divs={"A": {(2024, 4): 50.0}})
    rows, _ = h.run(inp, QUIET, end=dt.date(2024, 4, 20))
    assert sum(r["dividends_cr"] for r in rows) == 0.0


def test_day0_rules_cash_rebase_and_keep_if_priced():
    """A 10 Cr AIF and an unpriced 10 Cr REIT are rebased over the 80 Cr kept
    (60 equity + 20 cash): the rest scales by 100/80. A priced REIT is kept."""
    days = trading_days(D0, 1)
    lines = [stock("A", 60.0), cash(20.0), stock("X", 10.0, kind="AIF"),
             stock("R1", 10.0, kind="REIT")]
    rows, notes = h.run(fund(lines, {"A": 100.0}, days), QUIET)
    assert rows[0]["holiday_aum_cr"] == pytest.approx(100.0)
    assert rows[0]["cash_cr"] == pytest.approx(25.0)
    assert any("rebased 20.00 Cr" in n for n in notes)

    kept, _ = h.run(fund(lines[:2] + [stock("R1", 10.0, kind="REIT")],
                         {"A": 100.0, "R1": 300.0}, days), QUIET)
    assert kept[0]["cash_cr"] == pytest.approx(20.0)


def test_share_counts_are_anchored_on_disclosed_value():
    """The holdings file says 1,000 shares worth 10 Cr; the price series (post
    a 1:10 split, adjusted back) says Rs 1,000. 10 Cr / Rs 1,000 = 100,000
    shares in the series' own basis, so the day-0 weight is the disclosed one
    and a 10% move in the series is a 10% move in the fund -- and the
    mismatch is reported."""
    days = trading_days(D0, 1)
    inp = fund([stock("A", 10.0, shares=1000), cash(10.0)], {"A": [1000.0, 1100.0]}, days)
    rows, notes = h.run(inp, QUIET)
    assert rows[-1]["holiday_nav"] == pytest.approx(10.0 * 1.05)
    assert any("adjustment basis differs" in n for n in notes)


def test_flow_is_worked_out_from_aum_and_nav_when_not_given():
    """flow = AUM today - AUM yesterday x NAV today / NAV yesterday."""
    s = {D0: h.Day(nav=100.0, aum=1000.0), dt.date(2024, 3, 29): h.Day(nav=110.0, aum=1150.0)}
    notes = []
    assert h._flows(s, notes)[dt.date(2024, 3, 29)] == pytest.approx(1150.0 - 1100.0)


def test_the_day0_rules_workbook_reads_as_intended():
    rules = h.load_rules(os.path.join(ROOT, "datadump", "holiday-nav",
                                      "Day 0 Adjustements for Holiday NAV 1.xlsx"))
    assert rules["Domestic Equities"] == h.Rule("keep")
    assert rules["Government Securities"] == h.Rule("cash")
    assert rules["Alternative Investment Fund"] == h.Rule("rebase")
    assert rules["REITs & InvITs"] == h.Rule("rebase", only_if_unpriced=True)
    assert rules["Rights"] == h.Rule("keep")


# --------------------------------------------------------------------------

DATA = os.path.join(ROOT, "datadump", "holiday-nav")


@pytest.mark.skipif(not os.path.exists(os.path.join(DATA, "prices.csv.gz")),
                    reason="prices.csv.gz not extracted (pipeline/holiday_nav_extract.py)")
def test_with_its_choices_it_reproduces_the_it_run():
    """HDFC Flexi Cap, 31-Mar-2024 to 27-May-2024 (before the first 28th IT
    paid dividends in on): every day within 0.01 of IT's holiday NAV, on a
    NAV of ~1,700. What is left is IT's leftover-rupees line, which keeps only
    the day's leftover and which 'drop' approximates."""
    inp, ref = h.load_inputs("HDFC Flexi Cap Fund(G)", dt.date(2024, 3, 31), prices="workbook")
    rows, _ = h.run(inp, h.match_it(), end=dt.date(2024, 5, 27))
    compared = [(r["holiday_nav"], ref[r["date"]]) for r in rows if r["date"] in ref]
    assert len(compared) == 37
    assert max(abs(a - b) for a, b in compared) < 0.01


# --------------------------------------------------------------------------
# the supplement files (holiday_nav_supplements.py, holiday_nav_series.py)

def test_supplement_prices_replace_an_isins_whole_series(tmp_path):
    """prices-extra.csv must never interleave with the export's own closes: an
    ISIN it covers takes ITS series whole (overseas shares at the Indian
    valuation, HDFC Ltd through its merger), and every other ISIN keeps the
    export's. The "All stocks" export lists some overseas shares itself."""
    import gzip
    with gzip.open(tmp_path / "prices.csv.gz", "wt") as fh:
        fh.write("isin,date,close\nA,2024-01-01,10.0\nA,2024-01-03,11.0\nC,2024-01-01,7.0\n")
    (tmp_path / "prices-extra.csv").write_text(
        "isin,date,close\nA,2024-01-02,999.0\nB,2024-01-01,5.0\n")
    book = h.load_prices(str(tmp_path / "prices.csv.gz"))
    assert book.asof("A", dt.date(2024, 1, 5)) == (999.0, dt.date(2024, 1, 2))
    assert book.asof("B", dt.date(2024, 1, 5))[0] == 5.0
    assert book.asof("C", dt.date(2024, 1, 5))[0] == 7.0


def test_the_allstocks_file_carries_an_exchange_column(tmp_path):
    import gzip
    with gzip.open(tmp_path / "prices-allstocks.csv.gz", "wt") as fh:
        fh.write("isin,date,close,exchange\nA,2024-01-01,10.0,National Stock Exchange Of India\n")
    book = h.load_prices(str(tmp_path / "prices-allstocks.csv.gz"))
    assert book.asof("A", dt.date(2024, 1, 5))[0] == 10.0


def test_the_managers_price_file_is_multiplied_back_to_the_price_on_the_day(tmp_path):
    """'Holiday NAV Prices.xlsx' states Reliance's 31-Mar-2023 close as
    1,165.525 -- NSE's 2,331.05 restated for the 1:1 bonus of 28-Oct-2024.
    Multiplied back by the splits and bonuses still to come, every close is
    the price the shares traded at that day, and the share counts can follow
    the corporate actions at their ratios. A US close moves to the next day
    (New York closes after Mumbai); prices-extra.csv only fills the days
    before the file's first close (a demerged company before it lists)."""
    import gzip
    with gzip.open(tmp_path / "prices-hnav.csv.gz", "wt") as fh:
        fh.write("isin,date,close,exchange\n"
                 "R,2023-03-31,1165.525,NSE\nR,2024-10-28,1334.35,NSE\n"
                 "US1,2024-01-01,100.0,NasdaqGS\nUS1,2024-01-02,110.0,NasdaqGS\n"
                 "US1,2025-07-03,120.0,NasdaqGS\nUS1,2025-07-07,130.0,NasdaqGS\n"
                 "J,2023-08-21,248.9,NSE\n")
    (tmp_path / "prices-extra.csv").write_text(
        "isin,date,close\nJ,2023-07-20,261.85\nJ,2023-08-21,999.0\n")
    bonus = [h.CorporateAction(isin="R", action="Bonus", ex=dt.date(2024, 10, 28), multiplier=2.0)]
    book = h.load_prices(str(tmp_path / "prices-hnav.csv.gz"), restore=bonus,
                         extra_fills_only=True, us_close_next_day=True)
    assert book.asof("R", dt.date(2023, 3, 31))[0] == pytest.approx(2331.05)
    assert book.asof("R", dt.date(2024, 10, 28))[0] == pytest.approx(1334.35)
    assert book.asof("US1", dt.date(2024, 1, 1))[0] is None
    assert book.asof("US1", dt.date(2024, 1, 2))[0] == 100.0
    # US shut on Friday 4-Jul-2025, India open: Thursday's close, not Wednesday's
    assert book.asof("US1", dt.date(2025, 7, 4))[0] == 120.0
    assert book.asof("US1", dt.date(2025, 7, 7))[0] == 120.0
    assert book.asof("US1", dt.date(2025, 7, 8))[0] == 130.0
    assert book.asof("J", dt.date(2023, 7, 20))[0] == 261.85
    assert book.asof("J", dt.date(2023, 8, 21))[0] == 248.9


def test_the_managers_dividends_are_paid_as_declared(tmp_path):
    """'Holiday NAV Dividend.xlsx' gives each dividend as declared, on its
    ex-date: Reliance's Rs 9 of 21-Aug-2023 is Rs 9 on every share held then,
    though a 1:1 bonus came a year later. Each ex-date is its own payment."""
    (tmp_path / "dividends-hnav.csv").write_text(
        "isin,ex_date,amount,company\nR,2023-08-21,9.0,Reliance\n"
        "B,2025-05-09,12.0,Bajaj\nB,2025-05-30,44.0,Bajaj\n")
    acts = [h.CorporateAction(isin="R", action="Bonus", ex=dt.date(2024, 10, 28), multiplier=2.0)]
    divs = h.load_dividends_hnav(str(tmp_path / "dividends-hnav.csv"), acts)
    # run() pays file amount x splits_after(payday): back to the declared Rs 9
    assert divs["R"][dt.date(2023, 8, 21)] * h.splits_after(acts, "R", dt.date(2023, 8, 21)) == pytest.approx(9.0)
    assert divs["B"] == {dt.date(2025, 5, 9): 12.0, dt.date(2025, 5, 30): 44.0}


def test_a_demerged_company_counts_for_nothing_until_it_lists():
    """No price before listing: the new company's shares are held from the
    ex-date but valued at zero, so the NAV falls by what left the parent and
    gets it back on the listing day. Nothing is bought of it meanwhile."""
    days = trading_days(D0, 3)
    prices = {"P": [100.0, 80.0, 80.0, 80.0], "C": {days[2]: 20.0}}
    inp = fund([stock("P", 10.0)], {"P": prices["P"]}, days, flows={days[1]: 5.0})
    inp = dataclasses.replace(
        inp, prices=h.PriceBook({"P": dict(zip([D0] + days, prices["P"])), "C": prices["C"]}),
        corporate_actions=[h.CorporateAction(isin="P", action="Demerger", ex=days[0],
                                             new="C", new_name="C", new_per_old=1.0)])
    rows, _ = h.run(inp, QUIET)
    assert rows[1]["holiday_nav"] == pytest.approx(8.0)       # C has no price yet
    # the 5 Cr of day 2 bought only P (C had no price, so no weight):
    # 16.25 lakh P at 80 + the 10 lakh C at 20 = 15 Cr over 1.625 Cr units
    assert rows[3]["holiday_nav"] == pytest.approx(15.0 / 1.625)


def test_a_company_received_in_a_merger_before_it_lists_counts_for_nothing():
    """A merger into a company that lists later, with no stand-in (anything
    but holiday_nav.STANDIN_MERGERS): the old line is 0 from the merger and
    the new shares are worth nothing until the listing day -- not the first
    close carried back to the merger, which nobody could have traded at.
    Piramal Finance was this until Oct-2026 (the test after this one)."""
    days = trading_days(D0, 3)
    old = [100.0, 100.0, 100.0, 100.0]
    inp = fund([stock("P", 10.0), stock("A", 10.0)], {"P": old, "A": 100.0}, days)
    book = {"P": dict(zip([D0] + days, old)), "A": dict.fromkeys([D0] + days, 100.0),
            "F": {days[2]: 120.0}}
    inp = dataclasses.replace(
        inp, prices=h.PriceBook(book),
        corporate_actions=[h.CorporateAction(isin="P", action="Merger", ex=days[0], new="F",
                                             new_name="F", new_per_old=1.0)])
    rows, _ = h.run(inp, QUIET)
    assert rows[1]["holiday_nav"] == pytest.approx(5.0)       # half the fund is worth nothing
    assert rows[2]["holiday_nav"] == pytest.approx(5.0)
    assert rows[3]["holiday_nav"] == pytest.approx(11.0)      # 10 lakh F at 120 + 10 lakh A at 100


def test_a_company_merged_into_before_it_lists_is_the_old_price_repeated_and_takes_no_flow():
    """Piramal Enterprises merged into Piramal Finance on 16-Sep-2025, which
    first traded on 7-Nov-2025 (Inputs.standin). P last closes at 110 on
    day 1 and merges into F 1 for 1 on day 2: F is worth P's 110 until it
    lists at 150 on day 4. The 11 Cr inflow of day 3 buys no F, which nobody
    could trade: F's share of it (11/21) goes to A, which takes it all.
    Had F taken its share at 110, the fund would be 12.5 on day 4, not
    10.5 x 36 / 32."""
    days = trading_days(D0, 4)
    inp = fund([stock("P", 10.0), stock("A", 10.0)], {"A": 100.0}, days, flows={days[2]: 11.0})
    book = {"P": {D0: 100.0, days[0]: 110.0}, "A": dict.fromkeys([D0] + days, 100.0), "F": {days[3]: 150.0}}
    inp = dataclasses.replace(
        inp, prices=h.PriceBook(book), standin={"F": ("P", 1.0, days[1])},
        corporate_actions=[h.CorporateAction(isin="P", action="Merger", ex=days[1], new="F",
                                             new_name="F", new_per_old=1.0, listed=days[3])])
    rows, notes = h.run(inp, QUIET)
    assert [r["holiday_nav"] for r in rows[1:4]] == pytest.approx([10.5, 10.5, 10.5])
    assert rows[4]["holiday_nav"] == pytest.approx(10.5 * 36 / 32)
    assert any("F (F): not listed from" in n and "none of the day's money" in n for n in notes)


def test_a_day0_line_merged_into_before_it_lists_is_kept_at_the_old_close():
    """25 Sept-2025 portfolios hold Piramal Finance on 30-Sep-2025, before it
    listed, at Piramal Enterprises' last close of 22-Sep -- eight days back,
    past LOOKBACK_DAYS. It is kept at that close (not struck at its first
    close in the future, nor left out): 10 Cr of F at 120 is 8,33,333 shares,
    worth 12.5 Cr when F lists at 150."""
    days = trading_days(D0, 2)
    inp = fund([stock("F", 10.0), stock("A", 10.0)], {"A": 100.0}, days)
    book = {"P": {D0 - dt.timedelta(days=8): 120.0}, "A": dict.fromkeys([D0] + days, 100.0),
            "F": {days[1]: 150.0}}
    inp = dataclasses.replace(inp, prices=h.PriceBook(book),
                              standin={"F": ("P", 1.0, D0 - dt.timedelta(days=14))})
    rows, notes = h.run(inp, QUIET)
    assert rows[1]["holiday_nav"] == pytest.approx(10.0)
    assert rows[2]["holiday_nav"] == pytest.approx(10.0 * 22.5 / 20)
    assert any(n.startswith("F: not listed on") for n in notes)


def test_a_share_with_no_close_for_more_than_a_month_is_rebased_over_the_rest():
    """S last closes on Fri 29-Mar. It is carried at that close to Mon 29-Apr
    (a month), and on Tue 30-Apr it leaves the fund: its 25 Cr at the last
    close goes to A and cash in yesterday's mix without it, 2/3 and 1/3 --
    16,66,666 A shares, the rest cash. The NAV does not move that day. A
    then rises 10% and S trades again at 500: the fund has 2/3 of itself in
    A and none in S, and S is never bought back."""
    days = trading_days(D0, 30)
    a = [100.0] * 24 + [110.0] * 7
    book = {"A": dict(zip([D0] + days, a)), "S": {D0: 100.0, days[0]: 100.0, days[29]: 500.0}}
    inp = fund([stock("A", 50.0), stock("S", 25.0), cash(25.0)], {"A": a, "S": 100.0}, days)
    inp.prices = h.PriceBook(book)
    out = []
    rows, notes = h.run(inp, QUIET, rebased=out)
    assert days[21] == dt.date(2024, 4, 29) and days[22] == dt.date(2024, 4, 30)
    assert [r["holiday_nav"] for r in rows[1:24]] == pytest.approx([10.0] * 23, rel=1e-12)
    assert out == [h.Rebased(days[22], "S", "S", days[0], 100.0, pytest.approx(25.0))]
    assert rows[23]["units_cr"] == pytest.approx(rows[22]["units_cr"], rel=1e-15)   # no units for it
    assert rows[23]["cash_cr"] == pytest.approx(25.0 + 25.0 - 1_666_666 * 100 / 1e7, rel=1e-12)
    nav = (6_666_666 * 110 / 1e7 + 33.33334) / 10.0
    assert rows[25]["holiday_nav"] == pytest.approx(nav, rel=1e-12)
    assert rows[30]["holiday_nav"] == pytest.approx(nav, rel=1e-12)       # S back at 500: not held
    assert sum("more than a month not counting holidays" in n and "spread over the rest" in n
               for n in notes) == 1

    carried, _ = h.run(inp, dataclasses.replace(QUIET, stale="carry"))
    # carried, S is still a quarter of the fund at 500 on the last day
    assert carried[30]["holiday_nav"] == pytest.approx((5e6 * 110 + 25e5 * 500) / 1e7 / 10.0 + 2.5)


def test_a_month_is_counted_as_excel_counts_it():
    assert h.months_after(dt.date(2025, 1, 31), 1) == dt.date(2025, 2, 28)
    assert h.months_after(dt.date(2024, 1, 31), 1) == dt.date(2024, 2, 29)
    assert h.months_after(dt.date(2025, 12, 15), 1) == dt.date(2026, 1, 15)


def test_a_corporate_action_known_but_not_applied_still_keeps_a_share_from_being_rebased():
    """M stops trading on 29-Mar; its merger is due on 16-May. Whether the run
    ends before the merger (and does not apply it) or after, M is waited for,
    not rebased: the two runs agree on every day they share. Inputs.pending
    does the same for a merger the run cannot apply at all."""
    days = trading_days(D0, 40)
    book = {"M": {D0: 100.0, days[0]: 100.0}, "N": dict.fromkeys([D0] + days, 100.0),
            "A": dict(zip([D0] + days, [100.0] * 24 + [110.0] * 17))}
    inp = fund([stock("M", 50.0), stock("A", 50.0)], {"M": 100.0, "A": 100.0}, days)
    merger = h.CorporateAction(isin="M", action="Merger", ex=days[35], new="N", new_name="N", new_per_old=1.0)
    inp = dataclasses.replace(inp, prices=h.PriceBook(book), corporate_actions=[merger])
    short, long_ = [], []
    rows_s, _ = h.run(inp, QUIET, end=days[30], rebased=short)
    rows_l, _ = h.run(inp, QUIET, rebased=long_)
    assert short == long_ == []
    assert rows_s == rows_l[:len(rows_s)]
    out = []
    h.run(dataclasses.replace(inp, corporate_actions=[], pending={"M": [days[35]]}), QUIET, rebased=out)
    assert out == []
    h.run(dataclasses.replace(inp, corporate_actions=[]), QUIET, rebased=out)
    assert [(e.isin, e.day) for e in out] == [("M", dt.date(2024, 4, 30))]   # nothing known: rebased


def test_market_holidays_do_not_count_and_a_share_listed_abroad_is_never_rebased():
    """The Indian market shut on Wed 3-Apr and Thu 4-Apr (say): S, last
    closing on Fri 29-Mar, is a month old on 29-Apr, but each holiday moves
    that a day, so it is carried through Wed 1-May and rebased on Thu 2-May.
    T, the same gap on a Taiwan ISIN, is never rebased: its market's
    holidays are in no input. EQ816301XXXX, a placeholder for a delisted
    Indian company, is not an overseas ISIN."""
    days = trading_days(D0, 30)
    shut = {dt.date(2024, 4, 3), dt.date(2024, 4, 4)}
    days = [d for d in days if d not in shut]
    tw = "TW0002330008"
    book = {"S": {D0: 100.0, days[0]: 100.0}, tw: {D0: 100.0, days[0]: 100.0},
            "A": dict.fromkeys([D0] + days, 100.0)}
    inp = fund([stock("S", 25.0), stock(tw, 25.0), stock("A", 50.0)], {"S": 100.0, tw: 100.0, "A": 100.0}, days)
    inp = dataclasses.replace(inp, prices=h.PriceBook(book), market_days=frozenset([D0] + days))
    out = []
    h.run(inp, QUIET, rebased=out)
    assert [(e.isin, e.day) for e in out] == [("S", dt.date(2024, 5, 2))]
    assert h.overseas_isin(tw) and not h.overseas_isin("INE0H7R23014") and not h.overseas_isin("EQ816301XXXX")
    # without the market calendar every weekday counts: S goes on 30-Apr
    out = []
    h.run(dataclasses.replace(inp, market_days=None), QUIET, rebased=out)
    assert [(e.isin, e.day) for e in out] == [("S", dt.date(2024, 4, 30))]


def test_a_month_is_carried_and_a_corporate_action_or_a_listing_is_waited_for():
    """S closes on 29-Mar and next on 29-Apr, a month on: carried, never
    rebased. M stops on 29-Mar too, but merges into N on 3-May: carried past
    a month (the note says so), then swapped -- the merger, not a rebase. P
    stops on 29-Mar and demerges C on 3-Apr; C has no close until it lists
    on 9-May and P none until 8-May: both are waited for."""
    days = trading_days(D0, 30)
    book = {"S": {D0: 100.0, days[0]: 100.0, days[21]: 120.0},
            "M": {D0: 100.0, days[0]: 100.0},
            "N": dict.fromkeys([D0] + days, 100.0),
            "P": {D0: 100.0, days[0]: 100.0, days[28]: 100.0},
            "C": {days[29]: 20.0}}
    inp = fund([stock("S", 50.0), stock("M", 50.0), stock("P", 50.0)],
               {"S": 100.0, "M": 100.0, "P": 100.0}, days)
    inp = dataclasses.replace(
        inp, prices=h.PriceBook(book),
        corporate_actions=[h.CorporateAction(isin="M", action="Merger", ex=days[25], new="N",
                                             new_name="N", new_per_old=1.0),
                           h.CorporateAction(isin="P", action="Demerger", ex=days[3], new="C",
                                             new_name="C", new_per_old=1.0)])
    assert (days[21], days[25], days[28], days[29]) == (dt.date(2024, 4, 29), dt.date(2024, 5, 3),
                                                        dt.date(2024, 5, 8), dt.date(2024, 5, 9))
    out = []
    rows, notes = h.run(inp, QUIET, rebased=out)
    assert out == []
    # 29-Apr: S at 120, M and P carried at 100, C nothing yet: 160 Cr over 15 Cr units
    assert rows[22]["holiday_nav"] == pytest.approx(160 / 15)
    # 9-May: S carried at 120, N 100, P 100 again, C listed at 20: 170 Cr
    assert rows[30]["holiday_nav"] == pytest.approx(170 / 15)
    assert any("(M): close more than a month old on 3 day(s), last close carried" in n for n in notes)
    assert any("(P): close more than a month old on 6 day(s), last close carried" in n for n in notes)
    assert sum("merger into N" in n for n in notes) == 1


@pytest.mark.skipif(not os.path.exists(os.path.join(DATA, "prices-hnav.csv.gz")),
                    reason="prices-hnav.csv.gz not built (pipeline/holiday_nav_hnav_inputs.py)")
def test_a_corporate_action_before_day0_is_left_out():
    """A run from 31-Mar-2025 holds the ITC of after its Jan-2025 demerger:
    ITC Hotels is in that day-0 portfolio already, and the demerger must not
    be applied again on day 1."""
    inp, _ = h.load_inputs("Parag Parikh Flexi Cap Fund-Reg(G)", dt.date(2025, 3, 31), prices="hnav",
                           merger_effective=True, file_prices=True, manager_method=True)
    assert inp.corporate_actions and all(ca.ex > dt.date(2025, 3, 31) for ca in inp.corporate_actions)
    assert not any(ca.new == "INE379A01028" for ca in inp.corporate_actions)


def test_a_company_that_merged_away_can_be_held_as_its_successor_from_day0():
    """merge_from_day0: day 0 stays as disclosed -- HDFC Ltd's Rs 2,526.39 Cr
    buys HDFC Bank at Rs 1,609.55 (1,56,96,241 shares), and the merger is no
    longer a corporate action."""
    merger = h.CorporateAction(isin="L", action="Merger", ex=dt.date(2023, 7, 13),
                               new="B", new_name="HDFC Bank Ltd", new_per_old=1.68)
    book = h.PriceBook({"L": {dt.date(2023, 3, 31): 2625.5}, "B": {dt.date(2023, 3, 31): 1609.55}})
    lines, acts, swaps = h.merge_from_day0([stock("L", 2526.3884)], [merger], book, dt.date(2023, 3, 31))
    assert lines[0].isin == "B" and acts == [] and "L" in swaps
    assert lines[0].shares == pytest.approx(2526.3884e7 / 1609.55)
    assert lines[0].market_value == 2526.3884


def test_on_file_prices_a_ratio_is_put_into_the_files_shares():
    """On prices restated for later splits and bonuses, a split changes
    nothing and a demerger's ratio is scaled by them: Reliance's prices are
    halved for its 2024 bonus and Jio's are not, so 1-for-1 is 0.5 file share
    per file share -- the same rupees."""
    bonus = h.CorporateAction(isin="R", action="Bonus", ex=dt.date(2024, 10, 28), multiplier=2.0)
    jio = h.CorporateAction(isin="R", action="Demerger", ex=dt.date(2023, 7, 20), new="J",
                            new_name="Jio", new_per_old=1.0)
    acts, splits = h.to_file_shares([jio, bonus])
    assert splits == [bonus] and len(acts) == 1
    assert acts[0].new_per_old == 0.5 and acts[0].announced_per_old == 1.0


def test_the_managers_method_drops_a_shut_days_flow():
    """manager_method copies the manager's workbook: a flow on a day the
    market was shut is dropped, not booked on the next day as ours does."""
    days = trading_days(D0, 3)
    inp = fund([stock("A", 10.0)], {"A": 100.0}, days, flows={days[1]: 5.0})
    inp = dataclasses.replace(inp, market_days=frozenset([D0, days[0], days[2]]))
    run = h.run_days(inp)
    assert h.run_flows(inp, run)[0][days[2]] == 5.0
    assert h.run_flows(dataclasses.replace(inp, manager_method=True), run)[0][days[2]] == 0.0


def test_dividends_by_ex_date_are_paid_on_the_ex_date_and_a_shut_day_is_skipped():
    """With dividends by ex-date, Rs 1 a share lands on the ex-date itself
    (the first market day on or after it), not the month's end. A day the
    fund has a NAV but the market is shut is not run, and its flow is booked
    on the next market day."""
    days = trading_days(D0, 4)
    inp = fund([stock("A", 10.0)], {"A": 100.0}, days, flows={days[1]: 5.0})   # 10 lakh shares
    inp = dataclasses.replace(inp, dividends={"A": {days[0]: 1.0}}, dividends_by="ex_date",
                              market_days=frozenset([D0, days[0], days[2], days[3]]))
    rows, _ = h.run(inp, QUIET)
    assert [r["date"] for r in rows[1:]] == [days[0], days[2], days[3]]
    assert rows[1]["dividends_cr"] == pytest.approx(0.1)            # Rs 1 x 10 lakh shares
    assert sum(r["dividends_cr"] for r in rows) == pytest.approx(0.1)
    assert rows[2]["flow_cr"] == 5.0


def test_a_line_with_no_isin_takes_one_by_name(tmp_path):
    (tmp_path / "isin-fixes.csv").write_text("name,isin\nSuzuki Motor Corporation,JP3397200001\n")
    assert h.isin_fixes(str(tmp_path)) == {"Suzuki Motor Corporation": "JP3397200001"}


# load_inputs prices Parag Parikh from the all-stocks export, which is gitignored (research/.gitignore): on a CI
# runner it is not there, as for the two tests above that need prices.csv.gz and prices-hnav.csv.gz
@pytest.mark.skipif(not os.path.exists(os.path.join(DATA, "fund-series-extra.csv"))
                    or not os.path.exists(os.path.join(DATA, "prices-allstocks.csv.gz")),
                    reason="fund-series-extra.csv or prices-allstocks.csv.gz not here (gitignored / built locally)")
def test_amfi_nav_replaces_the_workbooks_but_its_daily_flow_stays():
    """The workbook's Parag Parikh NAV for 31-Mar-2025 is 78.8834; AMFI's,
    the official one, is 78.9232. The day's flow is the workbook's daily one."""
    inp, _ = h.load_inputs("Parag Parikh Flexi Cap Fund-Reg(G)", dt.date(2023, 3, 31))
    day = inp.series[dt.date(2025, 3, 31)]
    assert day.nav == pytest.approx(78.9232)
    main, _ = h.load_series(os.path.join(DATA, "fund-series.csv"),
                            "Parag Parikh Flexi Cap Fund-Reg(G)")
    assert day.flow == main[dt.date(2025, 3, 31)].flow
