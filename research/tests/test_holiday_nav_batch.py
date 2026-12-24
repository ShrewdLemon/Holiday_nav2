"""holiday_nav_batch: which corporate actions a run applies, and the Summary it writes.

Each test builds the few inputs it needs by hand (a Book of toy prices), so it
runs without the manager's files.
"""
import dataclasses
import datetime as dt
import os
import sys

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "pipeline"))
import holiday_nav as h                                    # noqa: E402
import holiday_nav_batch as b                              # noqa: E402

# The periods start from the November portfolios since Dec-2026
# (holiday_nav_batch.SHEETS, the Saved-format workbook's): day 0 of Nov'24 is
# Fri 29-Nov-2024, the 30th a Saturday, and the run ends Mon 30-Nov-2026.
D0 = dt.date(2024, 11, 29)
END = dt.date(2026, 11, 30)


def days(start, end):
    out, d = [], start
    while d <= end:
        if d.weekday() < 5:
            out.append(d)
        d += dt.timedelta(days=1)
    return out


def toy_book(prices, mergers=(), ex_dates=None, series=None):
    """A Book over `prices` {isin: {date: close}}; every weekday a market day."""
    return b.Book(prices=h.PriceBook(prices), first_close={i: min(s) for i, s in prices.items()},
                  last_close={i: max(s) for i, s in prices.items()}, dividends={},
                  market_days=frozenset(days(dt.date(2023, 1, 1), dt.date(2026, 12, 31))), rules={},
                  expense={}, expense_by_name={}, portfolios={}, series=series or {}, series_name={},
                  flow_days={}, mergers=list(mergers), ex_dates=ex_dates or {}, fixes={})


def row(old, action, new, effective, ratio, company="Parent Ltd", new_company="Child Ltd"):
    return dict(old_isin=old, company=company, action=action, new_company=new_company, new_isin=new or "",
                effective=effective.isoformat(), old_shares="1", new_shares="1",
                new_per_old="" if ratio is None else repr(ratio))


def flat(isin_from, until=END, close=100.0):
    return {d: close for d in days(isin_from, until)}


def test_a_demerger_that_went_ex_before_day0_is_not_credited_again():
    """Bajaj Electricals went ex for Bajel Projects on 14-Sep-2023: a
    30-Sep-2023 portfolio already holds Bajel as a line of its own."""
    prices = {"P": flat(dt.date(2023, 1, 2)), "C": flat(dt.date(2024, 12, 2))}
    eff = dt.date(2024, 9, 1)
    bk = toy_book(prices, [row("P", "Demerger", "C", eff, 1.0)], ex_dates={("P", eff.isoformat()): dt.date(2024, 9, 20)})
    assert b.corporate_actions(bk, {"P"}, D0, END, []) == []


def test_a_demerger_after_day0_is_credited_on_the_listing_day_not_the_ex_date():
    """The merger sheet's effective date decides whether it is after day 0
    (Dec-2026, as the Saved-format workbook dates it; NSE's ex-date did
    before), and the shares arrive on the new company's first close on or
    after it -- here its listing day."""
    prices = {"P": flat(dt.date(2023, 1, 2)), "C": flat(dt.date(2025, 11, 12))}
    eff = dt.date(2025, 10, 1)
    bk = toy_book(prices, [row("P", "Demerger", "C", eff, 0.5)], ex_dates={("P", eff.isoformat()): dt.date(2025, 10, 14)})
    (ca,) = b.corporate_actions(bk, {"P"}, D0, END, [])
    assert (ca.action, ca.new, ca.ex, ca.new_per_old) == ("Demerger", "C", dt.date(2025, 11, 12), 0.5)


def test_a_demerged_company_that_never_lists_is_never_credited():
    prices = {"P": flat(dt.date(2023, 1, 2))}
    eff = dt.date(2026, 2, 1)
    notes = []
    bk = toy_book(prices, [row("P", "Demerger", "C", eff, 1.0)])
    assert b.corporate_actions(bk, {"P"}, D0, END, notes) == []
    assert "never credited" in notes[0]


def test_a_demerger_into_a_company_listed_already_is_credited_on_its_effective_date():
    """Kesoram's cement arm was paid in UltraTech shares, which trade all
    along: credited on the first close on or after the merger sheet's
    effective date (Sat 1-Mar-2025, so Mon 3-Mar), as the Saved-format
    workbook dates a demerger (Dec-2026) -- not on NSE's ex-date (10-Mar), as
    before. And a portfolio dated after the effective date holds the result
    already, though NSE's ex-date came after it: not credited again."""
    prices = {"P": flat(dt.date(2023, 1, 2)), "U": flat(dt.date(2023, 1, 2))}
    eff = dt.date(2025, 3, 1)
    bk = toy_book(prices, [row("P", "Demerger", "U", eff, 1 / 52)], ex_dates={("P", eff.isoformat()): dt.date(2025, 3, 10)})
    (ca,) = b.corporate_actions(bk, {"P"}, D0, END, [])
    assert ca.ex == dt.date(2025, 3, 3)
    assert b.corporate_actions(bk, {"P"}, dt.date(2025, 3, 5), END, []) == []


def test_a_merger_is_applied_on_the_new_companys_first_close_and_not_if_effective_by_day0():
    """Piramal Enterprises merged into Piramal Finance on 16-Sep-2025, which
    first closed on 7-Nov-2025: the swap is on that first close, as the
    Saved-format workbook applies a merger (Dec-2026), with no price standing
    in between. A portfolio dated after the effective date shows the merger
    already, so a run from it does not apply it again; and with no close by
    the period's end the old shares carry on as they are, and the run says
    so. Before Dec-2026 the swap was on the effective date, or on day 1 for a
    portfolio that still held the old company."""
    prices = {"O": flat(dt.date(2023, 1, 2), dt.date(2025, 9, 22)), "N": flat(dt.date(2025, 11, 7))}
    bk = toy_book(prices, [row("O", "Merger", "N", dt.date(2025, 9, 16), 1.0)])
    (ca,) = b.corporate_actions(bk, {"O"}, D0, END, [])
    assert (ca.ex, ca.new, ca.listed) == (dt.date(2025, 11, 7), "N", None)
    assert b.corporate_actions(bk, {"O"}, dt.date(2025, 9, 30), END, []) == []
    notes = []
    assert b.corporate_actions(bk, {"O"}, D0, dt.date(2025, 10, 31), notes) == []
    assert any("no close by 2025-10-31; the old shares carry on unchanged" in n for n in notes)


def test_only_the_merger_sheets_rows_make_mergers():
    """The merger sheet is the only source of mergers (Dec-2026, the draft's
    file): a DVR that stops trading gets no swap of the run's own, and an
    action only NSE flags (Book.pending) no longer keeps it from being
    rebased; a row of its own swaps it, on the sheet's date and ratio."""
    prices = {"IN9155A01020": flat(dt.date(2023, 1, 2), dt.date(2024, 8, 29), 768.65),
              "INE155A01022": flat(dt.date(2023, 1, 2), END, 1121.65)}
    bk = toy_book(prices)
    assert b.corporate_actions(bk, {"IN9155A01020"}, dt.date(2023, 9, 29), END, []) == []
    bk.pending = {"IN9155A01020": [dt.date(2024, 9, 2)]}
    assert b.pending_actions(bk, {"IN9155A01020"}) == {}
    bk = toy_book(prices, [row("IN9155A01020", "Merger", "INE155A01022", dt.date(2024, 8, 13), 0.7)])
    (ca,) = b.corporate_actions(bk, {"IN9155A01020"}, dt.date(2023, 9, 29), END, [])
    assert (ca.new, ca.new_per_old, ca.ex) == ("INE155A01022", 0.7, dt.date(2024, 8, 13))


def test_a_funds_own_nav_and_flows_file_is_read_and_merged(tmp_path):
    """"NAV and Net flow - 9 funds.xlsx" (Oct-2026): a NAV sheet and a Net
    flow sheet, names on row 1, ISINs on row 2, a row a day. A second file
    replaces the funds it has and keeps the rest; days before the main
    file's start are left out."""
    import gzip
    import csv
    import openpyxl

    def book(path, funds):
        wb = openpyxl.Workbook()
        nav, fl = wb.active, wb.create_sheet("Net flow")
        nav.title = "NAV"
        for ws, unit in ((nav, ""), (fl, " (Rs Cr)")):
            ws.append(["Date"] + [f"{n}{unit}" for n, _ in funds])
            ws.append(["ISIN"] + [i for _, i in funds])
        for d, k in ((dt.datetime(2023, 7, 31), 0), (dt.datetime(2024, 10, 1), 1), (dt.datetime(2024, 10, 3), 2)):
            nav.append([d] + [10.0 + k for _ in funds])
            fl.append([d] + [None if k == 1 else 1.5 * k for _ in funds])
        wb.save(path)

    out = tmp_path / "extra.csv.gz"
    book(tmp_path / "a.xlsx", [("A Fund", "INF000A01011"), ("B Fund", "INF000B01011")])
    assert b.extract_series_extra(str(tmp_path / "a.xlsx"), str(out)) == {"INF000A01011": "A Fund",
                                                                          "INF000B01011": "B Fund"}
    book(tmp_path / "b.xlsx", [("B Fund new", "INF000B01011")])
    b.extract_series_extra(str(tmp_path / "b.xlsx"), str(out))
    rows = list(csv.DictReader(gzip.open(out, "rt")))
    assert {(r["scheme_isin"], r["scheme"]) for r in rows} == {("INF000A01011", "A Fund"),
                                                                ("INF000B01011", "B Fund new")}
    a = [(r["date"], r["nav"], r["flow_cr"]) for r in rows if r["scheme_isin"] == "INF000A01011"]
    assert a == [("2024-10-01", "11.0", ""), ("2024-10-03", "12.0", "3.0")]


def test_day0_is_the_last_nav_day_of_the_month():
    """30-Nov-2024 was a Saturday."""
    s = {d: h.Day(nav=10.0) for d in days(dt.date(2024, 11, 1), dt.date(2024, 12, 31))}
    bk = toy_book({}, series={"F": s})
    assert b.day0_of(bk, "F", "Nov'24") == dt.date(2024, 11, 29)


def test_a_period_is_cut_at_each_anniversary_of_its_month_end():
    ys = b.years_of(dt.date(2023, 11, 30), END)
    assert [(a, c) for _, a, c in ys] == [(dt.date(2023, 11, 30), dt.date(2024, 11, 30)),
                                          (dt.date(2024, 11, 30), dt.date(2025, 11, 30)),
                                          (dt.date(2025, 11, 30), END)]
    assert ys[0][0] == "Nov-2023 to Nov-2024"


def test_the_periods_are_the_whole_span_then_each_year_from_its_own_portfolio():
    """Asked for, Oct-2026: 2023-2026, 2023-2024, 2024-2025, 2025-2026 in
    place of 3, 2 and 1 years all to the end. From the November portfolios
    to 30-Nov-2026 since Dec-2026, as the Saved-format workbook runs them;
    from the September ones to 30-Sep-2026 before."""
    assert b.END == END
    assert [(p.key, p.sheet, p.to) for p in b.PERIODS] == [
        ("2023-2026", "Nov'23", dt.date(2026, 11, 30)), ("2023-2024", "Nov'23", dt.date(2024, 11, 30)),
        ("2024-2025", "Nov'24", dt.date(2025, 11, 30)), ("2025-2026", "Nov'25", dt.date(2026, 11, 30))]
    later = b.periods_of({**b.SHEETS, "Nov'26": dt.date(2026, 11, 30)})       # a Nov-2026 portfolio, one day
    assert [p.key for p in later] == ["2023-2027", "2023-2024", "2024-2025", "2025-2026", "2026-2027"]
    assert b.cut_of("2025-2026", dt.date(2026, 12, 1)) == END                 # a moving end past it: cut
    assert b.cut_of("2025-2026", dt.date(2026, 6, 30)) == dt.date(2026, 6, 30)


def _one_share_fund():
    """A fund of two shares on Nov'23 and Nov'24, its NAV and the shares
    moving every day, every weekday a market day. The published holdings are
    3% off the day-0 close, as an AMC's month-end valuation can be, so a
    period started from them (the manager's 1-year sheets) and one started
    in whole shares at the close (his 3-year sheet) are not the same fund:
    2023-2024 must start the second way to be 2023-2026's first year."""
    ds = days(dt.date(2023, 9, 1), END)
    px = {"INE000X01011": {d: 100.0 + (i % 13) - 0.01 * i for i, d in enumerate(ds)},
          "INE000Z01011": {d: 250.0 - (i % 7) + 0.02 * i for i, d in enumerate(ds)}}
    series = {"F": {d: h.Day(nav=10.0 + 0.003 * i, flow=(i % 5 - 2) * 0.01) for i, d in enumerate(ds)}}
    bk = toy_book(px, series=series)
    for sheet, d0 in (("Nov'23", dt.date(2023, 11, 30)), ("Nov'24", D0)):
        lines = []
        for isin, name, shares in (("INE000X01011", "X Ltd", 1000.5), ("INE000Z01011", "Z Ltd", 400.0)):
            mv = shares * px[isin][d0] * 1.03 / 1e7
            lines.append(dict(scheme="Fund F", asset="Equity", kind="Domestic Equities", name=name, isin=isin,
                              mcap="", shares=repr(shares), mv=repr(mv), aum="0.0002", weight="50", month=""))
        bk.portfolios[(sheet, "F")] = lines
    bk.expense = {"F": {(2023, 8): 1.2}}
    bk.flow_days = {"F": set(ds)}
    return bk


def test_a_year_is_the_first_year_of_the_whole_span_day_for_day(monkeypatch):
    """2023-2024 starts from the same portfolio on the same day as 2023-2026,
    so it must be that run's first year to the last digit -- and 2024-2025
    starts again, from Nov'24's portfolio at that day's NAV."""
    bk = _one_share_fund()
    runs = {}
    for key in ("2023-2026", "2023-2024", "2024-2025"):
        inp, _, _ = b.inputs_for(bk, "F", key, END)
        runs[key] = h.run(inp, end=b.cut_of(key, END))[0]
    year = runs["2023-2024"]
    assert year[-1]["date"] == D0                                              # 30-Nov-2024, a Saturday
    assert year == runs["2023-2026"][:len(year)]
    nxt = runs["2024-2025"]
    assert (nxt[0]["date"], nxt[-1]["date"]) == (D0, dt.date(2025, 11, 28))      # the 30th a Sunday
    assert nxt[0]["holiday_nav"] == nxt[0]["actual_nav"]                      # day 0: back to the NAV
    assert b.jobs_for(bk) == [("F", "2023-2026"), ("F", "2023-2024"), ("F", "2024-2025")]   # no Nov'25 portfolio
    # the tile runs to a moving end past 30-Nov-2026: every period still stops at its own
    monkeypatch.setattr(b, "_END", b._END)                 # compute() sets the pool's globals; put them back after
    monkeypatch.setattr(b, "_BOOK", b._BOOK)
    got = {key: res[2][-1]["date"] for (_, key), res, _, _ in b.compute(book=bk, jobs=1, end=dt.date(2026, 12, 15))}
    assert got == {"2023-2026": END, "2023-2024": D0, "2024-2025": dt.date(2025, 11, 28)}


def test_every_portfolio_opens_in_whole_shares_at_the_files_close_and_day1_rounds_down():
    """As the manager's large-cap workbooks (Oct-2026): Portfolio!U "Opening
    shares" = ROUNDDOWN(value x 10^7 / the Price sheet's day-0 close) for
    Nov'24 as for Nov'23, never the published count, and day 1's trades
    rounded down like every other day's. Nov'24's published holdings here
    are 3% off the close, as UPL's were once the price file restated its
    closes for a later rights issue: the count must be the one that goes
    with the file's price -- 3% more shares -- not the published one, or the
    line loses that 3% on day 1."""
    bk = _one_share_fund()
    inp, _, _ = b.inputs_for(bk, "F", "2024-2025", END)
    assert (inp.day0_whole_shares, inp.day0_published, inp.day1_roundup) == (True, False, False)
    shares, _ = h.opening_book(inp, [])
    assert shares["INE000X01011"] == 1030                  # ROUNDDOWN(1000.5 x 1.03), not the 1000.5 published
    assert shares["INE000Z01011"] == 412                   # 400 x 1.03


def test_every_period_of_a_fund_takes_its_flows_from_one_source():
    """The source is chosen once for the fund, on all its days to the end
    (manager_flows_of): his column agrees with the flows file through
    2023-24 and is another series after, so it is not used -- by 2023-2024
    either, which on its own days alone would have taken it, and would then
    no longer be 2023-2026's first year."""
    bk = _one_share_fund()
    flows = {d: x.flow for d, x in bk.series["F"].items()}
    bk.manager_flows = {("name", "Fund F"): {d: (round(f, 2) if d <= D0 else f + 3.0)
                                             for d, f in flows.items() if f}}
    notes = {key: b.inputs_for(bk, "F", key, END)[2] for key in ("2023-2026", "2023-2024")}
    assert all(any(n.startswith("flows from the flows file") for n in ns) for ns in notes.values())
    runs = {key: h.run(b.inputs_for(bk, "F", key, END)[0], end=b.cut_of(key, END))[0]
            for key in ("2023-2026", "2023-2024")}
    assert runs["2023-2024"] == runs["2023-2026"][:len(runs["2023-2024"])]


def test_the_workbook_carries_every_periods_dividends(tmp_path):
    """The working file's Dividend sheet is shared by the periods; since they
    end on different dates, it must be their union by date. A company held
    from Nov'24 pays in 2024-25 (2024-2025's run days) and in 2025-26
    (2025-2026's): both are on the sheet."""
    import openpyxl
    bk = _one_share_fund()
    ds = days(dt.date(2023, 9, 1), END)
    isins = ("INE000X01011", "INE000Y01011", "INE000Z01011")
    bk.prices = h.PriceBook({"INE000X01011": {d: 100.0 for d in ds}, "INE000Y01011": {d: 50.0 for d in ds},
                             "INE000Z01011": {d: 250.0 for d in ds}})
    bk.first_close = {i: ds[0] for i in isins}
    bk.last_close = {i: ds[-1] for i in isins}
    y = dict(scheme="Fund F", asset="Equity", kind="Domestic Equities", name="Y Ltd", isin="INE000Y01011",
             mcap="", shares="500", mv="0.025", aum="0.125", weight="20", month="")
    bk.portfolios[("Nov'24", "F")] = bk.portfolios[("Nov'24", "F")] + [y]
    bk.portfolios[("Nov'25", "F")] = [dict(r) for r in bk.portfolios[("Nov'24", "F")]]
    paid = {dt.date(2025, 3, 3): 4.0, dt.date(2026, 3, 3): 5.0}
    bk.dividends = {"INE000Y01011": dict(paid)}
    parts = b.workbook_parts(bk, "F", END)
    assert [k for k, *_ in parts] == ["2023-2026", "2023-2024", "2024-2025", "2025-2026"]
    out = tmp_path / "f.xlsx"
    b.write_workbook(parts, str(out), END)
    wb = openpyxl.load_workbook(out)
    assert {"Portfolio 2023-2026", "Portfolio 2023-2024", "Portfolio 2024-2025", "Portfolio 2025-2026"} <= set(wb.sheetnames)
    # each period on a sheet of its own, to its own 30 November
    assert wb.sheetnames[:4] == ["2023-2026 Nov23-Nov26", "2023-2024 Nov23-Nov24", "2024-2025 Nov24-Nov25",
                                 "2025-2026 Nov25-Nov26"]
    # the Summary: 4 period rows, "Year by year" with 2023-2026's three years only, the day tables where
    # summary_grid puts them (rows 5-8; Y0 = 10; years 12-14; the note 15; T0 = 18)
    sm = wb["Summary"]
    assert [sm.cell(r, 1).value.split(" ")[0] for r in range(5, 9)] == ["2023-2026", "2023-2024", "2024-2025", "2025-2026"]
    assert sm.cell(10, 1).value == "Year by year"
    assert [sm.cell(r, 1).value for r in (12, 13, 14)] == ["2023-2026"] * 3 and sm.cell(15, 2).value is None
    assert str(sm.cell(18, 1).value).startswith("2023-2026, from") and str(sm.cell(18, 19).value).startswith("2025-2026, from")
    sd = wb["Dividend"]
    found = {}
    for row in sd.iter_rows(values_only=True):
        for v in row:
            if isinstance(v, dt.datetime) and v.date() in paid:
                found[v.date()] = True
            if v in paid.values():
                found[v] = True
    assert set(paid) <= set(found) and set(paid.values()) <= set(found)


def test_a_share_one_period_receives_keeps_its_price_where_another_holds_it_from_day0(tmp_path):
    """Nov'24 holds P, which merges into Z on 3-Mar-2025; Nov'23 holds Z
    itself. The Price sheet is shared, and 2024-2025 receiving Z on that day
    must not blank Z's closes before it: 2023-2026's and 2023-2024's day 0
    would find no price, leave Z out and spread it over the rest (Bharti
    Airtel and its partly paid share in Invesco India Flexi Cap's workbook,
    found Oct-2026)."""
    import openpyxl
    bk = _one_share_fund()
    ds = days(dt.date(2023, 9, 1), END)
    ex = dt.date(2025, 3, 3)
    P, Z = "INE000P01011", "INE000Z01011"
    bk.prices._d[P] = ([d for d in ds if d < ex], [80.0 for d in ds if d < ex])
    bk.first_close[P], bk.last_close[P] = ds[0], max(d for d in ds if d < ex)
    nov24 = bk.portfolios[("Nov'24", "F")]
    nov24[1] = dict(nov24[1], isin=P, name="P Ltd")
    bk.mergers = [row(P, "Merger", Z, ex, 1.0, company="P Ltd", new_company="Z Ltd")]
    parts = b.workbook_parts(bk, "F", END)
    assert [(c.isin, c.new) for c in parts[2][1].corporate_actions] == [(P, Z)]   # 2024-2025 gets the swap
    out = tmp_path / "f.xlsx"
    b.write_workbook(parts, str(out), END)
    sp = openpyxl.load_workbook(out)["Price"]
    head = [c.value for c in sp[3]]
    col = next(i for i, v in enumerate(head) if isinstance(v, dt.datetime) and v.date() == dt.date(2023, 11, 30))
    z = next(r for r in sp.iter_rows(min_row=4, values_only=True) if r[1] == Z)
    assert z[col] == pytest.approx(bk.prices.asof(Z, dt.date(2023, 11, 30))[0])


def test_a_company_listed_after_the_period_ends_is_named_on_the_period(monkeypatch):
    """2024-2025 ends on 30-Nov-2025 between a demerger and the new company's
    listing: Z Ltd's demerger of C Ltd is effective 17-Nov-2025, and C lists
    on 9-Dec-2025. What came from Z counts for nothing on the period's last
    day, as the manager's rule has it, and the period says so -- the edge is
    not clean. 2023-2026, which runs past the listing, gets C and says
    nothing. (Until Dec-2026 this was Piramal Enterprises' merger into
    Piramal Finance, 16-Sep-2025 and 7-Nov-2025, either side of the Sept
    periods' 2024-2025 end. A merger now waits for the new company's first
    close instead: the test after this one.)"""
    bk = _one_share_fund()
    ds = days(dt.date(2023, 9, 1), END)
    C, listed = "INE000C01011", dt.date(2025, 12, 9)
    bk.prices._d[C] = ([d for d in ds if d >= listed], [30.0 for d in ds if d >= listed])
    bk.first_close[C], bk.last_close[C] = listed, END
    bk.mergers = [row("INE000Z01011", "Demerger", C, dt.date(2025, 11, 17), 0.5, company="Z Ltd",
                      new_company="C Ltd")]
    monkeypatch.setattr(b, "_BOOK", bk)
    monkeypatch.setattr(b, "_END", END)
    out = {key: b._one(("F", key)) for key in ("2023-2026", "2024-2025")}
    check = out["2024-2025"][1][4]
    assert ("C Ltd lists only on 09 Dec 2025, after this period ends, so what came from Z Ltd on 17 Nov 2025 "
            "counts for nothing here") in check and "of the fund on day 0" in check
    assert "lists only on" not in out["2023-2026"][1][4]


def test_a_merger_waiting_on_its_new_company_keeps_the_old_shares_and_the_period_says_so(monkeypatch):
    """Z Ltd, about half the fund, last trades on 21-Nov-2025 and merges into
    N Ltd from 17-Nov-2025; N first closes on 9-Dec-2025, after 2024-2025
    ends. That period never applies the merger -- one is applied on the new
    company's first close, as the Saved-format workbook does it (Dec-2026) --
    so Z stays in the fund at its last close, not rebased for want of one
    since the merger is pending, and the period says what its last day
    rests on. 2023-2026 runs on and swaps Z for N on 9-Dec-2025, under the
    name NEW_COMPANY_NAMES gives N, not the merger sheet's.

    Until Dec-2026 the merger was applied on its effective date and N valued
    at Z's last close until it listed (Inputs.standin, for Piramal Finance):
    the same price by another road. When the stand-in went, the merger left
    the run's corporate actions, where the page looked for it, and for a
    while no period said anything (holiday_nav_batch.unlisted_at_end)."""
    bk = _one_share_fund()
    ds = days(dt.date(2023, 9, 1), END)
    Z, N, listed = "INE000Z01011", "INE000N01011", dt.date(2025, 12, 9)
    zd, zp = bk.prices._d[Z]
    cut = [i for i, d in enumerate(zd) if d <= dt.date(2025, 11, 21)]
    bk.prices._d[Z] = ([zd[i] for i in cut], [zp[i] for i in cut])
    bk.last_close[Z] = dt.date(2025, 11, 21)
    bk.prices._d[N] = ([d for d in ds if d >= listed], [300.0 for d in ds if d >= listed])
    bk.first_close[N], bk.last_close[N] = listed, END
    bk.mergers = [row(Z, "Merger", N, dt.date(2025, 11, 17), 1.0, company="Z Ltd",
                      new_company="N Ltd (formerly N Housing Ltd)")]
    monkeypatch.setattr(b, "NEW_COMPANY_NAMES", {N: "N Ltd"})
    monkeypatch.setattr(b, "_BOOK", bk)
    monkeypatch.setattr(b, "_END", END)
    _, (_, _, _, _, check), acts, notes = b._one(("F", "2024-2025"))
    assert acts == []
    assert any("no close by 2025-11-30; the old shares carry on unchanged" in n for n in notes)
    assert not any("spread over the rest" in n for n in notes)                 # Z is not rebased
    assert ("N Ltd lists only on 09 Dec 2025, after this period ends, so Z Ltd is kept at its last price "
            "here, waiting for the merger") in check
    _, (_, _, _, _, check), acts, _ = b._one(("F", "2023-2026"))
    assert [(a["action"], a["new_name"]) for a in acts] == [("Merger", "N Ltd")]
    assert "lists only on" not in check


def test_a_share_with_no_price_for_over_a_month_is_rebased_and_the_period_says_so(monkeypatch):
    """Z Ltd, half the fund, has no close from 2-Jan-2024 to 29-Feb-2024: on
    the first market day more than a month after its last close it is left
    out and its value spread over X Ltd -- the holdings still priced, none of
    it to cash, since Dec-2026 (Inputs.rebase_into_holdings) -- and every
    period that holds
    it then says so on the page. 2024-2025 starts after it trades again."""
    bk = _one_share_fund()
    ds, ps = bk.prices._d["INE000Z01011"]
    gap = [i for i, d in enumerate(ds) if dt.date(2024, 1, 2) <= d <= dt.date(2024, 2, 29)]
    bk.prices._d["INE000Z01011"] = ([d for i, d in enumerate(ds) if i not in gap],
                                    [p for i, p in enumerate(ps) if i not in gap])
    monkeypatch.setattr(b, "_BOOK", bk)
    monkeypatch.setattr(b, "_END", END)
    out = {key: b._one(("F", key)) for key in ("2023-2026", "2023-2024", "2024-2025")}
    for key in ("2023-2026", "2023-2024"):
        check, notes = out[key][1][4], out[key][3]
        # last close Mon 1-Jan-2024; a month on is Thu 1-Feb, so out on Fri 2-Feb
        assert "Z Ltd had no price for over a month, so on 02 Feb 2024 it was left out and its" in check
        assert "of the fund spread over the rest" in check
        assert sum("no close since 2024-01-01" in n and "spread over the rest" in n for n in notes) == 1
    assert "no price for over a month" not in out["2024-2025"][1][4]
    # 2023-2024 is still 2023-2026's first year, day for day
    assert out["2023-2024"][1][2] == out["2023-2026"][1][2][:len(out["2023-2024"][1][2])]


def test_a_merger_after_the_period_or_missing_its_isin_still_keeps_the_share_from_being_rebased(monkeypatch):
    """Z stops trading after 15-Oct-2024 and merges into X on 16-Dec-2024, so
    it is a month without a close from 16-Nov. 2023-2024 ends (29-Nov-2024)
    before the merger and does not apply it, 2023-2026 does: neither rebases Z, so
    2023-2024 is still 2023-2026's first year day for day. With no ISIN for
    the new company the sheet's row is applied by neither, and Z is still
    waited for."""
    bk = _one_share_fund()
    ds, ps = bk.prices._d["INE000Z01011"]
    keep = [i for i, d in enumerate(ds) if d <= dt.date(2024, 10, 15)]
    bk.prices._d["INE000Z01011"] = ([ds[i] for i in keep], [ps[i] for i in keep])
    bk.last_close["INE000Z01011"] = dt.date(2024, 10, 15)
    bk.mergers = [row("INE000Z01011", "Merger", "INE000X01011", dt.date(2024, 12, 16), 1.0,
                      company="Z Ltd", new_company="X Ltd")]
    monkeypatch.setattr(b, "_BOOK", bk)
    monkeypatch.setattr(b, "_END", END)
    out = {key: b._one(("F", key)) for key in ("2023-2026", "2023-2024")}
    assert out["2023-2024"][1][2] == out["2023-2026"][1][2][:len(out["2023-2024"][1][2])]
    for key in out:
        assert not any("spread over the rest" in n for n in out[key][3])
    bk.mergers = [dict(bk.mergers[0], new_isin="")]
    res = b._one(("F", "2023-2026"))
    assert any("left as it is" in n for n in res[3]) and not any("spread over the rest" in n for n in res[3])


def test_a_rebase_on_another_periods_day0_leaves_at_its_last_close_in_the_working_file(tmp_path):
    """Z last trades on Mon 28-Oct-2024 and has no corporate action: a month
    on is Thu 28-Nov, so 2023-2026 rebases it on Fri 29-Nov-2024, which is
    2024-2025's day 0. That day's Price column holds a close only if it is
    at most a week old, so the Working block takes the close Z leaves at
    from the engine, not from it. And a day-0 price the Price sheet does
    not have reads blank, not 0."""
    import openpyxl
    bk = _one_share_fund()
    ds, ps = bk.prices._d["INE000Z01011"]
    keep = [i for i, d in enumerate(ds) if d <= dt.date(2024, 10, 28)]
    bk.prices._d["INE000Z01011"] = ([ds[i] for i in keep], [ps[i] for i in keep])
    bk.last_close["INE000Z01011"] = dt.date(2024, 10, 28)
    parts = b.workbook_parts(bk, "F", END)[:2]               # 2023-2026 and 2023-2024
    parts.append(b.workbook_parts(bk, "F", END)[2])          # and 2024-2025, day 0 29-Nov-2024
    out = tmp_path / "f.xlsx"
    runs = b.write_workbook(parts, str(out), END)
    assert [(e.day, e.isin) for e in runs[0].rebased] == [(D0, "INE000Z01011")]
    name, c0 = runs[0].block_of[D0]
    ws = openpyxl.load_workbook(out)[name]
    gone = [r for r in range(18, 21) if ws.cell(r, c0 + 6).value == "=0" and ws.cell(r, c0 + 7).value == "=0"]
    assert len(gone) == 1                                    # Z's row: no holding, no shares
    assert ws.cell(gone[0], c0 + 13).value == pytest.approx(ps[keep[-1]])    # its last close, 28-Oct
    other = 18 if gone[0] != 18 else 19                      # X's row gets its share of Z's value
    S, Q = (openpyxl.utils.get_column_letter(c0 + k) for k in (6, 4))
    assert ws.cell(other, c0 + 10).value == f"={S}{other}/100*({Q}$8+{Q}$11)"
    pf = openpyxl.load_workbook(out)["Portfolio 2023-2026"]
    assert any(isinstance(c.value, str) and c.value.startswith('=IFERROR(IF(INDEX(') and '="",""' in c.value
               for c in pf["O"])


def test_a_demerged_company_listed_after_the_period_ends_is_not_called_never_credited():
    bk = toy_book({"INE001A01011": flat(dt.date(2023, 9, 1)), "INE002A01011": flat(dt.date(2024, 12, 9))},
                  [row("INE001A01011", "Demerger", "INE002A01011", dt.date(2024, 9, 20), 1.0)])
    notes = []
    acts = b.corporate_actions(bk, {"INE001A01011"}, dt.date(2023, 9, 29), dt.date(2024, 9, 30), notes)
    assert acts == []
    assert notes == ["Parent Ltd: Child Ltd (effective 2024-09-20) lists only on 2024-12-09, after this period "
                     "ends, so this period does not get it"]


def test_the_summary_has_the_results_the_years_and_a_day_table_a_period():
    full = [dict(date=dt.date(2023, 11, 30), actual_nav=10.0, holiday_nav=10.0),
            dict(date=dt.date(2024, 11, 29), actual_nav=11.0, holiday_nav=10.5),
            dict(date=dt.date(2025, 11, 28), actual_nav=12.0, holiday_nav=11.0),
            dict(date=END, actual_nav=13.0, holiday_nav=12.0)]
    year = [dict(date=dt.date(2025, 11, 28), actual_nav=10.0, holiday_nav=10.0),
            dict(date=END, actual_nav=11.0, holiday_nav=12.0)]
    g = b.summary_grid("Fund X", [("2023-2026", dt.date(2023, 11, 30), full, END),
                                  ("2025-2026", dt.date(2025, 11, 28), year, END)])
    assert g[4][1] == "Period" and (g[5][1], g[6][1]) == ("2023-2026", "2025-2026")
    assert g[6][7] == pytest.approx(0.1) and g[6][8] == pytest.approx(0.2) and g[6][9] == pytest.approx(-0.1)
    # year by year: the three-year period only; the one-year period would only repeat its own row
    assert g[8][1] == "Year by year"
    assert [(g[r][1], g[r][2]) for r in (10, 11, 12)] == [
        ("2023-2026", "Nov-2023 to Nov-2024"), ("2023-2026", "Nov-2024 to Nov-2025"), ("2023-2026", "Nov-2025 to Nov-2026")]
    assert g[13][1] == b.YEARS_NOTE
    t0 = 8 + 2 + 3 + 3                                      # day table label row
    assert g[t0][1].startswith("2023-2026, from") and g[t0][7].startswith("2025-2026, from")
    assert g[t0 + 2][1] == 0 and g[t0 + 3][9] == 12.0


def test_shares_received_in_one_action_take_part_in_the_next():
    """The Tata Motors DVR became ordinary shares on 30-Aug-2024 (a merger
    sheet row); those went ex for the commercial-vehicles demerger on
    14-Oct-2025 like any others, so a fund that held only the DVR on day 0
    gets the new company too."""
    prices = {"IN9155A01020": flat(dt.date(2023, 1, 2), dt.date(2024, 8, 29), 768.65),
              "INE155A01022": flat(dt.date(2023, 1, 2), END, 1121.65),
              "INE1TAE01010": flat(dt.date(2025, 11, 12), END, 330.0)}
    eff = dt.date(2025, 10, 1)
    bk = toy_book(prices, [row("IN9155A01020", "Merger", "INE155A01022", dt.date(2024, 8, 30), 0.7),
                           row("INE155A01022", "Demerger", "INE1TAE01010", eff, 1.0)],
                  ex_dates={("INE155A01022", eff.isoformat()): dt.date(2025, 10, 14)})
    acts = b.corporate_actions(bk, {"IN9155A01020"}, dt.date(2023, 9, 29), END, [])
    assert [(ca.isin, ca.action, ca.new, ca.ex) for ca in acts] == [
        ("IN9155A01020", "Merger", "INE155A01022", dt.date(2024, 8, 30)),
        ("INE155A01022", "Demerger", "INE1TAE01010", dt.date(2025, 11, 12))]


def test_a_received_company_does_not_get_a_demerger_that_went_ex_before_it_arrived():
    prices = {"O": flat(dt.date(2023, 1, 2), dt.date(2025, 6, 30)), "N": flat(dt.date(2023, 1, 2)),
              "C": flat(dt.date(2025, 7, 1))}
    bk = toy_book(prices, [row("O", "Merger", "N", dt.date(2025, 7, 1), 1.0),
                           row("N", "Demerger", "C", dt.date(2025, 5, 1), 1.0)],
                  ex_dates={("N", "2025-05-01"): dt.date(2025, 5, 20)})
    acts = b.corporate_actions(bk, {"O"}, D0, END, [])
    assert [(ca.isin, ca.action) for ca in acts] == [("O", "Merger")]


def test_fund_units_take_the_liquid_or_the_other_rule_by_name():
    unit = lambda name: {"kind": "Domestic Mutual Funds Units", "name": name}   # noqa: E731
    assert b.asset_type(unit("Sundaram Liquid Fund(G)-Direct Plan")).endswith("(liquid)")
    assert b.asset_type(unit("Tata Money Market Fund(G)-Direct Plan")).endswith("(liquid)")
    assert b.asset_type(unit("Quant Gilt Fund(G)-Direct Plan")).endswith("(liquid)")
    assert b.asset_type(unit("Axis NIFTY 50 ETF")).endswith("(other than liquid)")
    assert b.asset_type(unit("ITI Banking & PSU Debt Fund(G)-Direct Plan")).endswith("(other than liquid)")
    assert b.asset_type({"kind": "Domestic Equities", "name": "PNB Gilts Ltd."}) == "Domestic Equities"
    assert b.asset_type({"kind": "Domestic Equities", "name": "x"}) == "Domestic Equities"


def test_only_actions_on_what_the_run_holds_are_listed():
    """A company held only through futures is spread over the rest on day 0,
    so its merger changes nothing and is not listed as applied."""
    m = h.CorporateAction(isin="F", action="Merger", ex=dt.date(2025, 9, 16), new="N", new_per_old=1.0)
    d = h.CorporateAction(isin="N", action="Demerger", ex=dt.date(2026, 1, 5), new="C", new_per_old=1.0)
    inp = dataclasses.replace(h.Inputs(fund="x", day0=D0, lines=[], prices=h.PriceBook({}), series={},
                                       expense_ratio={}, dividends={}, rules={}), corporate_actions=[m, d])
    assert b.applied(inp, {"A"}) == []
    assert b.applied(inp, {"F"}) == [m, d]


def test_the_ace_expense_ratio_export_is_read_one_column_a_fund(tmp_path, monkeypatch):
    """expense_ratio333.xlsx: names in one row, ISINs in the next, then one
    row a month end; a blank is a month the fund had no ratio."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append([None])
    ws.append([" >>Query Output: DataTemplate1"])
    ws.append([None, "Fund A-Reg(G)", "Fund B-Reg(G)"])
    ws.append([None, "INF000A01011", "INF000B01011"])
    ws.append([None, "NEW", "NEW"])
    ws.append(["EXR_Expense Ratio Month End Date", "EXR_Expense Ratio(%)", "EXR_Expense Ratio(%)"])
    ws.append([dt.datetime(2026, 8, 31), 1.37, None])
    ws.append([dt.datetime(2026, 9, 30), 1.38, 2.1])
    ws.append(["Accord Fintech Pvt Ltd has taken all the necessary steps"])
    src = tmp_path / "er.xlsx"
    wb.save(src)
    monkeypatch.setattr(b, "EXPENSE", str(tmp_path / "expense-ratio.csv"))
    b.extract_expense(str(src))
    rows = (tmp_path / "expense-ratio.csv").read_text().splitlines()
    assert rows == ["scheme_isin,scheme,month,expense_ratio_pct", "INF000A01011,Fund A-Reg(G),202608,1.37",
                    "INF000A01011,Fund A-Reg(G),202609,1.38", "INF000B01011,Fund B-Reg(G),202609,2.1"]


def test_a_file_of_more_funds_adds_them_and_moves_nothing_else(tmp_path, monkeypatch):
    """portfolio_remaining_1.xlsx: one sheet, the month in a column. Its funds
    are added (or replace the fund-month they had); an OLD ISIN of a fund it
    lists under its NEW one is left out; every other row stays as it was."""
    import csv
    import gzip
    from openpyxl import Workbook
    port = tmp_path / "portfolios.csv.gz"
    kept = [dict(sheet="Nov'23", scheme="Fund A", scheme_isin="INFA", asset="Equity", kind="Domestic Equities",
                 name="Co One", isin="INE001A01011", mcap="Large Cap", shares="100.0", mv="1.5", aum="10.0",
                 weight="15.0", month="202311"),
            dict(sheet="Nov'25", scheme="Fund B", scheme_isin="INFB", asset="Equity", kind="Domestic Equities",
                 name="Co Two", isin="INE002A01011", mcap="Mid Cap", shares="5.0", mv="0.5", aum="9.0",
                 weight="5.5", month="202511")]
    with gzip.open(port, "wt", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=b.PORT_COLS)
        w.writeheader()
        w.writerows(kept)
    before = gzip.open(port, "rt").read().splitlines()
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Scheme Name", "SD_Scheme ISIN", "SD_Scheme ISIN Remark", "PD_Instrument Asset",
               "PD_Instrument Asset type", "PD_Instrument Name", "PD_Company ISIN no", "PD_Instrument SEBI Mcap Type",
               "PD_No of Shares", "PD_Market Value", "PD_Scheme AUM", "PD_Holding (%)", "PD_Month End"])
    ws.append(["Fund B", "INFB", "NEW", "Equity", "Domestic Equities", "Co Three", "INE003A01011", "Small Cap",
               7, 0.7, 9.5, 7.4, 202511])
    ws.append(["Fund C", "INFC", "NEW", "Equity", "Domestic Equities", "JSW Dulux Ltd.", "INE133A01029", "Mid Cap",
               600000, 19.857, 2000, 1.0, 202511])
    ws.append(["Fund C", "XXFC", "OLD", "Equity", "Domestic Equities", "JSW Dulux Ltd.", "INE133A01029", "Mid Cap",
               600000, 19.857, 2000, 1.0, 202511])
    ws.append(["Fund C", "INFC", "NEW", "Equity", "Domestic Equities", "Co One", "INE001A01011", "Large Cap",
               3, 0.1, 2000, 0.1, 202512])
    src = tmp_path / "remaining.xlsx"
    wb.save(src)
    monkeypatch.setattr(b, "PORTFOLIOS", str(port))
    assert b.extract_portfolios(str(src)) == 2
    after = list(csv.DictReader(gzip.open(port, "rt", newline="")))
    assert gzip.open(port, "rt").read().splitlines()[:2] == before[:2]        # Fund A, as it was
    assert [(r["scheme_isin"], r["sheet"], r["isin"]) for r in after] == [
        ("INFA", "Nov'23", "INE001A01011"), ("INFB", "Nov'25", "INE003A01011"), ("INFC", "Nov'25", "INE133A01029")]
    # JSW Dulux as the export has it, its post-split ISIN and shares: the price file does not price that ISIN,
    # so day 0 rebases the line, as the manager's sheet does with a line it cannot price
    assert (float(after[2]["shares"]), float(after[2]["mv"])) == (600000.0, 19.857)


def test_the_selection_sent_again_keeps_the_funds_a_file_of_more_funds_added(tmp_path, monkeypatch):
    import csv
    import gzip
    from openpyxl import Workbook
    port = tmp_path / "portfolios.csv.gz"
    with gzip.open(port, "wt", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=b.PORT_COLS)
        w.writeheader()
        for isin in ("INFA", "INFC"):                         # A from the selection, C merged in since
            w.writerow(dict(sheet="Nov'25", scheme=f"Fund {isin[-1]}", scheme_isin=isin, kind="Domestic Equities",
                            name="Co", isin="INE001A01011", shares="1.0", mv="1.0", aum="10.0", month="202511"))
    wb = Workbook()
    wb.remove(wb.active)
    for sheet in b.SHEETS:
        ws = wb.create_sheet(sheet)
        ws.append(["Scheme Name", "SD_Scheme ISIN", "PD_Instrument Asset type", "PD_Company ISIN no",
                   "PD_No of Shares", "PD_Market Value", "PD_Scheme AUM"])
        ws.append(["Fund A", "INFA", "Domestic Equities", "INE002A01011", 2, 2.0, 11.0])
    src = tmp_path / "selection.xlsx"
    wb.save(src)
    monkeypatch.setattr(b, "PORTFOLIOS", str(port))
    b.extract_portfolios(str(src), keep_others=True)
    rows = list(csv.DictReader(gzip.open(port, "rt", newline="")))
    assert [(r["scheme_isin"], r["sheet"], r["isin"]) for r in rows] == [
        ("INFA", "Nov'23", "INE002A01011"), ("INFA", "Nov'24", "INE002A01011"), ("INFA", "Nov'25", "INE002A01011"),
        ("INFC", "Nov'25", "INE001A01011")]
    b.extract_portfolios(str(src))                            # the desk's extract: the selection is the whole file
    assert {r["scheme_isin"] for r in csv.DictReader(gzip.open(port, "rt", newline=""))} == {"INFA"}


def _serial(d):
    return float((d - dt.date(1899, 12, 30)).days)


def test_a_dividend_file_replaces_the_ex_dates_it_covers_and_keeps_the_rest(tmp_path, monkeypatch):
    """Holiday NAV Dividend.xlsx, or the last few weeks of it: the dividends
    from its first ex-date column to its last are the file's; every other
    row is left as it was, text and all."""
    from openpyxl import Workbook
    divs = tmp_path / "dividends-hnav.csv"
    divs.write_text("isin,ex_date,amount,company\n"
                    "INE002A01018,2023-08-21,9.0,Reliance Industries Ltd\n"         # before the file: kept
                    "INE009A01021,2026-10-06,5.0,Infosys Ltd\n"                     # inside it, not in it: gone
                    "INE860A01027,2026-10-20,1.0000000000000002,HCL Technologies Ltd\n")  # after it: kept as written
    wb = Workbook()
    ws = wb.active
    ws.title = "Dividend"
    ws.append(["Holiday NAV Dividend", None, _serial(dt.date(2026, 10, 21))])     # a lone date in a title row
    ws.append([None])
    ws.append([None, None, _serial(dt.date(2026, 10, 1)), _serial(dt.date(2026, 10, 16))])
    ws.append(["HCL Technologies Ltd", "INE860A01027", None, 12.0])
    ws.append(["HCL Technologies Ltd", "INE860A01027", None, 99.0])            # listed twice: the first row counts
    ws.append(["Infosys Ltd", "INE009A01021", 0, None])                        # a 0 is no dividend
    ws.append(["Reliance Industries Ltd", "INE002A01018", 5.5, None])
    src = tmp_path / "div.xlsx"
    wb.save(src)
    monkeypatch.setattr(b, "DIVIDENDS", str(divs))
    assert b.extract_dividends(str(src)) == 2
    assert divs.read_text().splitlines() == [
        "isin,ex_date,amount,company",
        "INE002A01018,2023-08-21,9.0,Reliance Industries Ltd",
        "INE002A01018,2026-10-01,5.5,Reliance Industries Ltd",
        "INE860A01027,2026-10-16,12.0,HCL Technologies Ltd",
        "INE860A01027,2026-10-20,1.0000000000000002,HCL Technologies Ltd"]


def test_a_dividend_file_without_a_date_row_is_refused(tmp_path, monkeypatch):
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.append(["HCL Technologies Ltd", "INE860A01027", 12.0])
    src = tmp_path / "div.xlsx"
    wb.save(src)
    monkeypatch.setattr(b, "DIVIDENDS", str(tmp_path / "dividends-hnav.csv"))
    with pytest.raises(ValueError, match="no row of ex-date serials"):
        b.extract_dividends(str(src))
    assert not (tmp_path / "dividends-hnav.csv").exists()


def test_a_dividend_file_of_a_few_shares_does_not_wipe_its_weeks(tmp_path, monkeypatch):
    """Two shares' dividends for 1-21 Oct where the file in use has fifty is a
    file cut short, not fifty dividends taken back: refused, nothing written."""
    from openpyxl import Workbook
    divs = tmp_path / "dividends-hnav.csv"
    rows = [f"INE{i:03d}A01011,2026-10-{1 + i % 20:02d},2.0,Co {i}" for i in range(50)]
    divs.write_text("isin,ex_date,amount,company\n" + "\n".join(rows) + "\n")
    before = divs.read_text()
    wb = Workbook()
    ws = wb.active
    ws.append([None, None, _serial(dt.date(2026, 10, 1)), _serial(dt.date(2026, 10, 21))])
    ws.append(["Co 1", "INE001A01011", 2.0, None])
    ws.append(["Co 2", "INE002A01011", None, 2.0])
    src = tmp_path / "div.xlsx"
    wb.save(src)
    monkeypatch.setattr(b, "DIVIDENDS", str(divs))
    with pytest.raises(b.Refused, match="It has 2 dividends for 01 Oct 2026 to 21 Oct 2026, where 50 are on file"):
        b.extract_dividends(str(src))
    assert divs.read_text() == before


@pytest.mark.parametrize("on_file, sent, ok", [(50, 48, True), (50, 45, True), (50, 44, False), (4, 1, True), (8, 1, False)])
def test_a_correction_that_drops_a_dividend_or_two_is_taken(tmp_path, monkeypatch, on_file, sent, ok):
    """The guard refuses a file a tenth short (and more than five) for its
    dates, not one that takes back the odd wrong dividend."""
    from openpyxl import Workbook
    divs = tmp_path / "dividends-hnav.csv"
    divs.write_text("isin,ex_date,amount,company\n" + "".join(
        f"INE{i:03d}A01011,2026-10-{1 + i % 20:02d},2.0,Co {i}\n" for i in range(on_file)))
    wb = Workbook()
    ws = wb.active
    ws.title = "Dividend"
    cols = [dt.date(2026, 10, d) for d in range(1, 22)]
    ws.append([None, None] + [_serial(d) for d in cols])
    for i in range(sent):
        ws.append([f"Co {i}", f"INE{i:03d}A01011"] + [2.0 if d.day == 1 + i % 20 else None for d in cols])
    src = tmp_path / "div.xlsx"
    wb.save(src)
    monkeypatch.setattr(b, "DIVIDENDS", str(divs))
    if ok:
        assert b.extract_dividends(str(src)) == sent
        assert len(divs.read_text().splitlines()) == 1 + sent
    else:
        with pytest.raises(b.Refused):
            b.extract_dividends(str(src))


def test_the_price_file_sent_as_dividends_is_refused(tmp_path, monkeypatch):
    """By its sheet ("Price"), and -- under another name -- by its shape: a
    figure on most dates, where a dividend file has a few a year."""
    from openpyxl import Workbook
    monkeypatch.setattr(b, "DIVIDENDS", str(tmp_path / "dividends-hnav.csv"))
    cols = [dt.date(2026, 1, 1) + dt.timedelta(days=k) for k in range(40)]
    for title in ("Price", "Sheet1"):
        wb = Workbook()
        ws = wb.active
        ws.title = title
        ws.append([None, None] + [_serial(d) for d in cols])
        for i in range(5):
            ws.append([f"Co {i}", f"INE{i:03d}A01011"] + [100.0 + k for k in range(40)])
        src = tmp_path / f"{title}.xlsx"
        wb.save(src)
        with pytest.raises(b.Refused, match="price file"):
            b.extract_dividends(str(src))
    assert not (tmp_path / "dividends-hnav.csv").exists()


def test_a_one_date_file_takes_its_date_row_not_a_dated_title(tmp_path, monkeypatch):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Dividend"
    ws.append(["Holiday NAV Dividend as on", None, _serial(dt.date(2026, 10, 22))])
    ws.append([None, None, _serial(dt.date(2026, 10, 16))])
    ws.append(["HCL Technologies Ltd", "INE860A01027", 12.0])
    src = tmp_path / "div.xlsx"
    wb.save(src)
    got, span = b.read_dividend_file(str(src))
    assert got == {"INE860A01027": ("HCL Technologies Ltd", {dt.date(2026, 10, 16): 12.0})}
    assert span == (dt.date(2026, 10, 16), dt.date(2026, 10, 16))


def test_amfis_expense_ratio_only_for_a_fund_the_expense_file_lacks(tmp_path):
    p = tmp_path / "expense-ratio-amfi.csv"
    p.write_text("scheme_isin,scheme,month,expense_ratio_pct,amfi_name\n"
                 "INFA,Fund A,202310,1.9,A\n"                     # the expense file has it by ISIN
                 "INFN,Fund N,202310,1.8,N\n"                     # ...by name, under another ISIN
                 "INFC,Fund C,202309,2.17,C\n"
                 "INFC,Fund C,202310,2.15,C\n")
    got = b.expense_from_amfi({"INFA": {(2023, 9): 1.7}}, {"Fund N": {(2023, 9): 1.6}}, str(p))
    assert got == {"INFC": {(2023, 9): 2.17, (2023, 10): 2.15}}


def test_the_managers_flows_are_taken_where_they_are_the_flows_files_series():
    """His column is used where, on the days both have a flow, it is the flows
    file's figure (to 2 decimals); his blank days come with it. Not where it is
    another series, nor where it is in other units; and where the flows file
    has nothing it is the only source."""
    ds = days(dt.date(2024, 9, 2), END)
    run = [d for d in ds if d > D0]
    flow = {d: (i % 7 - 3) * 1.2345 for i, d in enumerate(run[:200])}
    series = {"F": {d: h.Day(nav=10.0, flow=flow.get(d)) for d in ds}}
    bk = toy_book({}, series=series)
    bk.portfolios[("Nov'24", "F")] = [dict(mv="1000")]
    bk.flow_days["F"] = {d for d in ds if flow.get(d) is not None}
    copy = {d: round(v, 2) for d, v in flow.items() if v}
    for d in list(copy)[:10]:                      # his blanks
        del copy[d]

    def take(col):
        bk.manager_flows = {("name", "Fund F"): col}
        return b.manager_flows_of(bk, "Fund F", "F")

    assert take(copy) == (copy, None)
    col, why = take({d: v + 5.0 for d, v in copy.items()})
    assert col is None and "another series" in why
    col, why = take(copy | {run[50]: 11_644_010_336.53})          # rupees in a crore column
    assert col is None and "other units" in why
    bk.manager_flows = {}
    assert b.manager_flows_of(bk, "Fund F", "F")[0] is None
    series["F"] = {d: h.Day(nav=10.0) for d in ds}
    bk.flow_days["F"] = set()
    col, why = take(copy)
    assert col is copy and "only source" in why


def test_the_choice_of_flows_source_is_made_on_the_days_to_end():
    """A run taken past END keeps the source the days to END chose: a December
    and January of disagreeing figures (or one in other units) must not
    switch the source of every flow since day 0, figures already checked
    against the manager."""
    ds = days(dt.date(2024, 9, 2), dt.date(2027, 2, 26))
    run = [d for d in ds if D0 < d <= END]
    later = [d for d in ds if d > END]
    flow = {d: (i % 7 - 3) * 1.2345 for i, d in enumerate(run[:200])}
    flow |= {d: 2.0 for d in later[:40]}
    series = {"F": {d: h.Day(nav=10.0, flow=flow.get(d)) for d in ds}}
    bk = toy_book({}, series=series)
    bk.portfolios[("Nov'24", "F")] = [dict(mv="1000")]
    bk.flow_days["F"] = {d for d in ds if flow.get(d) is not None}
    col = {d: round(v, 2) for d, v in flow.items() if v and d <= END}
    col |= {d: 9.0 for d in later[:40]}                         # after END: another series entirely
    col[later[45]] = 11_644_010_336.53                           # and a figure in rupees
    bk.manager_flows = {("name", "Fund F"): col}
    assert b.manager_flows_of(bk, "Fund F", "F", end=dt.date(2027, 2, 26)) == (col, None)
