"""Holiday NAV as a working Excel model: every number after day 0 is a formula.

holiday_nav.py is the engine; this writes the same calculation out as a
workbook an analyst can audit cell by cell and change -- the cash rate, a
flow, a price -- and watch the answer move. It replaces the manager's
146 MB workbook for this purpose, and differs from it in three ways that
matter:

  * ONE ROW PER DAY on every sheet, holdings across the columns. The manager's
    Working sheet put each day in its own 20-column block chained to the one
    before (16,370 columns for 818 days), which is why it was 146 MB and why
    a lookup that failed on day 1 (#N/A, the fund's ISIN in the stock column)
    took every later block down with it unnoticed.
  * The share purchase is written so the price cancels: buying invest x
    weight / price shares, where weight = shares x price / fund value, is
    INT(invest x shares / fund value). Fewer references per cell, and the same
    answer as the engine's floor(invest * w * CR / px) -- INT floors toward
    minus infinity in Excel and LibreOffice alike, so outflows sell whole
    shares the same way.
  * Inputs (blue) are only what the data sources give: prices carried
    forward to each trading day, flows, NAVs, dividends per share per month,
    expense ratios, the day-0 rules. Everything else is black (a formula) or
    green (a link to another sheet).

It is built with the engine's CORRECTED rules (Assumptions() defaults:
calendar-day fees and cash interest, compounding cash, dividends on each
month's last trading day, leftovers kept, units sized off the holdings), and
build() checks its own result against the engine after LibreOffice has
recalculated it -- the workbook and the engine are one calculation written
twice, and the check is what keeps them so.

One rule it does not have: since Oct-2026 the engine leaves out a share with
no close for more than a month and spreads its value over the rest
(holiday_nav.Assumptions.stale); this workbook carries its last close however
old, as the engine did before. The batch and the tile write
holiday_nav_working_xlsx.py's workbook, which has the rule; this one is not
used by either.

Run:  python pipeline/holiday_nav_xlsx.py [--fund ...] [--day0 ...] [--out ...]
"""
import argparse
import datetime as dt
import os
import sys

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import holiday_nav as h                                       # noqa: E402

FONT = "Arial"
BLUE, GREEN, BLACK, GREY = "0000FF", "008000", "000000", "666666"
HEAD_FILL = PatternFill("solid", fgColor="DDE4EE")
KEY_FILL = PatternFill("solid", fgColor="FFFF00")
DAY0_FILL = PatternFill("solid", fgColor="F2F2F2")
THIN = Border(bottom=Side(style="thin", color="999999"))

F_DATE = "dd-mmm-yyyy"
F_NAV = "#,##0.0000"
F_CR = "#,##0.00;(#,##0.00);-"
F_SH = "#,##0;(#,##0);-"
F_PX = "#,##0.00"
F_PCT = "0.00%"
F_RET = "+0.00%;-0.00%;0.00%"
F_FACTOR = "0.000000000"

FIRST = 5                   # the day-0 row on every per-day sheet


def font(color=BLACK, bold=False, italic=False, size=10):
    return Font(name=FONT, color=color, bold=bold, italic=italic, size=size)


def put(ws, ref, value, fmt=None, color=BLACK, bold=False, fill=None, italic=False):
    c = ws[ref]
    c.value = value
    c.font = font(color, bold, italic)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def header(ws, row, labels, start=1, widths=None):
    for i, text in enumerate(labels):
        c = ws.cell(row=row, column=start + i, value=text)
        c.font = font(bold=True)
        c.fill = HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.border = THIN
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[L(start + i)].width = w


def title(ws, text, sub=None):
    ws["A1"].value = text
    ws["A1"].font = font(bold=True, size=13)
    if sub:
        ws["A2"].value = sub
        ws["A2"].font = font(GREY, italic=True)


# --------------------------------------------------------------------------

def gather(fund, day0):
    """Everything the workbook writes as an input, from the engine's loaders."""
    inp, ref = h.load_inputs(fund, day0)
    days = sorted(d for d, x in inp.series.items() if d > day0 and x.nav is not None)
    notes = []
    flows = h._flows(inp.series, notes)

    # the securities that get a column: lines with an ISIN that has prices
    secs = []
    for ln in inp.lines:
        if ln.isin and ln.isin in inp.prices and ln.isin not in [s.isin for s in secs]:
            secs.append(ln)

    def day0_price(isin):
        # exactly the engine's rule: last close within the look-back, else the
        # first close after day 0
        p, when = inp.prices.asof(isin, day0)
        if p is not None and (day0 - when).days <= h.LOOKBACK_DAYS:
            return p
        return inp.prices.first_after(isin, day0)[0]

    def price(isin, d):
        p, _ = inp.prices.asof(isin, d)
        return p if p is not None else inp.prices.first_after(isin, d)[0]

    prices = [[day0_price(s.isin) for s in secs]] + [[price(s.isin, d) for s in secs] for d in days]
    months = sorted({(d.year, d.month) for d in days})
    divs = [[inp.dividends.get(s.isin, {}).get(m, 0.0) for s in secs] for m in months]
    er = [(m, inp.expense_ratio.get(m, h._expense_ratio(inp.expense_ratio, dt.date(*m, 1), set())))
          for m in months]
    return inp, ref, days, flows, secs, prices, months, divs, er


def build(fund, day0, out):
    inp, ref, days, flows, secs, prices, months, divs, er = gather(fund, day0)
    n = len(days)
    LAST = FIRST + n                                  # last per-day row
    S0, S1 = "B", L(1 + len(secs))                    # security columns B..
    wb = Workbook()

    # ---------------- Inputs ----------------
    wi = wb.active
    wi.title = "Inputs"
    title(wi, "Inputs", "Change a yellow cell and the whole workbook recalculates.")
    rows = [
        ("Fund", fund, None, BLUE, None),
        ("Day 0 (date of the frozen portfolio)", day0, F_DATE, BLUE, None),
        ("Interest earned on cash, a year", 0.04, F_PCT, BLUE, KEY_FILL),
        ("Rupees in one crore", 10_000_000, "#,##0", BLUE, None),
    ]
    for i, (k, v, fmt, col, fill) in enumerate(rows, start=4):
        put(wi, f"A{i}", k)
        put(wi, f"B{i}", v, fmt, col, fill=fill)
    wi["B6"].comment = Comment("The rate cash is assumed to earn, the same as the "
                               "manager's working (4%). Compounded every calendar day.", "ARWL")
    wi.column_dimensions["A"].width = 38
    wi.column_dimensions["B"].width = 30
    CASH_RATE, CRORE = "Inputs!$B$6", "Inputs!$B$7"

    # ---------------- Day 0 Rules ----------------
    wr = wb.create_sheet("Day 0 Rules")
    title(wr, "Day 0 rules: what happens to each kind of holding",
          "From 'Day 0 Adjustements for Holiday NAV 1.xlsx'.")
    header(wr, 4, ["Kind of holding", "Treatment", "Only if it has no price?"],
           widths=[44, 12, 22])
    for i, (name, rule) in enumerate(sorted(inp.rules.items()), start=5):
        put(wr, f"A{i}", name, color=BLUE)
        put(wr, f"B{i}", rule.treatment, color=BLUE)
        put(wr, f"C{i}", "Yes" if rule.only_if_unpriced else "No", color=BLUE)
    rules_last = 4 + len(inp.rules)
    put(wr, f"A{rules_last + 2}", "keep = hold it at its price · cash = treat it as cash · "
        "rebase = leave it out and spread its value over the rest.", color=GREY, italic=True)
    RULES = f"'Day 0 Rules'!$A$5:$C${rules_last}"

    # ---------------- Prices ----------------
    wp = wb.create_sheet("Prices")
    title(wp, "Closing prices (Rs per share)",
          "Morningstar daily closes; a day with no trade carries the last close.")
    # ---------------- Shares ----------------
    wsh = wb.create_sheet("Shares")
    title(wsh, "Shares held at each day's close",
          "Day 0 from the holdings; then yesterday's shares plus what the day's money bought.")
    # ---------------- Dividends ----------------
    wd = wb.create_sheet("Dividends")
    title(wd, "Dividend per share (Rs), by month",
          "Paid in on the month's last trading day, on the shares held the day before.")
    for ws_ in (wp, wsh, wd):
        put(ws_, "A3", "ISIN", bold=True)
        put(ws_, "A2", "Holding", bold=True)
        ws_.column_dimensions["A"].width = 13
    for j, s in enumerate(secs):
        col = L(2 + j)
        for ws_ in (wp, wsh, wd):
            put(ws_, f"{col}2", s.name, color=BLUE)
            put(ws_, f"{col}3", s.isin, color=BLUE)
            ws_[f"{col}2"].alignment = Alignment(wrap_text=True, vertical="top")
            ws_.column_dimensions[col].width = 13
        for ws_ in (wp, wsh, wd):
            ws_.row_dimensions[2].height = 54
    put(wp, "A4", "Date", bold=True)
    put(wsh, "A4", "Date", bold=True)
    put(wd, "A4", "Month", bold=True)

    # ---------------- Day 0 Holdings ----------------
    w0 = wb.create_sheet("Day 0 Holdings")
    title(w0, f"Day 0: {fund} on {day0:%d-%b-%Y}",
          "Each holding's share count = its market value / its day-0 price, so the "
          "day-0 mix is exactly what the fund reported.")
    header(w0, 4, ["Holding", "ISIN", "Kind of holding", "Shares reported",
                   "Market value reported (Cr)", "Rule", "Only if no price?",
                   "Day-0 price (Rs)", "Treatment", "Kept (Cr)", "Cash (Cr)",
                   "Left out (Cr)", "Kept, after spreading (Cr)", "Opening shares",
                   "Reported vs worked-out shares"],
           widths=[40, 14, 26, 14, 14, 9, 10, 11, 10, 12, 12, 12, 14, 15, 13])
    h0 = 5
    hl = h0 + len(inp.lines) - 1                      # last holding row
    tot, scl = hl + 1, hl + 2                         # totals; spread factor
    for i, ln in enumerate(inp.lines):
        r = h0 + i
        put(w0, f"A{r}", ln.name, color=BLUE)
        put(w0, f"B{r}", ln.isin or "", color=BLUE)
        put(w0, f"C{r}", ln.asset_type, color=BLUE)
        put(w0, f"D{r}", ln.shares, F_SH, BLUE)
        put(w0, f"E{r}", ln.market_value, F_CR, BLUE)
        put(w0, f"F{r}", f'=IFERROR(VLOOKUP(C{r},{RULES},2,FALSE),"none")', color=GREEN)
        put(w0, f"G{r}", f'=IFERROR(VLOOKUP(C{r},{RULES},3,FALSE),"No")', color=GREEN)
        put(w0, f"H{r}", f'=IFERROR(INDEX(Prices!${S0}${FIRST}:${S1}${FIRST},'
                         f'MATCH(B{r},Prices!${S0}$3:${S1}$3,0)),"")', F_PX, GREEN)
        put(w0, f"I{r}", f'=IF(F{r}="cash","cash",IF(AND(F{r}="rebase",G{r}="No"),"rebase",'
                         f'IF(ISNUMBER(H{r}),"keep",IF(F{r}="none","cash","rebase"))))')
        put(w0, f"J{r}", f'=IF(I{r}="keep",E{r},0)', F_CR)
        put(w0, f"K{r}", f'=IF(I{r}="cash",E{r},0)', F_CR)
        put(w0, f"L{r}", f'=IF(I{r}="rebase",E{r},0)', F_CR)
        put(w0, f"M{r}", f"=J{r}*$E${scl}", F_CR)
        put(w0, f"N{r}", f'=IF(I{r}="keep",M{r}*{CRORE}/H{r},0)', F_SH)
        put(w0, f"O{r}", f'=IF(AND(I{r}="keep",N(D{r})>0),J{r}*{CRORE}/H{r}/D{r}-1,"")', F_RET)
    put(w0, f"A{tot}", "Total", bold=True)
    for col in "EJKLM":
        put(w0, f"{col}{tot}", f"=SUM({col}{h0}:{col}{hl})", F_CR, bold=True)
    put(w0, f"A{scl}", "Spread factor: everything, over what is kept or cash", bold=True)
    put(w0, f"E{scl}", f"=E{tot}/(J{tot}+K{tot})", F_FACTOR, bold=True)
    put(w0, f"A{scl + 1}", "Opening cash, after spreading (Cr)", bold=True)
    put(w0, f"E{scl + 1}", f"=K{tot}*E{scl}", F_CR, bold=True)
    w0[f"O{h0}"].comment = Comment("Far from 0% means the share count in the holdings and "
                                   "the price series are on different footings (a split, "
                                   "bonus or demerger). The opening shares follow market "
                                   "value, so the day-0 mix is still right.", "ARWL")
    w0.freeze_panes = "B5"
    OPEN_CASH = f"'Day 0 Holdings'!$E${scl + 1}"

    # ---------------- Prices / Shares / Dividends values and formulas -------
    all_days = [day0] + days
    for k, d in enumerate(all_days):
        r = FIRST + k
        put(wp, f"A{r}", d, F_DATE, BLUE)
        put(wsh, f"A{r}", f"=Prices!A{r}", F_DATE, GREEN)
        for j, s in enumerate(secs):
            col = L(2 + j)
            put(wp, f"{col}{r}", prices[k][j], F_PX, BLUE)
            if k == 0:
                put(wsh, f"{col}{r}", f"=SUMIF('Day 0 Holdings'!$B${h0}:$B${hl},{col}$3,"
                                      f"'Day 0 Holdings'!$N${h0}:$N${hl})", F_SH, GREEN, fill=DAY0_FILL)
            else:
                put(wsh, f"{col}{r}", f"={col}{r - 1}+INT(Daily!$I{r}*{col}{r - 1}/Daily!$M{r})", F_SH)
    for k, m in enumerate(months):
        r = FIRST + k
        put(wd, f"A{r}", m[0] * 100 + m[1], "0", BLUE)
        for j in range(len(secs)):
            put(wd, f"{L(2 + j)}{r}", divs[k][j], "#,##0.00;-#,##0.00;-", BLUE)
    DLAST = FIRST + len(months) - 1
    for ws_ in (wp, wsh, wd):
        ws_.freeze_panes = "B5"

    # ---------------- Expense Ratio ----------------
    we = wb.create_sheet("Expense Ratio")
    title(we, "Expense ratio, a year", "The fund's monthly expense ratio (TER).")
    header(we, 4, ["Month (yyyymm)", "Expense ratio"], widths=[16, 14])
    for k, (m, v) in enumerate(er):
        put(we, f"A{FIRST + k}", m[0] * 100 + m[1], "0", BLUE)
        put(we, f"B{FIRST + k}", v / 100, F_PCT, BLUE)
    ELAST = FIRST + len(er) - 1

    # ---------------- Daily ----------------
    wdl = wb.create_sheet("Daily", 1)
    title(wdl, "Daily working",
          "One row per trading day. Row 5 is day 0. Blue = data, green = from another sheet, "
          "black = worked out here.")
    cols = [
        ("Date", 12), ("Actual NAV (Rs)", 11), ("Money in / out of the fund (Cr)", 12),
        ("Days since last row", 8), ("Expense ratio, a year", 9), ("Fee for these days (Cr)", 10),
        ("Dividend day? (1 = yes)", 9), ("Dividends paid in (Cr)", 10),
        ("Money to invest (Cr)", 11), ("Cash growth for these days", 12),
        ("Shares, worth before buying (Cr)", 13), ("Cash before (Cr)", 11),
        ("Fund value before (Cr)", 13), ("Shares, worth after buying (Cr)", 13),
        ("Cash after (Cr)", 11), ("Fund value after (Cr)", 13), ("Holiday NAV (Rs)", 11),
        ("Units (crore)", 11), ("Actual NAV, growth since day 0", 11),
        ("Holiday NAV, growth since day 0", 11), ("Manager's edge (actual - holiday)", 11),
        ("IT team's holiday NAV (Rs)", 11), ("Ours - IT's", 10)]
    header(wdl, 4, [c for c, _ in cols], widths=[w for _, w in cols])
    wdl.row_dimensions[4].height = 66
    ER_RANGE = f"'Expense Ratio'!$A${FIRST}:$B${ELAST}"
    for k, d in enumerate(all_days):
        r = FIRST + k
        p = r - 1
        put(wdl, f"A{r}", f"=Prices!A{r}", F_DATE, GREEN)
        put(wdl, f"B{r}", inp.series[d].nav, F_NAV, BLUE)
        if k == 0:
            fill = DAY0_FILL
            put(wdl, f"C{r}", 0, F_CR, BLUE, fill=fill)
            for col in "DEFGHIJKLM":
                wdl[f"{col}{r}"].fill = fill
            put(wdl, f"N{r}", f"=SUMPRODUCT(Shares!${S0}{r}:${S1}{r},Prices!${S0}{r}:${S1}{r})/{CRORE}",
                F_CR, GREEN, fill=fill)
            put(wdl, f"O{r}", f"={OPEN_CASH}", F_CR, GREEN, fill=fill)
            put(wdl, f"P{r}", f"=N{r}+O{r}", F_CR, fill=fill)
            put(wdl, f"R{r}", f"=P{r}/B{r}", F_NAV, fill=fill)
            put(wdl, f"Q{r}", f"=P{r}/R{r}", F_NAV, fill=fill)
            put(wdl, f"S{r}", 0, F_RET, fill=fill)
            put(wdl, f"T{r}", 0, F_RET, fill=fill)
            put(wdl, f"U{r}", "=S5-T5", F_RET, fill=fill)
            continue
        put(wdl, f"C{r}", flows.get(d, 0.0), F_CR, BLUE)
        put(wdl, f"D{r}", f"=A{r}-A{p}", "0")
        put(wdl, f"E{r}", f"=VLOOKUP(YEAR(A{r})*100+MONTH(A{r}),{ER_RANGE},2,FALSE)", F_PCT, GREEN)
        put(wdl, f"F{r}", f"=E{r}*D{r}/365*P{p}", F_CR)
        put(wdl, f"G{r}", f"=IF(A{r + 1}=\"\",1,IF(MONTH(A{r + 1})<>MONTH(A{r}),1,0))", "0")
        put(wdl, f"H{r}", f"=IF(G{r}=1,SUMPRODUCT(Shares!${S0}{p}:${S1}{p},"
                          f"INDEX(Dividends!${S0}${FIRST}:${S1}${DLAST},"
                          f"MATCH(YEAR(A{r})*100+MONTH(A{r}),Dividends!$A${FIRST}:$A${DLAST},0),0))"
                          f"/{CRORE},0)", F_CR, GREEN)
        put(wdl, f"I{r}", f"=C{r}-F{r}+H{r}", F_CR)
        put(wdl, f"J{r}", f"=(1+{CASH_RATE})^(D{r}/365)", F_FACTOR, GREEN)
        put(wdl, f"K{r}", f"=SUMPRODUCT(Shares!${S0}{p}:${S1}{p},Prices!${S0}{r}:${S1}{r})/{CRORE}",
            F_CR, GREEN)
        put(wdl, f"L{r}", f"=O{p}*J{r}", F_CR)
        put(wdl, f"M{r}", f"=K{r}+L{r}", F_CR)
        put(wdl, f"N{r}", f"=SUMPRODUCT(Shares!${S0}{r}:${S1}{r},Prices!${S0}{r}:${S1}{r})/{CRORE}",
            F_CR, GREEN)
        put(wdl, f"O{r}", f"=L{r}+I{r}-(N{r}-K{r})", F_CR)
        put(wdl, f"P{r}", f"=N{r}+O{r}", F_CR)
        put(wdl, f"Q{r}", f"=(P{r}-C{r})/R{p}", F_NAV, bold=True)
        put(wdl, f"R{r}", f"=R{p}+C{r}/Q{r}", F_NAV)
        put(wdl, f"S{r}", f"=B{r}/$B${FIRST}-1", F_RET)
        put(wdl, f"T{r}", f"=Q{r}/$Q${FIRST}-1", F_RET)
        put(wdl, f"U{r}", f"=S{r}-T{r}", F_RET, bold=True)
        if d in ref:
            put(wdl, f"V{r}", ref[d], F_NAV, BLUE)
            put(wdl, f"W{r}", f"=Q{r}-V{r}", "+#,##0.0000;-#,##0.0000;-")
    wdl.freeze_panes = "B5"
    notes = {
        "C4": "Net money investors put in (+) or took out (-) that day. Worked out from the "
              "fund's daily AUM and NAV: today's AUM less yesterday's AUM grown at today's NAV.",
        "F4": "Charged for every calendar day since the last row, weekends included, on the "
              "fund's value at the last row's close, the way the real fund pays its fee.",
        "G4": "1 on each month's last trading day: the month's dividends are paid in then.",
        "I4": "Money in, less the fee, plus dividends. Split over the holdings in today's "
              "mix; whole shares only, and the rupees left over go to cash.",
        "Q4": "(Fund value after - money in) / yesterday's units. Money in is taken back out "
              "so it cannot move the NAV; only prices, the fee and dividends do.",
        "R4": "New money gets units at today's holiday NAV; money out cancels them.",
        "U4": "Above 0: the manager's trades since day 0 did better than leaving the fund "
              "alone. Below 0: doing nothing would have done better.",
        "V4": "The IT team's own run, for comparison. It charges the fee per trading day, "
              "does not compound cash and pays dividends only on the 28th, so it drifts away.",
    }
    for ref_, text in notes.items():
        wdl[ref_].comment = Comment(text, "ARWL", width=320, height=120)

    # ---------------- Summary ----------------
    wsum = wb.create_sheet("Summary", 0)
    title(wsum, f"Holiday NAV: {fund}",
          "What the fund would have returned if its day-0 holdings had simply been held.")
    header(wsum, 4, ["Period", "From", "To", "Actual NAV growth", "Holiday NAV growth",
                     "Manager's edge", "What it says"], widths=[26, 13, 13, 13, 13, 13, 46])
    D_A = f"Daily!$A${FIRST}:$A${LAST}"
    periods = [("Whole period", f"=Daily!A{FIRST}", f"=Daily!A{LAST}", False),
               ("Financial year 2024-25", dt.date(2024, 3, 31), dt.date(2025, 3, 31), False),
               ("Financial year 2025-26, so far", dt.date(2025, 3, 31), f"=Daily!A{LAST}", False),
               ("Your own period (edit the dates)", dt.date(2024, 6, 30), dt.date(2025, 6, 30), True)]
    for i, (label, a, b, custom) in enumerate(periods, start=5):
        put(wsum, f"A{i}", label)
        for col, v in (("B", a), ("C", b)):
            is_formula = isinstance(v, str)
            put(wsum, f"{col}{i}", v, F_DATE, GREEN if is_formula else BLUE,
                fill=KEY_FILL if custom else None)
        for col, src in (("D", "B"), ("E", "Q")):
            rng = f"Daily!${src}${FIRST}:${src}${LAST}"
            put(wsum, f"{col}{i}", f"=INDEX({rng},MATCH(C{i},{D_A},1))/"
                                   f"INDEX({rng},MATCH(B{i},{D_A},1))-1", F_RET, GREEN)
        put(wsum, f"F{i}", f"=D{i}-E{i}", F_RET, bold=True)
        put(wsum, f"G{i}", f'=IF(F{i}>0,"The manager\'s trades added value",'
                           f'"Leaving the fund alone would have done better")')
    put(wsum, "A10", "Each period runs from the last trading day on or before 'From' to the "
        "last on or before 'To'. Edge = actual growth - holiday growth.", color=GREY, italic=True)

    header(wsum, 12, ["Over the whole period", "", "", "Cr"])
    totals = [("Money in, net of money out", f"=SUM(Daily!C{FIRST + 1}:C{LAST})"),
              ("Fees charged", f"=SUM(Daily!F{FIRST + 1}:F{LAST})"),
              ("Dividends paid in", f"=SUM(Daily!H{FIRST + 1}:H{LAST})"),
              ("Holiday fund at the start", f"=Daily!P{FIRST}"),
              ("Holiday fund at the end", f"=Daily!P{LAST}")]
    for i, (label, f) in enumerate(totals, start=13):
        put(wsum, f"A{i}", label)
        put(wsum, f"D{i}", f, F_CR, GREEN)

    header(wsum, 19, ["Checks (each should be 0)", "", "", "Value"])
    checks = [("Day-0 fund value vs the holdings' total (Cr)",
               f"=ROUND(Daily!P{FIRST}-'Day 0 Holdings'!E{tot},6)"),
              ("Holiday NAV vs actual NAV on day 0 (Rs)",
               f"=ROUND(Daily!Q{FIRST}-Daily!B{FIRST},6)"),
              ("Money kept track of every day: after - before - invested (Cr, all days)",
               f"=ROUND(SUMPRODUCT(ABS(Daily!P{FIRST + 1}:P{LAST}-Daily!M{FIRST + 1}:M{LAST}"
               f"-Daily!I{FIRST + 1}:I{LAST})),6)")]
    for i, (label, f) in enumerate(checks, start=20):
        put(wsum, f"A{i}", label)
        put(wsum, f"D{i}", f, "0.000000;-0.000000;0")

    put(wsum, "A24", "How to read it", bold=True)
    lines = [
        "The holiday fund keeps the day-0 holdings and only ever buys or sells more of the same "
        "mix, as investors put money in or take it out.",
        "It pays the fund's fee every day, earns 4% a year on cash, and puts dividends back in "
        "at each month's end.",
        "The actual NAV has the manager's trades in it, so the gap between the two is what those "
        "trades were worth.",
        "Prices are adjusted for splits, bonuses and demergers; the shares on day 0 are set from "
        "market value so that does not change the starting mix.",
    ]
    for i, t in enumerate(lines, start=25):
        put(wsum, f"A{i}", t)

    ch = LineChart()
    ch.title = "Actual NAV vs holiday NAV"
    ch.height, ch.width = 9, 22
    ch.y_axis.title = "Rs"
    # start the axis just under the lowest NAV: from 0 the two lines sit on top
    # of each other and the gap the chart exists to show disappears
    navs = [inp.series[d].nav for d in all_days]
    ch.y_axis.scaling.min = int(min(navs) * 0.9 // 100 * 100)
    ch.x_axis.delete = False                 # newer Excel hides openpyxl's axes otherwise
    ch.y_axis.delete = False
    ch.y_axis.number_format = "#,##0"
    ch.x_axis.number_format = "mmm-yy"
    ch.x_axis.majorTimeUnit = "months"
    ch.add_data(Reference(wdl, min_col=2, min_row=4, max_row=LAST), titles_from_data=True)
    ch.add_data(Reference(wdl, min_col=17, min_row=4, max_row=LAST), titles_from_data=True)
    ch.set_categories(Reference(wdl, min_col=1, min_row=FIRST, max_row=LAST))
    wsum.add_chart(ch, "A30")

    # ---------------- Read Me ----------------
    wm = wb.create_sheet("Read Me", 1)
    title(wm, "Read me")
    readme = [
        ("What this is", "The fund's actual NAV next to the NAV it would have had if nothing "
                         "had been traded after day 0."),
        ("Sheets", "Summary: the answer. Daily: the working, one row a day. Shares: shares held "
                   "each day. Day 0 Holdings: the starting point. The rest are inputs."),
        ("Colours", "Blue = data from a source. Black = worked out on that sheet. Green = taken "
                    "from another sheet. Yellow = a setting you can change."),
        ("Each day", "1. Fee = expense ratio x days / 365 x yesterday's fund value.  2. Money to "
                     "invest = money in - fee + dividends.  3. Each holding gets its share of "
                     "that money and buys whole shares; the rupees left over go to cash.  "
                     "4. Holiday NAV = (fund value - money in) / yesterday's units.  5. New units "
                     "= money in / holiday NAV."),
        ("Day 0", "The fund's own holdings on day 0. Cash, bonds and money-market lines count "
                  "as cash. Lines with no price are left out and their value spread over the "
                  "rest (see Day 0 Rules)."),
        ("Settings", "Cash earns 4% a year (Inputs). Fees and interest run every calendar day."),
        ("Not the IT team's numbers", "The IT run charged the fee only on trading days, did not "
                                     "compound cash, and paid dividends on the 28th, so July "
                                     "2024 and June 2025 were never paid in. Daily column V "
                                     "shows its NAV for comparison."),
        ("Sources", "Holdings: portfolio hn.xlsx. Prices and dividends: Morningstar. Flows and "
                    "NAV: the fund's daily AUM and NAV. Expense ratio: Expense Ratio 1.xlsx. "
                    "Built by research/pipeline/holiday_nav_xlsx.py."),
    ]
    for i, (k, v) in enumerate(readme, start=3):
        put(wm, f"A{i}", k, bold=True)
        c = put(wm, f"B{i}", v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        wm[f"A{i}"].alignment = Alignment(vertical="top")
        wm.row_dimensions[i].height = 15 * max(1, len(v) // 95 + 1)
    wm.column_dimensions["A"].width = 24
    wm.column_dimensions["B"].width = 110

    order = ["Summary", "Read Me", "Daily", "Day 0 Holdings", "Shares", "Prices",
             "Dividends", "Expense Ratio", "Day 0 Rules", "Inputs"]
    wb._sheets = [wb[n_] for n_ in order]
    for ws_ in wb.worksheets:
        ws_.sheet_view.showGridLines = ws_.title not in ("Summary", "Read Me")
    wb.active = 0
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    wb.save(out)
    return inp, LAST


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--fund", default="HDFC Flexi Cap Fund(G)")
    ap.add_argument("--day0", default="2024-03-31")
    ap.add_argument("--out", default=None)
    a = ap.parse_args(argv)
    day0 = dt.date.fromisoformat(a.day0)
    out = a.out or os.path.join(h.DATA, "results", f"Holiday NAV - {a.fund} - {day0}.xlsx")
    build(a.fund, day0, out)
    print(out)


if __name__ == "__main__":
    main()
