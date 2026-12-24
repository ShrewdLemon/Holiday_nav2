# Holiday NAV — the manager's method

The method the engine (`research/pipeline/holiday_nav*.py`) follows. It is the
manager's own method, as built in the manager's workbook and in the
"(manager's method)" workbooks in `research/datadump/holiday-nav/`.

A holiday NAV is what a fund's NAV would have been if it had simply kept the
shares it held on day 0. If the holiday NAV grew **more** than the actual NAV,
the manager's decisions did not work out for that period. If it grew **less**,
they added to performance.

## Data

1. **Portfolio on each day 0**: holdings, number of shares and market value.
2. **Net flows**: the fund's daily flows.
3. **Daily closing prices**: NSE closes from the price file. A stock whose NSE
   rows have long gaps uses its BSE closes instead.
4. **Dividends**: from the dividend file, per share, in the price file's shares.
5. **Expense ratio**: the fund's monthly expense ratio.
6. **Actual NAV**: to compare against.

## Assumptions

1. **Cash earns 4% a year**, compounded every calendar day.
   Each day, cash = (yesterday's cash + today's new cash + today's leftover)
   × the day's growth.
2. **The expense ratio is charged every calendar day**, weekends included, on
   the fund's value at the previous close.
3. **Dividends are paid in on their ex-date** and put back into the same mix.
   A day the market was shut is not run, even if the fund published a NAV. Its
   flow, and any dividend that goes ex that day, are dropped.
4. **New money is split in yesterday's closing mix** (each holding's share of
   the fund at yesterday's close). It buys whole shares at today's price, and
   the rupees left over go to cash.
5. **Day-0 rules**: cash-like lines count as cash. A line with no price is left
   out, and its value is spread over the rest (see the table below).
6. **Corporate actions**: see [Corporate actions](#corporate-actions).

## Day by day

1. **Day 0**: net assets = the holdings' market value.
   Units = net assets / NAV on day 0.
2. **Expense** = annual expense ratio × calendar days / 365 × yesterday's net
   assets.
3. **Dividends** = dividend per share × shares held, on the ex-date.
4. **Net flow after expense and dividends** = net flow − expense + dividends.
5. **Holding % before today's flow** = the holding % at yesterday's close.
6. **New money in each share** = holding % × net flow after expense and
   dividends.
7. **Shares bought** = new money / price, rounded down to whole shares.
   What is left over goes to cash.
8. **Net assets** = the sum of every holding's market value, cash included.
9. **Growth factor** = (net assets − net flow) / yesterday's net assets.
10. **Holiday NAV** = yesterday's holiday NAV × growth factor.
11. **New units** = net flow after expense and dividends / holiday NAV.
    Total units = yesterday's units + new units.
12. Repeat for every working day. Each period starts again from its own day-0
    portfolio.

## Day-0 rules

What happens to each kind of holding on day 0. Source:
`research/datadump/holiday-nav/Day 0 Adjustements for Holiday NAV 1.xlsx`.

| Kind of holding | Treatment | Only if it has no price? |
| --- | --- | --- |
| ADRs & GDRs | rebase | Yes |
| Alternative Investment Fund | rebase | No |
| Cash & Cash Equivalents and Net Assets | cash | No |
| Certificate of Deposit | cash | No |
| Commercial Paper | cash | No |
| Corporate Debt | cash | No |
| Deposits | cash | No |
| Derivatives-Call Options | rebase | No |
| Derivatives-Futures | rebase | No |
| Derivatives-Options (Others) | cash | No |
| Derivatives-Put Options | cash | No |
| Domestic Equities | keep | No |
| Domestic Mutual Funds Units (liquid) | cash | No |
| Domestic Mutual Funds Units (other than liquid) | rebase | No |
| Floating Rate Instruments | cash | No |
| Government Securities | cash | No |
| Overseas Equities | keep | No |
| Overseas Mutual Fund Units | rebase | No |
| PTC & Securitized Debt | cash | No |
| Preference Shares | cash | No |
| REITs & InvITs | rebase | Yes |
| Rights | keep | No |
| Treasury Bills | cash | No |
| Warrants | rebase | Yes |

**keep** = hold it at its price. **cash** = count it as cash. **rebase** = leave
it out and spread its value over the rest.

## Corporate actions

- **Prices are exactly the price file's.** So a split or bonus changes nothing.
- **A merger** moves the old company's shares to the new one at the ratio
  announced, on the price file's shares, from the day it took effect. The old
  company is 0 from then on.
- **A demerger** credits the new company on its listing day, at the ratio
  announced.
- **A company with no price yet** counts for nothing.

## The corporate-action inputs

| File in `research/datadump/holiday-nav/` | What | How it is updated |
| --- | --- | --- |
| `batch/merger-demerger.csv` | Every merger and demerger since Dec 2022: old and new ISIN, effective date, shares of old and new, new per old. | Made from `merger demerger final.xlsx`, uploaded on the page's Inputs card, or run locally with `holiday_nav_batch.extract_mergers(<xlsx>)`. The workbook's Ratio column is a formula, so save it in Excel first: a file written by a script that cannot calculate has no stored ratios, and every `new_per_old` comes out blank. |
| `batch/demerger-ex-dates.csv` | Each demerger's NSE ex-date. | Written by the same step. A blank ex-date means "use the sheet's date". |
| `live/nse-ca/<date>.csv` | NSE's daily corporate-action (`bc`) file, as NSE wrote it. | Fetched every night. |
| `nse-corporate-actions-2026-07-21-to-2026-12-21.csv` | The same NSE files for 21 Jul to 21 Dec 2026, one row per action (type, ex-date, record date, symbol, ISIN, earlier ISIN, name, purpose, series). | A one-off desk build, for reference. The engine does not read it. |

**Finding new mergers and demergers.** NSE's corporate-action files miss most
mergers, so NSE circulars are read too. "Suspension of trading … Scheme of
Amalgamation / Arrangement" finds a merger. "Listing of equity shares …
pursuant to the Scheme of Arrangement" finds a demerged company as it lists.
The ratio and the effective date come from the companies' own filings with NSE.
BSE refuses automated requests, so a merger of a company listed only on BSE is
not picked up this way.
