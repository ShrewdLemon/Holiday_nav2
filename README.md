# Holiday NAV 2

The holiday NAV method and its data, copied from `ShrewdLemon/arwl-workstation` on 24-Dec-2026, plus the HDFC Flexi Cap and WhiteOak Flexi Cap results.

- `METHOD.md`: how the holiday NAV is worked out.
- `research/pipeline/`: the engine. Run it with `python -P` from this folder.
- `research/datadump/holiday-nav/`: its inputs: portfolios, prices, NAVs, flows, expense ratios, dividends, the merger list (`batch/merger-demerger.csv`) and NSE corporate actions (`batch/nse-price-actions.csv`).
- `research/holiday-nav-draft-check/`: fills a draft workbook's Price sheet without carrying a price across a corporate action, then runs both funds on it. See its README.
- `research/tests/`: tests for the engine (`python -m pytest research/tests`).
- `inputs/`:
  - The latest WhiteOak draft's Price, Dividend, Expense Ratio, merger demerger, Portfolio and Flows sheets, as values, in `WOC new draft (Nov end)/`.
  - `merger demerger final.xlsx`, the merger list.
  - The draft's sheets are loaded into the engine's inputs by `research/holiday-nav-draft-check/load_inputs.py`, which says what each one replaces. Most overseas prices still end on 1-Oct-2026.
- `outputs/`:
  - The filled Price sheets from the old and new WhiteOak drafts.
  - The results Excel on each of them.

Mergers and demergers come only from the merger list. This includes Tata Motors DVR → Tata Motors (0.7, 13-Aug-2024) Bharti Airtel partly paid → Bharti Airtel (1:1, 6-Feb-2026) and Sobha partly paid → Sobha (1:1, 6-Dec-2024; the draft's sheet says 1-Oct-2024, before the share stopped trading).

The draft workbooks themselves (.xlsb, 110 MB and 137 MB) are not included because they are over GitHub's 100 MB file limit.
