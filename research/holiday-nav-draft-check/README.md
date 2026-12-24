# Holiday NAV on a draft workbook's Price sheet

Checks a draft holiday NAV workbook (HDFC Flexi Cap, WhiteOak Flexi Cap, Nov-2023 to Nov-2026)
with the engine in `research/pipeline`, on the draft's own prices after their blanks are filled.

1. Save the draft `.xlsb` as `.xlsx` in Excel.
2. `python -I nse_actions.py fetch <dir>` then `python -I nse_actions.py build <dir> ../datadump/holiday-nav/batch/nse-price-actions.csv`.
   This step is only needed to extend the list, which covers Jan-2023 to Dec-2026.
3. `python -I fill_prices.py <draft.xlsx> <filled.xlsx>` fills each blank with the last close for up to a month.
   It never fills across a bonus, split, consolidation, capital reduction, demerger or merger, and it also writes `<filled>.csv.gz`.
4. `python -I extract_draft.py <draft.xlsx> <saved.pkl>` reads the draft's NAVs, flows, expense ratios, dividends and saved results.
5. `python -P run_filled.py <saved.pkl> <filled.csv.gz> <results.pkl>`, then `python -I write_results.py <results.pkl> <out.xlsx>`.

Mergers and demergers come only from `batch/merger-demerger.csv` (`merger demerger final.xlsx`).

Result on 24-Dec-2026: HDFC is within 0.005% of its workbook in every period, and WhiteOak is within 0.22% of the draft.
