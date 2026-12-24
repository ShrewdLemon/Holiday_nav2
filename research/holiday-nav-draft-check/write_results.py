"""python -I write_results.py <results.pkl> <out.xlsx>: the Summary-layout Excel, one sheet per fund."""
import sys, os, pickle, datetime as dt
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "pipeline"))
import holiday_nav_batch as b
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

data = pickle.load(open(sys.argv[1], "rb"))
out_path = sys.argv[2]
order = [p.key for p in b.PERIODS]
funds = {}
for o in data:
    funds.setdefault(o["isin"], []).append(o)

SHEET = {"INF179K01608": "HDFC Flexi Cap", "INF03VN01506": "WhiteOak Flexi Cap"}
DATE, NAV, PCT = "dd-mmm-yyyy", "0.0000", "0.00%"
bold = Font(bold=True)
wb = Workbook(); wb.remove(wb.active)
for isin in ["INF179K01608", "INF03VN01506"]:
    items = sorted(funds[isin], key=lambda o: order.index(o["key"]))
    fund = items[0]["name"]
    periods = [(o["key"], o["res"][1], o["res"][2], o["cut"]) for o in items if o["res"] is not None]
    grid = b.summary_grid(fund, periods)
    ws = wb.create_sheet(SHEET[isin])
    n = len(periods)
    Y0 = 6 + n
    year_rows = set(); r = Y0 + 2
    while grid.get(r, {}).get(1) != b.YEARS_NOTE:
        year_rows.add(r); r += 1
    T0 = r + 3
    for rr in sorted(grid):
        for c, v in grid[rr].items():
            if isinstance(v, dt.datetime): v = v.date()
            cell = ws.cell(row=rr, column=c, value=v)
            if isinstance(v, dt.date):
                cell.number_format = DATE
            elif isinstance(v, float):
                if 5 <= rr < 5 + n:
                    cell.number_format = NAV if c in (4, 5, 6) else PCT
                elif rr in year_rows:
                    cell.number_format = PCT
                elif rr >= T0 + 2:
                    off = (c - 1) % 6
                    cell.number_format = NAV if off in (2, 3) else PCT
    ws["A1"].font = Font(bold=True, size=12)
    for c in range(1, 11): ws.cell(row=4, column=c).font = bold
    ws.cell(row=Y0, column=1).font = bold
    for c in range(1, 9): ws.cell(row=Y0 + 1, column=c).font = bold
    for k in range(n):
        ws.cell(row=T0, column=1 + 6 * k).font = bold
        for off in range(5): ws.cell(row=T0 + 1, column=1 + 6 * k + off).font = bold
    for c in range(1, 6 * n):
        ws.column_dimensions[get_column_letter(c)].width = 13
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["J"].width = 13
    ws.freeze_panes = None
wb.save(out_path)
print(out_path)
