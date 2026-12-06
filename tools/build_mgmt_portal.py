"""Management Portal ko Register (recalc) se dobara banata hai - same sheet names, values."""
import openpyxl, datetime, sys
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

SRC, OUT, ASOF = sys.argv[1], sys.argv[2], sys.argv[3]   # ASOF like 06-Dec-2026
r = openpyxl.load_workbook(SRC, data_only=True)
wb = openpyxl.Workbook(); wb.remove(wb.active)
BLUE = PatternFill('solid', fgColor='0B4F8A'); LIGHT = PatternFill('solid', fgColor='EEF3FA')
thin = Side(style='thin', color='D5DDE8'); BR = Border(left=thin, right=thin, top=thin, bottom=thin)
WH = Font(bold=True, color='FFFFFF', size=13); B = Font(bold=True)

def copy_sheet(src_name, dst_name, hdr_row=2):
    s = r[src_name]; d = wb.create_sheet(dst_name)
    rows = list(s.iter_rows(values_only=True))
    # drop trailing empty rows/cols
    while rows and not any(v not in (None, '') for v in rows[-1]): rows.pop()
    w = max((max([i + 1 for i, v in enumerate(row) if v not in (None, '')] or [0]) for row in rows), default=1)
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row[:w], 1):
            if isinstance(v, str) and v.startswith('Column') and i == 1: v = None
            c = d.cell(i, j, v)
            if isinstance(v, datetime.datetime): c.number_format = 'DD-MM-YYYY'
            elif isinstance(v, float): c.number_format = '#,##0.00'
            elif isinstance(v, int) and abs(v) >= 1000: c.number_format = '#,##0'
            if i >= hdr_row: c.border = BR
    d.cell(1, 1).font = WH
    for j in range(1, w + 1):
        d.cell(1, j).fill = BLUE
        h = d.cell(hdr_row, j); h.font = B; h.fill = LIGHT; h.alignment = Alignment(wrap_text=True, vertical='center')
        d.column_dimensions[get_column_letter(j)].width = 14 if j != 3 else 46
    d.freeze_panes = d.cell(hdr_row + 1, 1)
    for i in range(hdr_row + 1, d.max_row + 1):
        v = d.cell(i, 1).value
        if isinstance(v, str) and any(k in v.upper() for k in ('TOTAL', 'SUBTOTAL', 'KUL')):
            for j in range(1, w + 1): d.cell(i, j).font = B; d.cell(i, j).fill = LIGHT
    return d

# Deshbord (summary from Register Dashboard)
ds = wb.create_sheet('Deshbord'); src = r['Dashboard']
ds['A1'] = 'VANSHIDHAR PETROLEUM - HPCL PANSA'; ds['A1'].font = WH
for j in range(1, 6): ds.cell(1, j).fill = BLUE
ds['A2'] = f'Date : {ASOF}  |  Aug-2026 se {ASOF} tak (Register se)'
ds['A3'] = 'Financial Metric / Indicator'; ds['B3'] = 'Amount Value (INR)'; ds['D3'] = 'Abhi ka haal'; ds['E3'] = 'Rs. / Litre'
for c in ('A3', 'B3', 'D3', 'E3'): ds[c].font = B; ds[c].fill = LIGHT
i = 4
for row in src.iter_rows(min_row=5, max_row=14, values_only=True):
    if row[0]:
        ds.cell(i, 1, row[0]); ds.cell(i, 2, row[1]).number_format = '#,##0'
    if len(row) > 4 and row[3]:
        ds.cell(i, 4, row[3]); ds.cell(i, 5, row[4]).number_format = '#,##0.00'
    i += 1
ds.cell(i + 1, 1, 'Mahina').font = B
heads = [src.cell(17, c).value for c in range(1, 9)]
for j, h in enumerate(heads, 1): c = ds.cell(i + 1, j, h); c.font = B; c.fill = LIGHT
m0 = i + 2; k = m0
for rr in range(18, 24):
    vals = [src.cell(rr, c).value for c in range(1, 9)]
    if vals[0] is None: break
    for j, v in enumerate(vals, 1):
        c = ds.cell(k, j, v)
        if isinstance(v, (int, float)): c.number_format = '#,##0'
    k += 1
for col, wd in zip('ABCDEFGH', (34, 18, 16, 30, 16, 14, 14, 14)): ds.column_dimensions[col].width = wd
last_month = k - 2  # exclude KUL row
ch = BarChart(); ch.title = 'Mahina-wise Bikri aur Kharid'; ch.y_axis.title = 'Rs.'; ch.height = 8; ch.width = 18
ch.add_data(Reference(ds, min_col=2, max_col=3, min_row=m0 - 1, max_row=last_month), titles_from_data=True)
ch.set_categories(Reference(ds, min_col=1, min_row=m0, max_row=last_month)); ds.add_chart(ch, f'A{k + 2}')
ch2 = BarChart(); ch2.title = 'Gross munafa (mahina-wise)'; ch2.height = 8; ch2.width = 18
ch2.add_data(Reference(ds, min_col=4, max_col=4, min_row=m0 - 1, max_row=last_month), titles_from_data=True)
ch2.set_categories(Reference(ds, min_col=1, min_row=m0, max_row=last_month)); ds.add_chart(ch2, f'E{k + 2}')

for name in ['Fuel Stock Ledger', 'Nozzle Sales Logs', 'Oil Purchage', 'SBI CC Bank Ledger', 'Pump Miscellaneous Costs', 'Staff Wages Ledger',
             'Debit Interest Book', 'Owner Personal Book', 'HPCL ', 'Party Credit Accounts', 'Credit Sales', 'Mobil Lubes Log']:
    copy_sheet(name, name)
copy_sheet('Monthly Summery', 'Monthly ')
copy_sheet('Yearly Report', 'Yearly ')
wb.save(OUT); print('saved', OUT, wb.sheetnames)
