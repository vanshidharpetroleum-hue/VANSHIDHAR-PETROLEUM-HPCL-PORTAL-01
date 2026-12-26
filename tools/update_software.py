"""Vanshidhar Petroleum Software (HTML) ka embedded data Register/Daily Sales/Master se update karta hai."""
import json, re, sys, datetime, openpyxl
SW, REG, DS, UPTO = sys.argv[1:5]     # UPTO = '2026-12-07'
s = open(SW).read()
reg = openpyxl.load_workbook(REG, data_only=True); ds = openpyxl.load_workbook(DS, data_only=True)

def conv(v):
    if isinstance(v, datetime.datetime): return v.strftime('%Y-%m-%d')
    if isinstance(v, float): return round(v, 2)
    if isinstance(v, str): return v.strip() if v.strip() else None
    return v

def grab(start_tag):
    i = s.index(start_tag) + len(start_tag); obj, end = json.JSONDecoder().raw_decode(s[i:]); return obj, i, i + end

LG, a, b = grab('window.LEDGERS=')
MAP = {'Roz ki bikri': 'Daily Report', 'Oil purchase (tanker)': 'Oil Purchage', 'Fuel stock ledger (roz)': 'Fuel Stock Ledger',
       'Pump miscellaneous costs': 'Pump Miscellaneous Costs', 'Staff wages ledger': 'Staff Wages Ledger', 'Debit interest book': 'Debit Interest Book',
       'Owner personal book': 'Owner Personal Book', 'Owner aur party mahine-wise': 'Owner & Party Monthly', 'Party credit accounts': 'Party Credit Accounts',
       'Credit sales (party-wise)': 'Credit Sales', 'Mobil lubes log': 'Mobil Lubes Log', 'HPCL account': 'HPCL ', 'SBI CC bank ledger': 'SBI CC Bank Ledger',
       'CC account debit': 'CC ACC Debit'}
nice = lambda d: datetime.date.fromisoformat(d).strftime('%-d %b %Y')
for t in LG:
    sh = MAP.get(t['title'])
    if not sh: continue
    ws = reg[sh]; n = len(t['cols']); first_old = t['rows'][0] if t['rows'] else None
    rows = [[conv(v) for v in r[:n]] for r in ws.iter_rows(values_only=True)]
    # header = row whose first cell matches; else find row equal to old first data row
    hi = next((k for k, r in enumerate(rows) if r and r[0] and str(r[0]).strip().lower() == str(t['cols'][0]).strip().lower()), None)
    if hi is None and first_old:
        hi = next((k - 1 for k, r in enumerate(rows) if r[:3] == first_old[:3]), None)
    if hi is None: print('SKIP', t['title']); continue
    new = [r + [None] * (n - len(r)) for r in rows[hi + 1:] if any(v is not None for v in r)]
    print(f"{t['title']:32} {len(t['rows'])} -> {len(new)}")
    t['rows'] = new
    t['period'] = re.sub(r'Nov 2026$', 'Dec 2026', t['period']).replace('– Nov 2026', '– 7 Dec 2026')

# ---- daily sheets ----
def day(d):
    nm = datetime.date.fromisoformat(d).strftime('%d-%m-%y')
    return ds[nm] if nm in ds.sheetnames else None
days = []
d0 = datetime.date(2026, 12, 3)
while d0.isoformat() <= UPTO:
    w = day(d0.isoformat())
    if w is not None: days.append((d0.isoformat(), w))
    d0 += datetime.timedelta(days=1)
V = lambda w, c: conv(w[c].value)
N = lambda w, c: (w[c].value if isinstance(w[c].value,(int,float)) else 0)

# DSR roz ka paisa
t = next(x for x in LG if x['title'].startswith('DSR roz'))
keep = [r for r in t['rows'] if not (r and isinstance(r[0], str) and r[0] >= '2026-12-05')]
for d, w in days:
    if d < '2026-12-05': continue
    keep.append([d, V(w, 'F14'), V(w, 'F15'), V(w, 'H14'), V(w, 'H15'), V(w, 'B36'), V(w, 'B37'), V(w, 'B26'), V(w, 'B27'), V(w, 'B28'), V(w, 'B29'), V(w, 'B32'),
                 V(w, 'B33'), V(w, 'B38'), round(N(w, 'B30') + N(w, 'B31'), 2), V(w, 'F20'), V(w, 'F21'), V(w, 'I8')])
t['rows'] = keep; t['period'] = '27 Aug – ' + nice(UPTO)
# Dec roz hisaab
t = next(x for x in LG if x['title'].startswith('Dec-2026'))
byd = {r[0]: k for k, r in enumerate(t['rows']) if r and isinstance(r[0], str)}
last = None
for d, w in days:
    r = [d, None, V(w, 'B20'), V(w, 'C20') or None, V(w, 'D20'), V(w, 'E20'), V(w, 'F20'), V(w, 'G20') if w['F20'].value else None,
         V(w, 'B21'), V(w, 'C21') or None, V(w, 'D21'), V(w, 'E21'), V(w, 'F21'), V(w, 'G21') if w['F21'].value else None,
         V(w, 'B26'), V(w, 'B27'), V(w, 'B28'), V(w, 'B29'), V(w, 'B32'), round(N(w, 'B30') + N(w, 'B31'), 2), V(w, 'I8')]
    if d in byd: t['rows'][byd[d]] = r
    last = r
if last:  # aage ke din: book closing aage
    for k, r in enumerate(t['rows']):
        if isinstance(r[0], str) and r[0] > UPTO and r[0].startswith('2026-12'):
            t['rows'][k] = [r[0], None, last[5], None, None, last[5], None, None, last[11], None, None, last[11], None, None] + [None] * 7

# Profit mahine-wise + history from Register Dashboard
dsh = reg['Dashboard']; months = {}
mm = {'Aug-26': '2026-08', 'Sep-26': '2026-09', 'Oct-26': '2026-10', 'Nov-26': '2026-11'}
for rr in range(18, 23):
    lab = str(dsh.cell(rr, 1).value or '')
    key = mm.get(lab, '2026-12' if lab.startswith('Dec-26') else None)
    if key: months[key] = [dsh.cell(rr, c).value or 0 for c in range(1, 9)]
dr = reg['Daily Report']; lit = {}
for x in dr.iter_rows(min_row=4, values_only=True):
    if isinstance(x[0], datetime.datetime):
        k = x[0].strftime('%Y-%m'); e = lit.setdefault(k, [0, 0]); e[0] += x[2] or 0; e[1] += x[4] or 0
intr = {}
db = reg['Monthly Summery']
for row in db.iter_rows(values_only=True):
    if row[0] and 'Debit Interest' in str(row[0]):
        for k, c in zip(['2026-08', '2026-09', '2026-10', '2026-11', '2026-12'], range(2, 7)): intr[k] = row[c] or 0
SEED, sa, sb = grab('window.SEED=')
t = next(x for x in LG if x['title'].startswith('Profit'))
prow = {r[0][:7]: k for k, r in enumerate(t['rows']) if r and isinstance(r[0], str)}
for k, m in months.items():
    ms, hsd = lit.get(k, [0, 0]); it = intr.get(k, 0)
    row = [k + '-01', '2026-27', round(ms, 2), round(hsd, 2), round(m[1], 2), round(m[2], 2), round(m[3], 2), round(m[4], 2), round(m[5], 2), round(it, 2), round(m[6], 2), 0.0, round(m[7], 2)]
    if k in prow: t['rows'][prow[k]] = row
    else: t['rows'].append(row)
    SEED['h'][k] = {'m': k, 'fy': '2026-27', 'ms': round(ms, 2), 'hsd': round(hsd, 2), 'sales': round(m[1], 2), 'pur': round(m[2], 2), 'gp': round(m[3], 2),
                    'exp': round(m[4], 2), 'staff': round(m[5], 2), 'int': round(it, 2), 'net': round(m[6], 2), 'oc': 0.0, 'od': round(m[7], 2)}
t['period'] = 'Jul-2020 – Dec-2026'

# SEED entries (roz ki entry) 3-Dec se
for d, w in days:
    noz = [{'id': w[f'A{r}'].value, 'p': w[f'B{r}'].value, 'o': w[f'C{r}'].value, 'c': w[f'D{r}'].value} for r in range(8, 14)]
    test = {'MS': sum(N(w, f'E{r}') for r in range(8, 11)), 'HSD': sum(N(w, f'E{r}') for r in range(11, 14))}
    e = {'date': d, 'rate': {'MS': w['F4'].value, 'HSD': w['H4'].value}, 'noz': noz, 'test': test,
         'rec': {'MS': N(w, 'C20'), 'HSD': N(w, 'C21')}, 'cash': N(w, 'B26'), 'upi': N(w, 'B27'), 'owner': N(w, 'B28'), 'party': N(w, 'B29'),
         'credit': N(w, 'B32'), 'exp': N(w, 'B30') + N(w, 'B31'), 'note': w['I8'].value or ''}
    if w['F20'].value or w['F21'].value: e['dip'] = {'MS': w['F20'].value, 'HSD': w['F21'].value}
    SEED['e'][d] = e

out = s[:a] + json.dumps(LG, ensure_ascii=False, separators=(',', ':')) + s[b:]
# SEED position shifted? SEED comes before LEDGERS in file
assert sa < a
out = out[:sa] + json.dumps(SEED, ensure_ascii=False, separators=(',', ':')) + out[sb:]
open(SW, 'w').write(out)
print('entries', sorted(SEED['e'])[-5:], 'h', sorted(SEED['h'])[-2:])
