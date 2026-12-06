import openpyxl, datetime, sys
from playwright.sync_api import sync_playwright
SRC, OUT = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(SRC, data_only=True)
exec(open('/home/claude/scripts/owner_report.py').read().split('F = "/tmp/fnt')[1].split('H = f"""')[0].join(['F = "/tmp/fnt','']) if False else '')
def ind(x):
    if x is None: return '-'
    neg = x < 0; s = str(int(round(abs(x))))
    if len(s) > 3:
        h, t = s[:-3], s[-3:]; g = []
        while len(h) > 2: g.insert(0, h[-2:]); h = h[:-2]
        if h: g.insert(0, h)
        s = ",".join(g) + "," + t
    return ("-" if neg else "") + s
R = lambda v: ('-₹' if v < 0 else '₹') + ind(abs(v))
L = lambda v: ('-' if v < 0 else '') + ('₹%.2f cr' % (abs(v)/1e7) if abs(v) >= 1e7 else '₹%.2f lakh' % (abs(v)/1e5))
cl = lambda v: 'red' if (v or 0) < 0 else 'grn'
ys = [r for r in wb['Yearly Report'].iter_rows(min_row=4, max_row=11, values_only=True) if r[0]]
T = ys[-1]; yrs = ys[:-1]
ms = [r for r in wb['Monthly Summery'].iter_rows(min_row=4, values_only=True) if isinstance(r[0], datetime.datetime)]
op = [r for r in wb['Other Party Credit Debit'].iter_rows(min_row=4, values_only=True) if r[0] and r[0] != 'TOTAL' and not str(r[0]).startswith('Dhyan')]
ud = [r for r in wb['Credit Sale Udhar'].iter_rows(min_row=4, values_only=True) if isinstance(r[0], datetime.datetime)]
FYH = {'2020-21': '2020-21 (Jul se)', '2026-27': '2026-27 (Apr-Jul)'}
yrow = ''.join(f"<tr><td class=l>{FYH.get(y[0], y[0])}</td><td>{ind(y[3])}</td><td>{ind(y[4])}</td><td class={cl(y[5])}>{ind(y[5])}</td><td>{ind(y[6])}</td><td>{ind(y[7])}</td><td>{ind(y[8])}</td><td class={cl(y[9])}><b>{ind(y[9])}</b></td></tr>" for y in yrs)
yrow += f"<tr class=tot><td class=l>KUL</td><td>{ind(T[3])}</td><td>{ind(T[4])}</td><td>{ind(T[5])}</td><td>{ind(T[6])}</td><td>{ind(T[7])}</td><td>{ind(T[8])}</td><td>{ind(T[9])}</td></tr>"
orow = ''.join(f"<tr><td class=l>{FYH.get(y[0], y[0])}</td><td>{ind(y[10])}</td><td>{ind(y[11])}</td><td class={cl(y[12])}>{ind(y[12])}</td><td class={cl(y[13])}>{ind(y[13])}</td></tr>" for y in yrs)
orow += f"<tr class=tot><td class=l>KUL</td><td>{ind(T[10])}</td><td>{ind(T[11])}</td><td>{ind(T[12])}</td><td>{ind(T[13])}</td></tr>"
oprow = ''.join(f"<tr><td class=l>{r[0]}</td><td>{ind(r[1])}</td><td>{ind(r[2])}</td><td><b>{ind(r[3])}</b></td><td class=l>{(r[4] or '').replace('Interest:', 'Byaj:').strip() if r[4] and r[4].strip() != 'Interest:' else ''}</td></tr>" for r in op)
optot = sum(r[3] or 0 for r in op)
udrow = ''.join(f"<tr><td class=l>{r[1]}</td><td>{r[0]:%b-%Y}</td><td>{ind(r[5])}</td><td>{ind(r[6])}</td><td><b>{ind((r[5] or 0)-(r[6] or 0))}</b></td></tr>" for r in ud)
mrow = ''.join(f"<tr><td class=l>{m[0]:%b-%y}</td><td>{ind(m[2])}</td><td>{ind(m[3])}</td><td>{ind(m[4])}</td><td>{ind(m[5])}</td><td class={cl(m[6])}>{ind(m[6])}</td><td>{ind((m[7] or 0)+(m[8] or 0)+(m[9] or 0))}</td><td class={cl(m[10])}>{ind(m[10])}</td><td>{ind(m[11])}</td><td>{ind(m[12])}</td></tr>" for m in ms)
best = max(yrs, key=lambda y: y[9]); worst = min(yrs, key=lambda y: y[9])
F = "/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2"
CSS = f"""@font-face{{font-family:D;src:url(file://{F % 400})}}@font-face{{font-family:D;font-weight:700;src:url(file://{F % 700})}}
@page{{size:A4;margin:10mm}}body{{font-family:Arial,D,sans-serif;font-size:10pt;color:#1a1a1a}}
.hd{{background:#0b4f8a;color:#fff;padding:12px 16px;border-radius:8px}}.hd h1{{margin:0;font-size:17pt}}.hd div{{font-size:9.5pt;opacity:.92}}
.kp{{display:flex;gap:8px;margin-top:10px;flex-wrap:wrap}}.k{{flex:1 1 22%;border:1px solid #d5dde8;border-radius:8px;padding:7px 10px}}.k .a{{font-size:8.5pt;color:#555}}.k .b{{font-size:13pt;font-weight:700;margin-top:2px}}
h2{{font-size:12pt;color:#0b4f8a;margin:13px 0 4px}}table{{width:100%;border-collapse:collapse}}th{{background:#eef3fa;font-size:8.5pt;padding:5px;border:1px solid #d5dde8;text-align:right}}
td{{padding:4px 5px;border:1px solid #e1e6ee;text-align:right}}td.l,th.l{{text-align:left;white-space:nowrap}}.red{{color:#b42318;font-weight:700}}.grn{{color:#067647;font-weight:700}}tr.tot td{{background:#eef3fa;font-weight:700}}
.box{{margin-top:10px;padding:8px 12px;border-left:4px solid #e0a100;background:#fff8e6}}.sm td,.sm th{{font-size:8pt;padding:3px 4px}}.pb{{page-break-before:always}}
.ft{{margin-top:14px;font-size:8.5pt;display:flex;justify-content:space-between;color:#444}}"""
H = f"""<div class=hd><h1>Vanshidhar Petroleum – Owner Report</h1><div>HPCL Pansa · July 2020 se July 2026 tak (6 saal) · Shri Ashwini Kumar Singh ji ke liye · Taiyar: Dharmendra Kumar Singh (Manager)</div></div>
<div class=kp><div class=k><div class=a>Kul bikri</div><div class=b>{L(T[3])}</div></div><div class=k><div class=a>Kul tel kharid</div><div class=b>{L(T[4])}</div></div>
<div class=k><div class=a>Gross munafa</div><div class=b>{L(T[5])}</div></div><div class=k><div class=a>Net munafa / (ghata)</div><div class=b style="color:#b42318">{L(T[9])}</div></div>
<div class=k><div class=a>Pump kharcha</div><div class=b>{L(T[6])}</div></div><div class=k><div class=a>Staff payment</div><div class=b>{L(T[7])}</div></div>
<div class=k><div class=a>Byaj (debit interest)</div><div class=b>{L(T[8])}</div></div><div class=k><div class=a>Petrol / Diesel bikri</div><div class=b>{ind(T[2])} / {ind(T[1])} L</div></div></div>
<h2>1. Saal-wise hisaab (FY: April se March)</h2><table><tr><th class=l>Saal</th><th>Bikri</th><th>Tel kharid</th><th>Gross munafa</th><th>Pump kharcha</th><th>Staff</th><th>Byaj</th><th>Net munafa/(ghata)</th></tr>{yrow}</table>
<div class=box>Sabse achha saal <b>{best[0]}</b> (net {R(best[9])}), sabse kharab <b>{worst[0]}</b> (net {R(worst[9])}). 6 saal me gross munafa {R(T[5])} raha, par kharcha + staff + byaj ({R(T[6]+T[7]+T[8])}) usse zyada hone se kul net ghata {R(T[9])} hai. Sirf byaj hi {R(T[8])} gaya.</div>
<h2>2. Malik (Owner) ka paisa – saal-wise</h2><table><tr><th class=l>Saal</th><th>Malik ne pump ko diya (Credit)</th><th>Malik ne nikala / kharch (Debit)</th><th>Net</th><th>Pump me malik ka balance (cumulative)</th></tr>{orow}</table>
<div class=box>31 July 2026 tak malik ne pump me kul {R(T[10])} lagaye aur {R(T[11])} nikale. Pump me malik ka <b>net {R(T[13])}</b> bacha hai.</div>
<h2>3. Other party ka balance (31 July 2026 tak)</h2><table><tr><th class=l>Party</th><th>Party ko diya</th><th>Party se mila</th><th>Closing baaki</th><th class=l>Byaj / note</th></tr>{oprow}
<tr class=tot><td class=l>KUL</td><td></td><td></td><td>{ind(optot)}</td><td></td></tr></table>
<h2>4. Purana udhar (lena)</h2><table><tr><th class=l>Party</th><th>Kab se</th><th>Udhar</th><th>Mila</th><th>Baaki</th></tr>{udrow}</table>
<div class=box><b>Dhyan dene layak:</b><br>• HPCL ki HSD kharid me invoice list aur P&L me ₹23,25,207 ka farak hai — HPCL statement se milana baaki.<br>• Byaj me HPCL + bank ka interest milakar ₹16,74,072 ka farak bank statement se milana baaki.<br>• Other party list ke purane TOTAL me ₹41,20,000 ka farak tha; yahan party-wise jod liya gaya hai.<br>• 1 Aug 2026 se naya hisaab Register me hai (alag Owner Report).</div>
<h2 class=pb>5. Mahina-wise poora hisaab (Jul-2020 se Jul-2026)</h2>
<table class=sm><tr><th class=l>Mahina</th><th>Diesel L</th><th>Petrol L</th><th>Bikri</th><th>Kharid</th><th>Gross</th><th>Kharcha+Staff+Byaj</th><th>Net</th><th>Owner Cr</th><th>Owner Dr</th></tr>{mrow}
<tr class=tot><td class=l>KUL</td><td>{ind(T[1])}</td><td>{ind(T[2])}</td><td>{ind(T[3])}</td><td>{ind(T[4])}</td><td>{ind(T[5])}</td><td>{ind(T[6]+T[7]+T[8])}</td><td>{ind(T[9])}</td><td>{ind(T[10])}</td><td>{ind(T[11])}</td></tr></table>
<div class=ft><span>Srot: Vanshidhar_Petroleum_HPCL_Reports_Jul2020_Jul2026.xlsx (File 1 / Final Closing)</span><span>Manager: ____________ &nbsp; Owner: ____________</span></div>"""
with sync_playwright() as p:
    b = p.chromium.launch(); pg = b.new_page()
    pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{H}</body></html>", wait_until="networkidle")
    pg.pdf(path=OUT, format="A4", print_background=True); b.close()
print('ok', len(ms), len(op))
