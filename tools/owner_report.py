import openpyxl, datetime, sys
sys.path.insert(0, '/home/claude/scripts')
from playwright.sync_api import sync_playwright

REG = sys.argv[1]; OUT = sys.argv[2]
wb = openpyxl.load_workbook(REG, data_only=True)

def ind(x):
    neg = x < 0; s = str(int(round(abs(x))))
    if len(s) > 3:
        h, t = s[:-3], s[-3:]; g = []
        while len(h) > 2: g.insert(0, h[-2:]); h = h[:-2]
        if h: g.insert(0, h)
        s = ",".join(g) + "," + t
    return ("-" if neg else "") + s
R = lambda v: ('-₹' if v < 0 else '₹') + ind(abs(v))

d = wb['Dashboard']; dv = {d.cell(r, 1).value: d.cell(r, 2).value for r in range(5, 15)}
dv.update({d.cell(r, 4).value: d.cell(r, 5).value for r in range(5, 12)})
months = [[d.cell(r, c).value for c in range(1, 9)] for r in range(18, 24)]

dr = wb['Daily Report']
days = []
for r in range(4, dr.max_row + 1):
    a = dr.cell(r, 1).value
    if isinstance(a, datetime.datetime): days.append((a, dr.cell(r, 3).value or 0, dr.cell(r, 5).value or 0, dr.cell(r, 8).value or 0))
today = days[-1]; T = today[0]
sold = [x for x in days if x[1] + x[2] > 0][-7:]
avg_ms = sum(x[1] for x in sold) / len(sold); avg_hsd = sum(x[2] for x in sold) / len(sold)
ms_stock, hsd_stock = dv['Petrol stock (kitaab, L)'], dv['Diesel stock (kitaab, L)']
ms_sale, hsd_sale = max(ms_stock - 1150, 0), max(hsd_stock - 1200, 0)
ms_days = ms_sale / avg_ms if avg_ms else 0; hsd_days = hsd_sale / avg_hsd if avg_hsd else 0

# today collection from Daily Sales sheet already summarised in DSR: read Daily Summery row via Register? keep simple from args
col = dict(cash=21200, upi=173904, owner=14302, party=6500, staff=0, pump=0, udhar=40422, total=256328)

# balances
op = wb['Party Credit Accounts']; bal = {}
for r in range(3, op.max_row + 1):
    dt, n, c, cr, de = [op.cell(r, k).value for k in range(1, 6)]
    if n and isinstance(dt, datetime.datetime) and 'MITHI' not in str(n).upper():
        k = str(n).strip().upper()
        if 'DOOARS' in k or k in {"VIVEK VERMA", "RAVISH SINGH", "SURAJ MEHTA", "SUCHUN SINGH", "RAVI SINGH", "RAJENDRA SINGH BADIHA", "RANJAN PRAJAPATI", "CHOTU SINGH PANSA (DUSRA)", "NIRANJAN PRAJAPATI", "GULAM SAREVER", "JAIKUSH SINGH", "SONU SINGH BADIHA", "RAJAN SINGH"}: continue
        bal[k] = bal.get(k, 0) + (cr or 0) - (de or 0)
pay = sum(v for v in bal.values() if v > 0); rec = -sum(v for v in bal.values() if v < 0)
ob = wb['Owner Personal Book']
own = None
for r in range(1, ob.max_row + 1):
    if ob.cell(r, 1).value == 'Total Owner Draw Balance': own = (ob.cell(r, 4).value, ob.cell(r, 5).value, ob.cell(r, 6).value)

import importlib.util as _iu; _sp=_iu.spec_from_file_location('j31','/home/claude/scripts/jul31_paid.py'); _m=_iu.module_from_spec(_sp); _sp.loader.exec_module(_m); _m.OLD='/tmp/rc15/Vanshidhar_Petroleum_HPCL_Reports_Jul2020_Jul2026.xlsx'; _m.REG=REG
ALLPD = sum(z[2] for z in _m.main_rows())
EXP43 = 3018000 + dv['Kul bikri (Sales)'] - dv['Tel kharid (Purchase)'] - dv['Pump kharcha'] - dv['Staff payment'] - dv['Debit interest'] - 31865 - dv['Malik ne liya (Owner debit)'] - ALLPD - dv['Udhar lena (Credit Sales)']
OWN = own[2]; STK = ms_sale*106.92 + hsd_sale*102.13
OPD = 3182191
KH = dv['Tel kharid (Purchase)']+dv['Pump kharcha']+dv['Staff payment']+dv['Debit interest']+31865+dv['Malik ne liya (Owner debit)']+ALLPD
HAI = 21200 + 48743 + dv['SBI CC balance'] + STK
LENA = dv['Udhar lena (Credit Sales)'] + 170000 - OWN
DENA = -dv['HPCL ke paas jama'] + (3000000-dv['SBI CC balance']) + OPD
ACT43 = dv['SBI CC balance'] + dv['HPCL ke paas jama'] + 21200 + 48743
TD = T.strftime('%d-%m-%Y'); DAY = ['Somvar', 'Mangalvar', 'Budhvar', 'Guruvar', 'Shukravar', 'Shanivar', 'Ravivar'][T.weekday()]
need = []
if ms_days < 4: need.append(f"Petrol bechne layak sirf {ind(ms_sale)} L hai (lagbhag {ms_days:.1f} din). <b>Petrol tanker jaldi order karein</b> (kam se kam 12,000 L).")
if hsd_days < 4: need.append(f"Diesel bechne layak {ind(hsd_sale)} L hai{' — aaj diesel bikri nahi hui, tank minimum (1,200 L) se neeche hai' if hsd_stock < 1200 else ''}. <b>Diesel tanker ki zarurat hai.</b>")
mrows = ''.join(f"<tr><td class=l>{str(m[0])}</td><td>{ind(m[1])}</td><td>{ind(m[2])}</td><td class={'red' if m[3] < 0 else 'grn'}>{ind(m[3])}</td><td>{ind((m[4] or 0) + (m[5] or 0))}</td><td class={'red' if (m[6] or 0) < 0 else 'grn'}>{ind(m[6] or 0)}</td></tr>" for m in months)
last7 = ''.join(f"<tr><td class=l>{x[0]:%d-%m}</td><td>{x[1]:,.2f}</td><td>{x[2]:,.2f}</td><td>{ind(x[3])}</td></tr>" for x in days[-7:])

F = "/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2"
CSS = f"""@font-face{{font-family:D;src:url(file://{F % 400})}}@font-face{{font-family:D;font-weight:700;src:url(file://{F % 700})}}
@page{{size:A4;margin:11mm}}body{{font-family:Arial,D,sans-serif;font-size:10.5pt;color:#1a1a1a}}
.hd{{background:#0b4f8a;color:#fff;padding:12px 16px;border-radius:8px}}.hd h1{{margin:0;font-size:17pt}}.hd div{{font-size:9.5pt;opacity:.92}}
.kp{{display:flex;gap:8px;margin-top:10px}}.k{{flex:1;border:1px solid #d5dde8;border-radius:8px;padding:8px 10px}}.k .a{{font-size:8.5pt;color:#555}}.k .b{{font-size:14pt;font-weight:700;margin-top:2px}}
h2{{font-size:12pt;color:#0b4f8a;margin:14px 0 4px}}table{{width:100%;border-collapse:collapse}}th{{background:#eef3fa;font-size:9pt;padding:5px 6px;border:1px solid #d5dde8;text-align:right}}
td{{padding:5px 6px;border:1px solid #e1e6ee;text-align:right}}td.l,th.l{{text-align:left}}.red{{color:#b42318;font-weight:700}}.grn{{color:#067647;font-weight:700}}
.box{{margin-top:10px;padding:9px 12px;border-left:4px solid #e0a100;background:#fff8e6}}.alert{{border-left-color:#b42318;background:#fff1f0}}
.two{{display:flex;gap:12px}}.two>div{{flex:1}}.ft{{margin-top:18px;font-size:9pt;display:flex;justify-content:space-between;color:#444}}.pb{{page-break-before:always}}"""

H = f"""<div class=hd><h1>Vanshidhar Petroleum – Owner Report</h1><div>HPCL Pansa · {TD} ({DAY}) · Shri Ashwini Kumar Singh ji ke liye · Taiyar: Dharmendra Kumar Singh (Manager)</div></div>
<div class=kp><div class=k><div class=a>Aaj ki bikri</div><div class=b>{R(today[3])}</div></div><div class=k><div class=a>Petrol / Diesel (L)</div><div class=b>{today[1]:,.2f} / {today[2]:,.2f}</div></div>
<div class=k><div class=a>Short / (Excess)</div><div class=b class=red>₹{ind(today[3]-col['total'])}</div></div><div class=k><div class=a>Dec bikri (1–{T.day} Dec)</div><div class=b>{R(next((v for k,v in dv.items() if str(k).startswith('Dec bikri')),0))}</div></div></div>
<h2>1. 18-Dec ka paisa kahan gaya</h2><table><tr><th class=l>Mode</th><th>Rs.</th><th class=l>Vivran</th></tr>
<tr><td class=l>Cash</td><td>{ind(col['cash'])}</td><td class=l>Haath me 21,200</td></tr>
<tr><td class=l>Online (UPI)</td><td>{ind(col['upi'])}</td><td class=l>HP Pay 30,188 + BharatPe 3,000 (Krishna Murari Singh) + Google Pay 1,40,716</td></tr>
<tr><td class=l>Udhar</td><td>{ind(col['udhar'])}</td><td class=l>Arvind Singh 33,623 + Rajan Singh 5,899 + Sourabh Vishwakarma 900</td></tr><tr><td class=l>Party</td><td>{ind(col['party'])}</td><td class=l>Moon Singh diesel 6,000 + tractor 500 (pump ka dena ghata)</td></tr><tr><td class=l>Malik (AKS)</td><td>{ind(col['owner'])}</td><td class=l>Scorpio N diesel 3,102 + cash 1,200 + Parsuram Mehta tanker driver 9,000 + Scorpio spray 650 + AKS wife recharge 350</td></tr><tr><td class=l>Staff advance</td><td>{ind(col['staff'])}</td><td class=l>-</td></tr>
<tr><td class=l><b>Kul</b></td><td><b>{ind(col['total'])}</b></td><td class=l>Bikri {ind(today[3])} → ₹{ind(col['total']-today[3])} excess</td></tr></table>
<h2>2. Stock aur tanker (aaj shaam, kitaab se)</h2><table><tr><th class=l>Tel</th><th>Stock (L)</th><th>Stock Rs.</th><th>Minimum (L)</th><th>Bechne layak (L)</th><th>Bechne layak Rs.</th><th>Ausat bikri (L/din)</th><th>Kitne din</th></tr>
<tr><td class=l>Petrol (MS) @106.92</td><td>{ind(ms_stock)}</td><td>{ind(ms_stock*106.92)}</td><td>1,150</td><td>{ind(ms_sale)}</td><td><b>{ind(ms_sale*106.92)}</b></td><td>{avg_ms:,.0f}</td><td class={'red' if ms_days < 4 else 'grn'}>{ms_days:.1f}</td></tr>
<tr><td class=l>Diesel (HSD) @102.13</td><td>{ind(hsd_stock)}</td><td>{ind(hsd_stock*102.13)}</td><td>1,200</td><td>{ind(hsd_sale)}</td><td><b>{ind(hsd_sale*102.13)}</b></td><td>{avg_hsd:,.0f}</td><td class={'red' if hsd_days < 4 else 'grn'}>{hsd_days:.1f}</td></tr>
<tr class=tot><td class=l>Kul</td><td>{ind(ms_stock+hsd_stock)}</td><td>{ind(ms_stock*106.92+hsd_stock*102.13)}</td><td>2,350</td><td>{ind(ms_sale+hsd_sale)}</td><td><b>₹{ind(ms_sale*106.92+hsd_sale*102.13)}</b></td><td></td><td></td></tr></table>
{''.join(f'<div class="box alert">{x}</div>' for x in need)}
<div class=two><div><h2>3. Pichhle 7 din</h2><table><tr><th class=l>Tarikh</th><th>Petrol L</th><th>Diesel L</th><th>Bikri Rs.</th></tr>{last7}</table></div>
<div><h2>4. Abhi ke balance</h2><table>
<tr><td class=l>SBI CC account</td><td>{R(dv['SBI CC balance'])}</td></tr>
<tr><td class=l>HPCL ke paas jama</td><td>{R(dv['HPCL ke paas jama'])}</td></tr>
<tr><td class=l>Udhar lena (Credit Sales)</td><td>{R(dv['Udhar lena (Credit Sales)'])}</td></tr>
<tr><td class=l>Other party ko diya (31-Jul wali party, Aug se)</td><td>{R(ALLPD)}</td></tr>
<tr><td class=l>Cash haath me (EDFS khata 48,743 alag)</td><td>₹21,200 (hisaab ₹27,953, fark ₹6,753 - jaanch baaki)</td></tr>
<tr><td class=l>Other party ko lautana</td><td class=red>{R(OPD)}</td></tr>
<tr><td class=l>Other party se lena</td><td class=grn>{R(rec)}</td></tr>
<tr><td class=l>Malik ka net liya (Aug se)</td><td>{R(-own[2]) if own else '-'}</td></tr></table></div></div>
<h2 class=pb>5. Aug-2026 se ab tak ka hisaab (Register)</h2><table><tr><th class=l>Mahina</th><th>Bikri</th><th>Tel kharid</th><th>Gross munafa</th><th>Kharcha + Staff</th><th>Operating</th></tr>{mrows}</table>
<table style="margin-top:10px"><tr><td class=l>Kul bikri</td><td>{R(dv['Kul bikri (Sales)'])}</td><td class=l>Gross munafa</td><td class=grn>{R(dv['Gross munafa'])}</td></tr>
<tr><td class=l>Pump kharcha</td><td>{R(dv['Pump kharcha'])}</td><td class=l>Staff payment</td><td>{R(dv['Staff payment'])}</td></tr>
<tr><td class=l>HPCL byaj (debit interest)</td><td>{R(dv['Debit interest'])}</td><td class=l><b>Operating munafa / (ghata)</b></td><td class={'red' if dv['Operating munafa / (ghata)'] < 0 else 'grn'}><b>{R(dv['Operating munafa / (ghata)'])}</b></td></tr>
<tr><td class=l>Malik ne liya (owner debit)</td><td>{R(dv['Malik ne liya (Owner debit)'])}</td><td class=l>Other party ko diya</td><td>{R(ALLPD)}</td></tr></table>
<div class=box>Dec ka gross munafa abhi kam dikh raha hai kyunki 1-Dec ka poora tanker (₹12,10,303) kharid me hai aur uska tel abhi stock me hai. Aug se HPCL byaj ₹{ind(dv['Debit interest'])} laga hai — HPCL ka udhar jaldi chukane se byaj bachega.</div>
<h2 class=pb>6. Pura hisaab ek nazar me (24-Aug-2026 se {TD} tak)</h2>
<div class=two><div><h3>A. Kitna tha + kitna aaya</h3><table>
<tr><td class=l>Shuru ka paisa (24-Aug, EDFS band hone ke baad)</td><td>₹30,18,000</td></tr>
<tr><td class=l>➕ Tel bikri (Aug se aaj tak)</td><td>{R(dv['Kul bikri (Sales)'])}</td></tr>
<tr class=tot><td class=l>Kul</td><td>{R(3018000+dv['Kul bikri (Sales)'])}</td></tr></table>
<h3>B. Kitna kharch / gaya</h3><table>
<tr><td class=l>HPCL se tel kharid</td><td>{R(dv['Tel kharid (Purchase)'])}</td></tr>
<tr><td class=l>Pump kharcha</td><td>{R(dv['Pump kharcha'])}</td></tr>
<tr><td class=l>Staff payment</td><td>{R(dv['Staff payment'])}</td></tr>
<tr><td class=l>HPCL / CC byaj</td><td>{R(dv['Debit interest'])}</td></tr>
<tr><td class=l>Bank charge (CGTMSE + processing)</td><td>₹31,865</td></tr>
<tr><td class=l>Malik ne liya (Aug se)</td><td>{R(dv['Malik ne liya (Owner debit)'])}</td></tr>
<tr><td class=l>Other party ko lautaya (Aug se)</td><td>{R(ALLPD)}</td></tr>
<tr class=tot><td class=l>Kul kharch</td><td>{R(KH)}</td></tr></table></div>
<div><h3>C. Abhi kitna hai</h3><table>
<tr><td class=l>Cash haath me</td><td>₹21,200</td></tr>
<tr><td class=l>EDFS khata 06174</td><td>₹48,743</td></tr>
<tr><td class=l>SBI CC me bacha (₹30 lakh limit me se)</td><td>{R(dv['SBI CC balance'])}</td></tr>
<tr><td class=l>Bechne layak tel ({ind(ms_sale+hsd_sale)} L, tank ka minimum 2,350 L ghata kar)</td><td>{R(STK)}</td></tr>
<tr class=tot><td class=l>Kul hai</td><td>{R(HAI)}</td></tr></table>
<h3>D. Kitna lena hai</h3><table>
<tr><td class=l>Chalu udhar (Credit Sales, Dooars advance ghata kar)</td><td>{R(dv['Udhar lena (Credit Sales)'])}</td></tr>
<tr><td class=l>Purana udhar Mar-2021 (Tutu + Roushan)</td><td>₹1,70,000</td></tr>
<tr><td class=l>Malik par baaki (Aug se, owner book)</td><td>{R(-OWN)}</td></tr>
<tr class=tot><td class=l>Kul lena</td><td>{R(LENA)}</td></tr></table>
<h3>E. Kitna dena hai</h3><table>
<tr><td class=l>HPCL ko (HP Pay settlement ghata kar)</td><td>{R(-dv['HPCL ke paas jama'])}</td></tr>
<tr><td class=l>SBI CC loan (₹30 lakh me se use hua)</td><td>{R(3000000-dv['SBI CC balance'])}</td></tr>
<tr><td class=l>Other party ko lautana</td><td>{R(OPD)}</td></tr>
<tr class=tot><td class=l>Kul dena</td><td>{R(DENA)}</td></tr></table></div></div>
<table><tr class=tot><td class=l>Hai + Lena − Dena (pump ki asli sthiti)</td><td class={'red' if HAI+LENA-DENA<0 else 'grn'}>{R(HAI+LENA-DENA)}</td></tr></table>
<div class=box>Tel ka stock kitaab se hai (aaj subah ATG − aaj ki bikri); tank ka neeche ruka tel (MS 1,150 + HSD 1,200 L) nahi gina. Other party ka ₹{ind(OPD)} purana (2020 se) paisa hai jo pump ko lautana hai — isi wajah se kul sthiti minus me hai. Cash me ₹6,753 ka fark jaanch baaki.</div>
<div class=ft><span>Srot: Register (Aug-2026 se), Daily Sales Report · {TD}</span><span>Manager: ____________ &nbsp; Owner: ____________</span></div>"""
with sync_playwright() as p:
    b = p.chromium.launch(); pg = b.new_page()
    pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{H}</body></html>", wait_until="networkidle")
    pg.pdf(path=OUT, format="A4", print_background=True); b.close()
print('ok', ms_days, hsd_days, pay, rec, own)
