"""Shuru (Jul-2020) se kal tak ki Owner Report - Hindi, aasaan bhasha."""
import openpyxl, datetime, sys
from playwright.sync_api import sync_playwright
OLD, REG, OUT, UPTO = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]   # UPTO e.g. 06-12-2026
o = openpyxl.load_workbook(OLD, data_only=True); r = openpyxl.load_workbook(REG, data_only=True)

def ind(x):
    if x is None: return '-'
    neg = x < 0; s = str(int(round(abs(x))))
    if len(s) > 3:
        h, t = s[:-3], s[-3:]; g = []
        while len(h) > 2: g.insert(0, h[-2:]); h = h[:-2]
        if h: g.insert(0, h)
        s = ",".join(g) + "," + t
    return ("-" if neg else "") + s
def L(v):
    a = abs(v); s = ('₹%.2f करोड़' % (a / 1e7)) if a >= 1e7 else ('₹%.2f लाख' % (a / 1e5)) if a >= 1e5 else '₹' + ind(a)
    return ('−' if v < 0 else '') + s
cl = lambda v: 'red' if (v or 0) < 0 else 'grn'

# ---------- पुराना (Jul-2020 – Jul-2026) ----------
ys = [x for x in o['Yearly Report'].iter_rows(min_row=4, max_row=11, values_only=True) if x[0]]
OT = ys[-1]; oyrs = ys[:-1]
# ---------- नया (Aug-2026 – कल) : Register ----------
d = r['Dashboard']; dv = {}
for rr in range(5, 15):
    for a, b in ((1, 2), (4, 5)):
        k = d.cell(rr, a).value
        if k: dv[k.strip()] = d.cell(rr, b).value or 0
months = [[d.cell(rr, c).value for c in range(1, 9)] for rr in range(18, 23)]
NS, NP, NST, NG = dv['Kul bikri (Sales)'], dv['Tel kharid (Purchase)'], dv['Ant ka stock (value)'], dv['Gross munafa']
NE, NSF, NI, NOP = dv['Pump kharcha'], dv['Staff payment'], dv['Debit interest'], dv['Operating munafa / (ghata)']
TRANS=0  # 22-Dec tanker stock me aa gaya
NOD, NPD = dv['Malik ne liya (Owner debit)'], dv['Other party ko diya']
# litres Aug-Dec
dr = r['Daily Report']; nms = nhsd = 0
for x in dr.iter_rows(min_row=4, values_only=True):
    if isinstance(x[0], datetime.datetime): nms += x[2] or 0; nhsd += x[4] or 0
# combined
TS, TP, TG = OT[3] + NS, OT[4] + NP, OT[5] + NG
TE, TSF, TI = OT[6] + NE, OT[7] + NSF, OT[8] + NI
TN = OT[9] + NOP
OWN_CR, OWN_DR = OT[10], OT[11] + NOD
OWN_NET = OWN_CR - OWN_DR

# other party (Register, current)
op = r['Party Credit Accounts']; bal = {}; nm = {}
for x in op.iter_rows(min_row=3, values_only=True):
    dt, n, c, cr, de = x[:5]
    if n and isinstance(dt, datetime.datetime):
        k = str(n).strip().upper()
        if 'DOOARS' in k or k in {"VIVEK VERMA", "RAVISH SINGH", "GOLU SINGH", "SURAJ MEHTA", "SUCHUN SINGH", "RAVI SINGH", "RAJENDRA SINGH BADIHA", "RANJAN PRAJAPATI", "CHOTU SINGH PANSA (DUSRA)", "NIRANJAN PRAJAPATI", "GULAM SAREVER", "JAIKUSH SINGH", "SONU SINGH BADIHA", "RAJAN SINGH"}: continue
        e = bal.setdefault(k, [0, 0]); e[0] += cr or 0; e[1] += de or 0; nm[k] = str(n).strip()
pay = sorted([(nm[k], v[0], v[1], v[0] - v[1]) for k, v in bal.items() if v[0] - v[1] >= 1], key=lambda z: -z[3])
rec = sorted([(nm[k], v[0], v[1], v[0] - v[1]) for k, v in bal.items() if v[0] - v[1] <= -1], key=lambda z: z[3])
PAY = sum(z[3] for z in pay); REC = -sum(z[3] for z in rec)
oldop = [x for x in o['Other Party Credit Debit'].iter_rows(min_row=4, values_only=True) if x[0] and x[0] != 'TOTAL' and not str(x[0]).startswith('Dhyan')]
OLDOP = sum(x[3] or 0 for x in oldop)
# credit sales (current)
cs = r['Credit Sales']; cb = {}; cn = {}
for x in cs.iter_rows(min_row=3, values_only=True):
    dt, n = x[0], x[1]
    if n and isinstance(dt, datetime.datetime):
        k = str(n).strip().upper(); e = cb.setdefault(k, [0, 0, dt]); e[0] += x[3] or 0; e[1] += x[4] or 0; e[2] = dt; cn[k] = str(n).strip()
cur = sorted([(cn[k], v[0] - v[1], v[2], v[0], v[1]) for k, v in cb.items() if abs(v[0] - v[1]) >= 1 and v[2].year >= 2026 and 'DOOARS' not in k], key=lambda z: -z[1])
CSD = sum(v[0] for k, v in cb.items() if v[2].year >= 2026 and 'DOOARS' not in k); CSW = sum(v[1] for k, v in cb.items() if v[2].year >= 2026 and 'DOOARS' not in k)
DOOD = sum(v[0] for k, v in cb.items() if 'DOOARS' in k); DOOW = sum(v[1] for k, v in cb.items() if 'DOOARS' in k)
OPC = sum(v[0] for v in bal.values()); OPD = sum(v[1] for v in bal.values())
OOD = sum(x[1] or 0 for x in oldop); OOM = sum(x[2] or 0 for x in oldop)
DOO = sum(v[0] - v[1] for k, v in cb.items() if 'DOOARS' in k)
OLDU = sum(v[0] - v[1] for k, v in cb.items() if v[2].year <= 2021)
CUR = sum(z[1] for z in cur)
SBI, HPCL = dv['SBI CC balance'], dv['HPCL ke paas jama']
MSL, HSL = dv['Petrol stock (kitaab, L)'], dv['Diesel stock (kitaab, L)']

yrows = ''.join(f"<tr><td class=l>{y[0]}{' (जुलाई से)' if y[0]=='2020-21' else (' (अप्रैल–जुलाई)' if y[0]=='2026-27' else '')}</td><td>{L(y[3])}</td><td>{L(y[4])}</td><td class={cl(y[5])}>{L(y[5])}</td><td>{L(y[6]+y[7])}</td><td>{L(y[8])}</td><td class={cl(y[9])}><b>{L(y[9])}</b></td></tr>" for y in oyrs)
yrows += f"<tr><td class=l>2026-27 (अगस्त–{UPTO[:2]} दिसंबर)</td><td>{L(NS)}</td><td>{L(NP)}</td><td class={cl(NG)}>{L(NG)}</td><td>{L(NE+NSF)}</td><td>{L(NI)}</td><td class={cl(NOP)}><b>{L(NOP)}</b></td></tr>"
yrows += f"<tr class=tot><td class=l>कुल</td><td>{L(TS)}</td><td>{L(TP)}</td><td>{L(TG)}</td><td>{L(TE+TSF)}</td><td>{L(TI)}</td><td>{L(TN)}</td></tr>"
mrows = ''.join(f"<tr><td class=l>{str(m[0]).replace('Aug-26','अगस्त 2026').replace('Sep-26','सितंबर 2026').replace('Oct-26','अक्टूबर 2026').replace('Nov-26','नवंबर 2026').replace('Dec-26 (1-6)','दिसंबर 2026 (1–6)')}</td><td>{ind(m[1])}</td><td>{ind(m[2])}</td><td class={cl(m[3])}>{ind(m[3])}</td><td>{ind(m[4])}</td><td>{ind(m[5])}</td><td class={cl(m[6])}><b>{ind(m[6])}</b></td><td>{ind(m[7])}</td></tr>" for m in months)
orow = ''.join(f"<tr><td class=l>{y[0]}</td><td>{ind(y[10])}</td><td>{ind(y[11])}</td><td class={cl(y[12])}>{ind(y[12])}</td></tr>" for y in oyrs)
orow += f"<tr><td class=l>2026-27 (अगस्त–{UPTO[:2]} दिसंबर)</td><td>0</td><td>{ind(NOD)}</td><td class=red>{ind(-NOD)}</td></tr>"
orow += f"<tr class=tot><td class=l>कुल</td><td>{ind(OWN_CR)}</td><td>{ind(OWN_DR)}</td><td>{ind(OWN_NET)}</td></tr>"
prow = ''.join(f"<tr><td>{i}</td><td class=l>{z[0]}</td><td>{ind(z[1])}</td><td>{ind(z[2])}</td><td class=grn><b>{ind(z[3])}</b></td></tr>" for i, z in enumerate(pay, 1))
rrow = ''.join(f"<tr><td class=l>{z[0]}</td><td class=red><b>{ind(-z[3])}</b></td></tr>" for z in rec)
crow = ''.join(f"<tr><td>{i}</td><td class=l>{z[0]}</td><td>{z[2]:%d-%m-%Y}</td><td>{ind(z[3])}</td><td>{ind(z[4])}</td><td class=red><b>{ind(z[1])}</b></td></tr>" for i, z in enumerate(cur, 1))

F = "/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2"
CSS = f"""@font-face{{font-family:D;src:url(file://{F % 400})}}@font-face{{font-family:D;font-weight:700;src:url(file://{F % 700})}}
@page{{size:A4;margin:11mm}}body{{font-family:D,Arial,sans-serif;font-size:10.5pt;color:#1a1a1a;line-height:1.45}}
.hd{{background:#0b4f8a;color:#fff;padding:13px 16px;border-radius:8px}}.hd h1{{margin:0;font-size:18pt}}.hd div{{font-size:10pt;opacity:.93}}
.kp{{display:flex;gap:8px;margin-top:10px;flex-wrap:wrap}}.k{{flex:1 1 30%;border:1px solid #d5dde8;border-radius:8px;padding:7px 10px}}.k .a{{font-size:9pt;color:#555}}.k .b{{font-size:13.5pt;font-weight:700}}
h2{{font-size:13pt;color:#0b4f8a;margin:14px 0 5px;border-bottom:2px solid #0b4f8a;padding-bottom:2px}}table{{width:100%;border-collapse:collapse;margin-top:4px}}
th{{background:#eef3fa;font-size:9pt;padding:5px;border:1px solid #d5dde8;text-align:right}}td{{padding:4px 6px;border:1px solid #e1e6ee;text-align:right}}td.l,th.l{{text-align:left}}
.red{{color:#b42318;font-weight:700}}.grn{{color:#067647;font-weight:700}}tr.tot td{{background:#eef3fa;font-weight:700}}
.box{{margin-top:8px;padding:8px 12px;border-left:4px solid #0b4f8a;background:#f3f7fc}}.warn{{border-left-color:#e0a100;background:#fff8e6}}.bad{{border-left-color:#b42318;background:#fff1f0}}
.pb{{page-break-before:always}}.two{{display:flex;gap:12px}}.two>div{{flex:1}}.sm td,.sm th{{font-size:9pt;padding:3px 5px}}
.ft{{margin-top:16px;font-size:9pt;display:flex;justify-content:space-between;color:#444}}"""

sys.argv_bak=sys.argv; sys.argv=['x',OLD,REG]
import importlib.util; _sp=importlib.util.spec_from_file_location('j31','/home/claude/scripts/jul31_paid.py'); _m=importlib.util.module_from_spec(_sp); _sp.loader.exec_module(_m)
J=list(_m.main_rows()); J.sort(key=lambda z:-z[2]); sys.argv=sys.argv_bak
jrow=''.join(f"<tr><td class=l>{z[0]}{' (रिकॉर्ड)' if z[5] else ''}</td><td>{ind(z[1])}</td><td><b>{ind(z[2])}</b></td><td class={'red' if z[3]>0 else 'grn'}>{ind(z[3])}</td></tr>" for z in J)
J1,J2,J3=sum(z[1] for z in J),sum(z[2] for z in J),sum(z[3] for z in J)
import subprocess
yl=''.join(f"<tr><td class=l>{y[0]}{' (अप्रैल–जुलाई)' if y[0]=='2026-27' else (' (जुलाई से)' if y[0]=='2020-21' else '')}</td><td>{L(y[3])}</td><td class={cl(y[5])}>{L(y[5])}</td><td>{L(y[6]+y[7])}</td><td>{L(y[8])}</td><td class={cl(y[9])}><b>{L(y[9])}</b></td></tr>" for y in oyrs)
yl+=f"<tr><td class=l>2026-27 (अगस्त–{UPTO[:2]} दिसंबर)</td><td>{L(NS)}</td><td class={cl(NG)}>{L(NG)}</td><td>{L(NE+NSF)}</td><td>{L(NI)}</td><td class={cl(NOP)}><b>{L(NOP)}</b></td></tr>"
yl+=f"<tr class=tot><td class=l>कुल (जुलाई 2020 से)</td><td>{L(TS)}</td><td>{L(TG)}</td><td>{L(TE+TSF)}</td><td>{L(TI)}</td><td class={cl(TN)}>{L(TN)}</td></tr>"
OPAY=3182191-5000+8660+28000-500; CASH=39040; EDFS=48743; BRIDGE=76637
MSB,HSB=max(MSL-1150,0),max(HSL-1200,0); STKB=MSB*106.92+HSB*102.13; CCU=3000000-SBI
OWNL=OWN_NET if OWN_NET>0 else -OWN_NET
HAI=CASH+EDFS+SBI+STKB+TRANS; LENA=OWNL+CUR+OLDU+BRIDGE+(DOO if DOO>0 else 0); DENA=OPAY+(-HPCL if HPCL<0 else 0)+CCU+(-DOO if DOO<0 else 0)
card=lambda t,v,c='': f"<div class=cd><div class=ct>{t}</div><div class='cv {c}'>{v}</div></div>"
H=f"""<div class=hd><h1>वंशीधर पेट्रोलियम, HPCL पंसा – एक नज़र में पूरा हिसाब</h1><div>जुलाई 2020 से {UPTO} तक · मालिक: श्री अश्विनी कुमार सिंह · तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर)</div></div>
<div class=g4>{card('कुल बिक्री (6.5 साल)',L(TS))}{card('बिका तेल','%s L'%ind((OT[1] or 0)+(OT[2] or 0)+nms+nhsd))}{card('कुल मुनाफ़ा (Gross)',L(TG),'grn')}{card('खर्च + स्टाफ़ + ब्याज',L(TE+TSF+TI),'red')}</div>
<div class=g4>{card('शुद्ध नतीजा (6.5 साल)',L(TN),cl(TN))}{card('अगस्त 2026 से मुनाफ़ा',L(NOP),cl(NOP))}{card('दूसरी पार्टियों को लौटाना',L(OPAY),'red')}{card('HPCL को देना',L(-HPCL) if HPCL<0 else L(HPCL),'red' if HPCL<0 else 'grn')}</div>
<div class=box><b>सीधी बात:</b> 6.5 साल में पंप ने {L(TS)} का तेल बेचा और {L(TG)} कमाया। पर खर्च ({L(TE)}), स्टाफ़ ({L(TSF)}) और बैंक ब्याज ({L(TI)}) इससे ज़्यादा रहे, इसलिए कुल <b class=red>{L(TN)}</b> का घाटा है। अगस्त 2026 से नया हिसाब <b class={cl(NOP)}>{L(NOP)}</b> {"मुनाफ़े" if NOP>=0 else "घाटे"} में है।</div>
<h2>पूरा हिसाब: कितना है, कितना लेना, कितना देना ({UPTO})</h2><table><tr><th class=l>भाग</th><th class=l>क्या-क्या</th><th>रकम</th></tr>
<tr><td class=l><b>कितना है</b></td><td class=l>कैश {L(CASH)} + EDFS {L(EDFS)} + SBI CC में बचा {L(SBI)} + बेचने लायक तेल {ind(MSB+HSB)} L ({L(STKB)})</td><td class=grn><b>{L(HAI)}</b></td></tr>
<tr><td class=l><b>कितना लेना है</b></td><td class=l>मालिक पर बाकी {L(OWNL)} + चालू उधार {L(CUR)} + डुआर्स ब्रिज लेबर {L(BRIDGE)} + पुराना उधार 2021 {L(OLDU)}</td><td class=grn><b>{L(LENA)}</b></td></tr>
<tr><td class=l><b>कितना देना है</b></td><td class=l>दूसरी पार्टियाँ {L(OPAY)} + HPCL {L(-HPCL) if HPCL<0 else '₹0'} + SBI CC लोन (इस्तेमाल हुआ) {L(CCU)} + डुआर्स डीज़ल एडवांस {L(-DOO) if DOO<0 else '₹0'}</td><td class=red><b>{L(DENA)}</b></td></tr>
<tr class=tot><td class=l colspan=2>पंप की असली स्थिति (है + लेना − देना)</td><td class={cl(HAI+LENA-DENA)}><b>{L(HAI+LENA-DENA)}</b></td></tr></table>
<h2>1. साल-दर-साल</h2><table><tr><th class=l>साल</th><th>बिक्री</th><th>मुनाफ़ा (Gross)</th><th>खर्च + स्टाफ़</th><th>ब्याज</th><th>शुद्ध</th></tr>{yl}</table>
<div style='display:flex;gap:10px'><div style='flex:1'>
<h2>2. पंप को किसका कितना देना है</h2><table><tr><th class=l>किसको</th><th>रकम</th></tr>
<tr><td class=l>दूसरी पार्टियाँ (उपेन्द्र, चंदन, छोटू, गुड्डू आदि 13)</td><td class=red>{L(OPAY)}</td></tr>
<tr><td class=l>HPCL (HP Pay घटाकर)</td><td class=red>{L(-HPCL) if HPCL<0 else '0'}</td></tr>
<tr><td class=l>SBI CC लोन (₹30 लाख में से इस्तेमाल)</td><td class=red>{L(CCU)}</td></tr>
<tr><td class=l>डुआर्स – डीज़ल एडवांस</td><td class=red>{L(-DOO) if DOO<0 else '₹0'}</td></tr><tr><td class=l>रतनचंद मेहता (दूसरी पार्टियों में शामिल)</td><td class=red>₹8,660</td></tr></table></div><div style='flex:1'>
<h2>3. पंप को किससे कितना लेना है</h2><table><tr><th class=l>किससे</th><th>रकम</th></tr>
<tr><td class=l>मालिक पर बाकी (2020 से कुल)</td><td class=grn>{L(OWN_NET) if OWN_NET>0 else L(-OWN_NET)}</td></tr>
<tr><td class=l>उधार – चालू ग्राहक</td><td class=grn>{L(CUR)}</td></tr><tr><td class=l>डुआर्स – ब्रिज लेबर</td><td class=grn>{L(BRIDGE)}</td></tr>
<tr><td class=l>पुराना उधार (2021)</td><td class=grn>{L(OLDU)}</td></tr>
<tr><td class=l>दूसरी पार्टियाँ</td><td class=grn>₹0</td></tr></table></div></div>
<h2>4. आज पंप के पास क्या है ({UPTO})</h2><table><tr><th class=l>चीज़</th><th>रकम / लीटर</th><th class=l>नोट</th></tr>
<tr><td class=l>पेट्रोल स्टॉक</td><td>{MSL:,.0f} L</td><td class=l>आज शाम, किताब से</td></tr>
<tr><td class=l>डीज़ल स्टॉक</td><td>{HSL:,.0f} L</td><td class=l>आज शाम, किताब से</td></tr>
<tr><td class=l>स्टॉक की कीमत (बेचने के रेट पर)</td><td>{L(MSL*106.92+HSL*102.13)}</td><td class=l>टैंक का न्यूनतम छोड़कर {L(STKB)}</td></tr>
<tr><td class=l>SBI CC में बचा (रजिस्टर)</td><td>{L(SBI)}</td><td class=l>आज का UPI और कैश जमा मिलाकर</td></tr>
<tr><td class=l>हाथ में कैश</td><td>{L(CASH)}</td><td class=l>22-Dec रात गिना हुआ</td></tr>
<tr><td class=l>पुराना EDFS खाता</td><td>{L(EDFS)}</td><td class=l>CC में ट्रांसफ़र करना है</td></tr></table>
<div class="box warn"><b>ज़रूरी:</b> (1) SBI CC, SBI 06174 और HPCL – तीनों बैंक/HPCL स्टेटमेंट से पूरा मिलान (24-Dec)। (2) HPCL को ₹9.19 लाख + ₹3 लाख एडवांस देकर डीज़ल टैंकर मँगवाएँ – डीज़ल सिर्फ़ ~2 दिन का। (3) डुआर्स से लेना: रोड ₹13,570 + ब्रिज लेबर ₹76,637। (4) छोटू सिंह ₹2,51,950 और रतनचंद मेहता ₹8,660 लौटाना है।</div>
<div class=ft><span>स्रोत: HPCL Reports (2020–जुलाई 2026) + रजिस्टर (अगस्त 2026 से) · {UPTO}</span><span>मैनेजर: ________ &nbsp; मालिक: ________</span></div>"""
EXTRA=".g4{display:flex;gap:6px;margin:6px 0}.cd{flex:1;border:1px solid #ccd;border-radius:6px;padding:6px}.ct{font-size:10px;color:#555}.cv{font-size:16px;font-weight:700}"
html=f"<html><head><meta charset=utf-8><style>{CSS}{EXTRA} body{{font-size:10.5px}} td,th{{padding:2px 5px !important}} h2{{margin:7px 0 3px !important;font-size:13px}}</style></head><body>{H}</body></html>"
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch(); pg=b.new_page(); pg.set_content(html); pg.wait_for_timeout(500)
    pg.pdf(path=OUT, format="A4", print_background=True, margin=dict(top='10mm',bottom='10mm',left='9mm',right='9mm')); b.close()
print('ok',TS,TN,OWN_NET,NOP,CUR,OLDU,DOO,HPCL,SBI)
