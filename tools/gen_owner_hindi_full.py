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
H = f"""<div class=hd><h1>वंशीधर पेट्रोलियम – मालिक रिपोर्ट</h1>
<div>HPCL पेट्रोल पंप, पंसा · शुरू (जुलाई 2020) से {UPTO} तक का पूरा हिसाब · श्री अश्विनी कुमार सिंह जी के लिए · तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर)</div></div>

<h2>1. एक नज़र में – पंप ने अब तक क्या किया</h2>
<div class=kp>
<div class=k><div class=a>कुल बिक्री (तेल बेचा)</div><div class=b>{L(TS)}</div></div>
<div class=k><div class=a>कुल खरीद (HPCL से तेल लिया)</div><div class=b>{L(TP)}</div></div>
<div class=k><div class=a>सकल मुनाफ़ा (बिक्री − तेल की लागत)</div><div class=b class=grn>{L(TG)}</div></div>
<div class=k><div class=a>पंप खर्च</div><div class=b>{L(TE)}</div></div>
<div class=k><div class=a>स्टाफ़ पेमेंट</div><div class=b>{L(TSF)}</div></div>
<div class=k><div class=a>ब्याज (HPCL + बैंक)</div><div class=b>{L(TI)}</div></div>
</div>
<div class="box bad" style="font-size:11.5pt"><b>नतीजा: अब तक कुल {L(TN)} का शुद्ध घाटा।</b><br>
आसान भाषा में – तेल बेचकर {L(TG)} बचे, लेकिन पंप खर्च {L(TE)} + स्टाफ़ {L(TSF)} + ब्याज {L(TI)} = {L(TE+TSF+TI)} लगा। यानी खर्च, कमाई से ज़्यादा रहा। सबसे बड़ा बोझ <b>ब्याज</b> है।</div>
<table><tr><th class=l>चीज़</th><th>जुलाई 2020 – जुलाई 2026</th><th>अगस्त 2026 – {UPTO}</th><th>कुल</th></tr>
<tr><td class=l>डीज़ल बिक्री (लीटर)</td><td>{ind(OT[1])}</td><td>{ind(nhsd)}</td><td>{ind(OT[1]+nhsd)}</td></tr>
<tr><td class=l>पेट्रोल बिक्री (लीटर)</td><td>{ind(OT[2])}</td><td>{ind(nms)}</td><td>{ind(OT[2]+nms)}</td></tr>
<tr><td class=l>बिक्री (₹)</td><td>{ind(OT[3])}</td><td>{ind(NS)}</td><td><b>{ind(TS)}</b></td></tr>
<tr><td class=l>तेल खरीद (₹)</td><td>{ind(OT[4])}</td><td>{ind(NP)}</td><td><b>{ind(TP)}</b></td></tr>
<tr><td class=l>सकल मुनाफ़ा (₹)</td><td>{ind(OT[5])}</td><td>{ind(NG)}</td><td><b>{ind(TG)}</b></td></tr>
<tr><td class=l>पंप खर्च (₹)</td><td>{ind(OT[6])}</td><td>{ind(NE)}</td><td>{ind(TE)}</td></tr>
<tr><td class=l>स्टाफ़ पेमेंट (₹)</td><td>{ind(OT[7])}</td><td>{ind(NSF)}</td><td>{ind(TSF)}</td></tr>
<tr><td class=l>ब्याज (₹)</td><td>{ind(OT[8])}</td><td>{ind(NI)}</td><td>{ind(TI)}</td></tr>
<tr class=tot><td class=l>शुद्ध मुनाफ़ा / (घाटा)</td><td class=red>{ind(OT[9])}</td><td class=red>{ind(NOP)}</td><td class=red>{ind(TN)}</td></tr></table>

<h2 class=pb>1-ख. जमा-नाम (क्रेडिट-डेबिट) और बाक़ी – एक तालिका में</h2>
<table><tr><th class=l>खाता</th><th class=l>समय</th><th>क्रेडिट (पंप में आया)</th><th>डेबिट (पंप से गया)</th><th>बाक़ी</th><th class=l>मतलब</th></tr>
<tr><td class=l rowspan=3><b>मालिक</b></td><td class=l>जुलाई 2020 – जुलाई 2026</td><td>{ind(OT[10])}</td><td>{ind(OT[11])}</td><td>{ind(OT[10]-OT[11])}</td><td class=l>मालिक का पंप में लगा</td></tr>
<tr><td class=l>अगस्त – {UPTO}</td><td>0</td><td>{ind(NOD)}</td><td class=red>{ind(-NOD)}</td><td class=l>मालिक ने लिया (₹3 लाख उपेन्द्र वाला सिर्फ़ रिकॉर्ड)</td></tr>
<tr class=tot><td class=l>कुल</td><td>{ind(OWN_CR)}</td><td>{ind(OWN_DR)}</td><td>{ind(OWN_NET)}</td><td class=l>पंप में मालिक का शुद्ध पैसा</td></tr>
<tr class=tot><td class=l><b>दूसरी पार्टी</b></td><td class=l>आज (रजिस्टर, 1 अगस्त से)</td><td>{ind(OPC)}</td><td>{ind(OPD)}</td><td>{ind(PAY-REC)}</td><td class=l>पंप को लौटाना ₹{ind(PAY)} − लेना ₹{ind(REC)}</td></tr>
<tr><td class=l rowspan=4><b>उधार बिक्री</b></td><td class=l>चालू (अगस्त से)</td><td>{ind(CSW)}</td><td>{ind(CSD)}</td><td class=red>{ind(CUR)}</td><td class=l>ग्राहकों से लेना</td></tr>
<tr><td class=l>Dooars Construction</td><td>{ind(DOOW)}</td><td>{ind(DOOD)}</td><td class=red>{ind(DOO)}</td><td class=l>अलग एडवांस खाता</td></tr>
<tr><td class=l>पुराना (मार्च 2021)</td><td>0</td><td>{ind(OLDU)}</td><td class=red>{ind(OLDU)}</td><td class=l>टुटू सिंह + रौशन सिंह</td></tr>
<tr class=tot><td class=l>कुल</td><td>{ind(CSW+DOOW)}</td><td>{ind(CSD+DOOD+OLDU)}</td><td>{ind(CUR+DOO+OLDU)}</td><td class=l>कुल उधार लेना</td></tr></table>
<div class=box>उधार बिक्री में "डेबिट" = ग्राहक को उधार तेल दिया, "क्रेडिट" = ग्राहक ने पैसा लौटाया। दूसरी पार्टी में "क्रेडिट" = पार्टी से पैसा मिला, "डेबिट" = पार्टी को दिया। विवेक वर्मा, रवीश सिंह, गोलू सिंह, सूरज मेहता, जैकुश सिंह, सोनू सिंह बढ़िहा, राजन सिंह और 7 और छोटे (बराबर) खाते सिर्फ़ रिकॉर्ड में।<br><b>जुलाई 2020 – जुलाई 2026 में दूसरी पार्टी से मिला ₹{ind(OOM)} पहले से मालिक के क्रेडिट में जुड़ा है, इसलिए यहाँ अलग से नहीं दिखाया।</b></div>

<h2>2. आज की हालत ({UPTO} शाम, किताब के हिसाब से)</h2>
<table><tr><th class=l>चीज़</th><th>रक़म / मात्रा</th><th class=l>मतलब</th></tr>
<tr><td class=l>टंकी में पेट्रोल (MS)</td><td>{MSL:,.2f} L</td><td class=l>किताब के हिसाब से (17-Dec को आया टैंकर MS 4,000 L अभी नहीं जुड़ा; टैंकर के बाद असली 7,610 L)</td></tr>
<tr><td class=l>टंकी में डीज़ल (HSD)</td><td>{HSL:,.2f} L</td><td class=l>किताब के हिसाब से (17-Dec को आया टैंकर HSD 8,000 L अभी नहीं जुड़ा; टैंकर के बाद असली 8,926 L, 242 L कम)</td></tr>
<tr><td class=l>स्टॉक की क़ीमत (लागत पर)</td><td>₹{ind(NST)}</td><td class=l>टंकी में पड़ा तेल</td></tr>
<tr><td class=l>SBI CC खाते में बचा पैसा</td><td>₹{ind(SBI)}</td><td class=l>₹30 लाख की लिमिट में से। 16-Dec को बैंक स्टेटमेंट से मिलान हुआ (तब ₹454 बचा था) + 16-Dec का UPI ₹76,792 (कल बैंक में आएगा)।</td></tr>
<tr><td class=l>HPCL का बाकी</td><td>₹{ind(abs(HPCL))}</td><td class=l>{'पंप को HPCL को देना है (टैंकर का बाकी पैसा)' if HPCL<0 else 'अगला टैंकर लेने के लिए HPCL में बचा पैसा'}</td></tr>
<tr><td class=l>उधार लेना है (ग्राहक)</td><td>₹{ind(CUR+DOO)}</td><td class=l>चालू उधार ₹{ind(CUR)} + Dooars ₹{ind(DOO)}; पुराना (2021) ₹{ind(OLDU)} अलग</td></tr>
<tr><td class=l>दूसरी पार्टी को लौटाना है</td><td>₹{ind(PAY)}</td><td class=l>{len(pay)} पार्टी से पैसा लिया हुआ है</td></tr>
</table>

<h2>2-क. बैंक लोन – SBI CC (कैश क्रेडिट) ₹30 लाख</h2>
<table><tr><th class=l>बात</th><th>रक़म</th><th class=l>मतलब</th></tr>
<tr><td class=l>लोन मिला</td><td>₹30,00,000</td><td class=l>24-08-2026 को SBI हैदरनगर से, खाता 45496939063, ब्याज 9.95% सालाना</td></tr>
<tr><td class=l>अभी इस्तेमाल हो रहा (बैंक का बकाया)</td><td class=red>₹{ind(3000000-SBI)}</td><td class=l>रजिस्टर के हिसाब से (बैंक के हिसाब से ~₹24,66,688)</td></tr>
<tr><td class=l>खाते में बचा (और निकाल सकते हैं)</td><td class=grn>₹{ind(SBI)}</td><td class=l>बैंक के हिसाब से ₹5,33,312</td></tr>
<tr><td class=l>पहले दिन का इस्तेमाल</td><td>₹18,31,865</td><td class=l>HPCL को ₹9,00,000 (RTGS) + EDFS खाते में ₹9,00,000 + CGTMSE ₹17,705 + प्रोसेसिंग चार्ज ₹14,160</td></tr>
<tr><td class=l>लोन पर ब्याज अब तक</td><td>₹{ind(3992+13424+16565+21834)}</td><td class=l>अगस्त ₹3,992 + सितंबर ₹13,424+₹16,565 + अक्टूबर ₹21,834; नवंबर (~₹20,907) अभी जुड़ना बाक़ी</td></tr></table>
<div class="box warn">यह लोन पंप का है, मालिक का पैसा नहीं। रोज़ की ऑनलाइन (UPI) बिक्री इसी खाते में आती है और HPCL टैंकर का पेमेंट इसी से जाता है। हर महीने ~₹20,000 ब्याज लगता है – CC में जितना ज़्यादा पैसा पड़ा रहेगा, ब्याज उतना कम।</div>

<h2 class=pb>3. साल-दर-साल हिसाब (वित्त वर्ष: अप्रैल से मार्च)</h2>
<table><tr><th class=l>साल</th><th>बिक्री</th><th>तेल खरीद</th><th>सकल मुनाफ़ा</th><th>खर्च + स्टाफ़</th><th>ब्याज</th><th>शुद्ध मुनाफ़ा/(घाटा)</th></tr>{yrows}</table>
<div class=box>सबसे अच्छे साल 2021-22 (+₹12.35 लाख) और 2024-25 (+₹7.16 लाख) रहे। सबसे ख़राब 2020-21 (पहला साल, −₹55.06 लाख)। 2026-27 के अप्रैल–जुलाई में बड़ा मुनाफ़ा पुराने स्टॉक/खरीद के हिसाब की वजह से दिखता है।</div>

<h2>4. अगस्त 2026 से महीने-दर-महीने (रजिस्टर)</h2>
<table><tr><th class=l>महीना</th><th>बिक्री</th><th>तेल खरीद</th><th>सकल मुनाफ़ा</th><th>पंप खर्च</th><th>स्टाफ़</th><th>चालू मुनाफ़ा/(घाटा)</th><th>मालिक ने लिया</th></tr>{mrows}
<tr class=tot><td class=l>कुल</td><td>{ind(NS)}</td><td>{ind(NP)}</td><td>{ind(NG)}</td><td>{ind(NE)}</td><td>{ind(NSF)}</td><td>{ind(NOP)}</td><td>{ind(NOD)}</td></tr></table>
<div class="box warn">"चालू मुनाफ़ा" में ब्याज भी घटा है (अगस्त ₹35,852, सितंबर ₹13,424, अक्टूबर ₹38,399)। नवंबर का बैंक ब्याज (~₹20,907) अभी नहीं जुड़ा। अक्टूबर में घाटा ज़्यादा इसलिए कि उस महीने ब्याज और खर्च दोनों ज़्यादा थे।</div>

<h2>5. मालिक का पैसा (अश्विनी कुमार सिंह जी)</h2>
<table><tr><th class=l>साल</th><th>मालिक ने पंप में डाला (क्रेडिट)</th><th>मालिक ने पंप से लिया (डेबिट)</th><th>शुद्ध</th></tr>{orow}</table>
<div class=box><b>मतलब:</b> शुरू से अब तक मालिक ने पंप में {L(OWN_CR)} डाले और {L(OWN_DR)} लिए। यानी <b>पंप में मालिक का शुद्ध {L(OWN_NET)} {'लगा हुआ है' if OWN_NET>0 else 'ज़्यादा निकाला गया है'}</b>।<br>
नोट: 27-नवंबर और 2-दिसंबर को मालिक ने अपने पैसे से उपेन्द्र कुमार सिंह को जो ₹3,00,000 दिए, वह सिर्फ़ रिकॉर्ड में है – पंप के हिसाब में नहीं जोड़ा।</div>

<h2 class=pb>6. दूसरी पार्टी का हिसाब (आज का बाक़ी – रजिस्टर)</h2>
<div class=two><div><b>पंप को इन्हें लौटाना है</b><table class=sm><tr><th>#</th><th class=l>पार्टी</th><th>पार्टी से मिला</th><th>पार्टी को दिया</th><th>लौटाना</th></tr>{prow}
<tr class=tot><td></td><td class=l>कुल</td><td></td><td></td><td>{ind(PAY)}</td></tr></table></div></div>
<div class=two style="margin-top:6px"><div><b>इनसे लेना है</b><table class=sm><tr><th class=l>पार्टी</th><th>लेना</th></tr>{rrow or '<tr><td class=l>कोई नहीं</td><td>0</td></tr>'}</table></div>
<div class="box" style="margin-top:18px">अगस्त से अब तक दूसरी पार्टी को कुल <b>₹{ind(NPD)}</b> दिए गए। विवेक वर्मा, रवीश सिंह, गोलू सिंह, सूरज मेहता, सुचुन सिंह, रवि सिंह, राजेन्द्र सिंह बढ़िहा, रंजन प्रजापति, छोटू सिंह पंसा (दूसरा), निरंजन प्रजापति, गुलाम सरवर, जैकुश सिंह, सोनू सिंह बढ़िहा और राजन सिंह का खाता सिर्फ़ रिकॉर्ड के लिए है – जोड़ में नहीं। Dooars Construction का अलग एडवांस खाता है।</div></div>
<div class="box">जुलाई 2020 – जुलाई 2026 की दूसरी पार्टी का क्रेडिट (₹{ind(OOM)}) मालिक के क्रेडिट में शामिल है, इसलिए पुरानी पार्टी लिस्ट इस रिपोर्ट में अलग से नहीं जोड़ी गई।</div>

<h2>6-क. 31 जुलाई 2026 की पार्टी – अगस्त से कितना दिया</h2>
<table class=sm><tr><th class=l>पार्टी</th><th>31-07-2026 बाक़ी</th><th>अगस्त से दिया</th><th>पुराने में से बचा</th></tr>{jrow}
<tr class=tot><td class=l>कुल रक़म</td><td>₹{ind(J1)}</td><td>₹{ind(J2)}</td><td>₹{ind(J3)}</td></tr></table>
<div class=box>31 जुलाई को {len(J)} पार्टियों का बाक़ी ₹{ind(J1)} था, अगस्त से ₹{ind(J2)} दिए, पुराने में से ₹{ind(J3)} अभी बाक़ी। (SBI Loan और Dooars इसमें नहीं।)</div>

<h2 class=pb>7. उधार बिक्री – ग्राहकों से लेना है</h2>
<table class=sm><tr><th>#</th><th class=l>ग्राहक</th><th>आख़िरी लेन-देन</th><th>उधार दिया</th><th>वापस मिला</th><th>बाक़ी उधार</th></tr>{crow}
<tr class=tot><td></td><td class=l>चालू उधार कुल (अगस्त से, सब ग्राहक)</td><td></td><td>{ind(CSD)}</td><td>{ind(CSW)}</td><td>{ind(CUR)}</td></tr>
<tr><td></td><td class=l>Dooars Construction (अलग एडवांस खाता)</td><td></td><td>{ind(DOOD)}</td><td>{ind(DOOW)}</td><td>{ind(DOO)}</td></tr>
<tr><td></td><td class=l>पुराना उधार – टुटू सिंह जपला + रौशन सिंह बिहरा (मार्च 2021)</td><td></td><td>{ind(OLDU)}</td><td>0</td><td>{ind(OLDU)}</td></tr>
<tr class=tot><td></td><td class=l>सब मिलाकर लेना</td><td></td><td></td><td></td><td>{ind(CUR+DOO+OLDU)}</td></tr></table>

<h2>8. ज़रूरी बातें और सुझाव</h2>
<div class="box bad"><b>1. टैंकर:</b> 13-Dec और 16-Dec को दो टैंकर आए (हर एक ₹12,10,303)। HPCL का बाकी ~₹{abs(HPCL)/1e5:.2f} लाख देना है – रोज़ की बिक्री का पैसा HPCL भेजें।</div>
<div class="box warn"><b>2. ब्याज सबसे बड़ा नुक़सान:</b> शुरू से अब तक {L(TI)} सिर्फ़ ब्याज में गया। HPCL का उधार और CC का इस्तेमाल कम करने से सीधा फ़ायदा होगा।</div>
<div class="box warn"><b>3. उधार वसूली:</b> ग्राहकों से {L(CUR+DOO+OLDU)} लेना है, जिसमें ₹1.70 लाख 2021 से पड़ा है।</div>
<div class="box warn"><b>4. मिलान बाक़ी:</b> डीज़ल खरीद में ₹23.25 लाख का पुराना फ़र्क़, ब्याज में ₹16.74 लाख का फ़र्क़ – इनका बैंक/HPCL स्टेटमेंट से मिलान करना है।</div>
<div class=ft><span>स्रोत: HPCL Reports (जुलाई 2020–जुलाई 2026) + Register (अगस्त 2026 से) · बनाया: 17-12-2026</span><span>मैनेजर: __________ &nbsp; मालिक: __________</span></div>"""
with sync_playwright() as p:
    b = p.chromium.launch(); pg = b.new_page()
    pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{H}</body></html>", wait_until="networkidle")
    pg.pdf(path=OUT, format="A4", print_background=True); b.close()
print('ok', TS, TN, OWN_NET, PAY, REC, CUR, DOO, OLDU, nms, nhsd)
