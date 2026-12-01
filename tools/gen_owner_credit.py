"""Owner credit (malik ne pump me dala) ka entry-wise PDF. python tools/gen_owner_credit.py <ledgers.json> <out.pdf>"""
import sys,json,base64,collections,datetime
L=json.load(open(sys.argv[1])); OUT=sys.argv[2]
rows=next(x for x in L if x['title']=='Owner credit (pump me aaya)')['rows']
def ind(n):
    n=round(n or 0); s='-' if n<0 else ''; n=abs(n); t=str(n)
    if len(t)>3: h=t[:-3]; t=','.join([h[max(0,i-2):i] for i in range(len(h),0,-2)][::-1])+','+t[-3:]
    return s+t
ALIAS={'BASANT SINGH':'Gudu Singh (Basant Singh)','GUDU SINGH':'Gudu Singh (Basant Singh)'}
NM=lambda n: ALIAS.get(str(n).strip().upper(), str(n).title() if str(n).isupper() else str(n))
def fy(d): y,m=int(d[:4]),int(d[5:7]); return f"{y}-{str(y+1)[2:]}" if m>=4 else f"{y-1}-{str(y)[2:]}"
F='/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2'
ff=''.join("@font-face{font-family:NSD;font-weight:%s;src:url(data:font/woff2;base64,%s)}"%(w,base64.b64encode(open(F%w,'rb').read()).decode()) for w in (400,700))
rows=sorted(rows,key=lambda r:r[1]); G=collections.OrderedDict(); src=collections.Counter()
for r in rows: G.setdefault(fy(r[1]),[]).append(r); src[str(r[3]).strip().upper()]+=r[4] or 0
TOT=sum(r[4] or 0 for r in rows)
summ=''.join(f"<tr><td>{k}{' (अप्रैल-जुलाई)' if k=='2026-27' else ''}</td><td>{len(v)}</td><td>{ind(sum(r[4] or 0 for r in v))}</td></tr>" for k,v in G.items())
srow=''.join(f"<tr><td style='text-align:left'>{k.title()}</td><td>{ind(v)}</td></tr>" for k,v in src.most_common(15))
det=''; n=0
for k,v in G.items():
    det+=f"<tr class=g><td colspan=6>साल {k}</td></tr>"
    for r in v:
        n+=1; d=datetime.date.fromisoformat(r[1])
        det+=f"<tr><td>{n}</td><td>{d:%d-%m-%Y}</td><td style='text-align:left'>{r[3]}</td><td style='text-align:left'>{r[2]}</td><td style='text-align:left'>{r[5]}</td><td>{ind(r[4])}</td></tr>"
    det+=f"<tr class=t><td colspan=5 style='text-align:left'>{k} कुल</td><td>{ind(sum(r[4] or 0 for r in v))}</td></tr>"
T={x['title']:x for x in L}
old=[r for r in T['Other party credit/debit (31 Jul 2026)']['rows'] if r[1] is not None]
OLDT=sum(r[3] or 0 for r in old)
orow=''.join(f"<tr><td style='text-align:left'>{NM(r[0])}</td><td>{ind(r[3])}</td><td style='text-align:left'>{'3% byaaj' if r[0] in ('CHOTU SINGH','GUDU SINGH','Moon Singh') else ''}</td></tr>" for r in sorted(old,key=lambda r:-(r[3] or 0)))
pcr=[r for r in T['Party credit accounts']['rows'] if (r[3] or 0)>0 and r[0]>'2026-08-01' and 'DOOARS' not in r[1].upper()]
pcr.sort(key=lambda r:r[0])
cash=[r for r in pcr if 'intrest' not in str(r[2]).lower() and 'hisaab clear' not in str(r[2]).lower()]; byj=[r for r in pcr if 'intrest' in str(r[2]).lower()]
CT=sum(r[3] for r in cash); BT=sum(r[3] for r in byj)
crow=''.join(f"<tr><td>{i}</td><td>{datetime.date.fromisoformat(r[0]):%d-%m-%Y}</td><td style='text-align:left'>{NM(r[1])}</td><td style='text-align:left'>{r[2]}</td><td>{ind(r[3])}</td></tr>" for i,r in enumerate(cash,1))
brow=''.join(f"<tr><td>{datetime.date.fromisoformat(r[0]):%d-%m-%Y}</td><td style='text-align:left'>{NM(r[1])}</td><td style='text-align:left'>{r[2]}</td><td>{ind(r[3])}</td></tr>" for r in byj)
last={}
for r in T['Party credit accounts']['rows']:
    if isinstance(r[5],(int,float)):
        k=r[1].strip().upper()
        if k not in last or r[0]>=last[k][0]: last[k]=(r[0],r[5])
pos=sorted([(k,v) for k,v in last.items() if v[1]>0 and 'DOOARS' not in k],key=lambda z:-z[1][1])
neg=sorted([(k,v) for k,v in last.items() if v[1]<0 and 'DOOARS' not in k],key=lambda z:z[1][1])
NT=sum(v[1] for _,v in pos); LT=sum(-v[1] for _,v in neg)
nrow=''.join(f"<tr><td style='text-align:left'>{NM(k)}</td><td>{ind(v[1])}</td><td>{datetime.date.fromisoformat(v[0]):%d-%m-%Y}</td></tr>" for k,v in pos)
lrow=''.join(f"<tr><td style='text-align:left'>{k.title()}</td><td>{ind(-v[1])}</td><td>{datetime.date.fromisoformat(v[0]):%d-%m-%Y}</td></tr>" for k,v in neg)
od_old=T['Owner debit (nikasi)']['rows']; ob=[r for r in T['Owner personal book']['rows'] if (r[4] or 0)>0 and 'subtotal' not in str(r[2]).lower()]
ODY=collections.OrderedDict()
for r in od_old: ODY[fy(r[1])]=ODY.get(fy(r[1]),0)+(r[3] or 0)
ODO=sum(ODY.values()); OBT=sum(r[4] for r in ob)
odrow=''.join(f"<tr><td>{k}{' (अप्रैल-जुलाई)' if k=='2026-27' else ''}</td><td>{ind(v)}</td></tr>" for k,v in ODY.items())
obrow=''.join(f"<tr><td>{i}</td><td>{datetime.date.fromisoformat(r[0]):%d-%m-%Y}</td><td style='text-align:left'>{r[2]}</td><td>{ind(r[4])}</td></tr>" for i,r in enumerate(sorted(ob,key=lambda r:r[0]),1))
pt_old=sorted(T['Owner se other party transfer']['rows'],key=lambda r:r[1]); PTO=sum(r[4] or 0 for r in pt_old)
ptrow=''.join(f"<tr><td>{i}</td><td>{datetime.date.fromisoformat(r[1]):%d-%m-%Y}</td><td style='text-align:left'>{NM(r[3])}</td><td style='text-align:left'>{r[2]}</td><td>{ind(r[4])}</td></tr>" for i,r in enumerate(pt_old,1))
pdb=sorted([r for r in T['Party credit accounts']['rows'] if (r[4] or 0)>0 and r[0]>='2026-08-01' and 'DOOARS' not in r[1].upper()],key=lambda r:r[0]); PDN=sum(r[4] for r in pdb)
pdrow=''.join(f"<tr><td>{i}</td><td>{datetime.date.fromisoformat(r[0]):%d-%m-%Y}</td><td style='text-align:left'>{NM(r[1])}</td><td style='text-align:left'>{r[2]}</td><td>{ind(r[4])}</td></tr>" for i,r in enumerate(pdb,1))
pw={}
for r in T['Party credit accounts']['rows']:
    if r[0]>'2026-08-01' and 'DOOARS' not in r[1].upper():
        k=r[1].strip().upper(); a=pw.setdefault(k,[0,0]); a[0]+=r[3] or 0; a[1]+=r[4] or 0
pwrow=''.join(f"<tr><td style='text-align:left'>{NM(k)}</td><td>{ind(v[0])}</td><td>{ind(v[1])}</td><td>{ind(last[k][1]) if k in last else '-'}</td></tr>" for k,v in sorted(pw.items()))
edfs=sum(r[4] for r in rows if 'EDFS' in str(r[3]).upper() or 'EDFS' in str(r[2]).upper())
H=f"""<!doctype html><html><head><meta charset=utf-8><style>{ff}
body{{font-family:NSD,Arial,sans-serif;color:#172033;font-size:12px;margin:0}}.p{{padding:20px 26px}}
.hd{{background:#0b4f91;color:#fff;border-radius:12px;padding:15px 20px}}.hd h1{{margin:0;font-size:21px}}.hd div{{font-size:13px;opacity:.92;margin-top:3px}}
h2{{font-size:15px;color:#0b4f91;margin:16px 0 4px;border-bottom:2px solid #dce3ec}}
table{{width:100%;border-collapse:collapse;margin-top:6px;font-size:11.5px}}th,td{{border:1px solid #d5deea;padding:4px 6px;text-align:right}}th{{background:#eef3f9}}td:first-child{{text-align:left}}
tr{{page-break-inside:avoid}}tr.t td{{font-weight:bold;background:#f2f5f9}}tr.g td{{background:#0b4f91;color:#fff;font-weight:bold;text-align:left}}
.box{{border-left:4px solid #e08a00;background:#fff8ec;padding:8px 12px;margin-top:10px;border-radius:4px;font-size:13px}}.two{{display:grid;grid-template-columns:1fr 1fr;gap:14px}}</style></head><body><div class=p>
<div class=hd><h1>मालिक और दूसरी पार्टी का पूरा हिसाब – Credit और Debit</h1><div>वंशीधर पेट्रोलियम, HPCL पंसा · जुलाई 2020 से 30 नवंबर 2026 · कुल {len(rows)} एंट्री · कुल ₹{ind(TOT)}</div></div>
<div class=two><div><h2>साल-वार</h2><table><tr><th>साल</th><th>एंट्री</th><th>रक़म (₹)</th></tr>{summ}<tr><td>अगस्त-नवंबर 2026</td><td>0</td><td>0</td></tr><tr class=t><td>कुल</td><td>{len(rows)}</td><td>{ind(TOT)}</td></tr></table></div>
<div><h2>किसके नाम से पैसा आया (बड़े 15)</h2><table><tr><th style='text-align:left'>खाता / भेजने वाला</th><th>रक़म (₹)</th></tr>{srow}</table></div></div>
<div class=box>अगस्त 2026 के बाद रजिस्टर में मालिक के पैसा डालने की कोई एंट्री नहीं है। <b>ध्यान दें:</b> इसमें SBI EDFS लोन ₹{ind(edfs)} भी मालिक के नाम से गिना गया है – यह बैंक का लोन है; CA से पूछ लें कि इसे मालिक का पैसा माना जाए या अलग।</div>
<h2>तारीख़-वार पूरी सूची</h2><table><tr><th>#</th><th>तारीख़</th><th style='text-align:left'>खाता / भेजने वाला</th><th style='text-align:left'>विवरण</th><th style='text-align:left'>किस खाते में</th><th>रक़म (₹)</th></tr>{det}
<tr class=t><td colspan=5 style='text-align:left'>कुल योग</td><td>{ind(TOT)}</td></tr></table>
<div style="page-break-before:always"></div>
<div class=hd><h1>मालिक ने पंप से लिया (Owner Debit)</h1><div>मालिक के लिए पंप से गया पैसा · जुलाई 2020 से 30 नवंबर 2026</div></div>
<div class=two><div><h2>साल-वार (पुरानी फ़ाइल 01, {len(od_old)} एंट्री)</h2><table><tr><th>साल</th><th>रक़म (₹)</th></tr>{odrow}<tr><td>अगस्त-नवंबर 2026 (रजिस्टर)</td><td>{ind(OBT)}</td></tr><tr class=t><td>कुल</td><td>{ind(ODO+OBT)}</td></tr></table>
<div style="font-size:11px;color:#4a5568;margin-top:3px">पुरानी फ़ाइल 01 के "मालिक ने लिया" (₹3,45,75,299) में दूसरी पार्टी को दिया ₹{ind(PTO)} भी शामिल है; यहाँ सिर्फ़ मालिक का ख़ुद का ख़र्च (nikasi) दिखाया है। जुलाई 2020-जुलाई 2026 की {len(od_old)} एंट्री की पूरी सूची Excel/सॉफ़्टवेयर के "Owner debit (nikasi)" में है।</div></div></div>
<h2>अगस्त-नवंबर 2026 – मालिक ने लिया (तारीख़-वार, रजिस्टर)</h2>
<table><tr><th>#</th><th>तारीख़</th><th style='text-align:left'>विवरण</th><th>रक़म (₹)</th></tr>{obrow}<tr class=t><td colspan=3 style='text-align:left'>कुल</td><td>{ind(OBT)}</td></tr></table>
<div style="page-break-before:always"></div>
<div class=hd><h1>दूसरी पार्टी से आया पैसा (Other Party Credit)</h1><div>पार्टियों से पंप/मालिक के काम के लिए लिया गया पैसा – जो इनको लौटाना है</div></div>
<h2>भाग 1: 31 जुलाई 2026 तक पार्टियों का बाक़ी (पुरानी फ़ाइल 01)</h2>
<table><tr><th style='text-align:left'>पार्टी</th><th>31-Jul-2026 बाक़ी (₹)</th><th style='text-align:left'>शर्त</th></tr>{orow}<tr class=t><td>कुल</td><td>{ind(OLDT)}</td><td></td></tr></table>
<div style="font-size:11px;color:#4a5568;margin-top:3px">पुरानी फ़ाइल में पार्टी की हर एंट्री तारीख़-वार नहीं है, सिर्फ़ पार्टी-वार बाक़ी है। फ़ाइल 1 के अपने TOTAL और इस जोड़ में ₹41,20,000 का फ़र्क़ CA से मिलाना है।</div>
<h2>भाग 2: 1 अगस्त से 1 दिसंबर 2026 – पार्टियों से नया पैसा आया (तारीख़-वार)</h2>
<table><tr><th>#</th><th>तारीख़</th><th style='text-align:left'>पार्टी</th><th style='text-align:left'>विवरण</th><th>रक़म (₹)</th></tr>{crow}<tr class=t><td colspan=4 style='text-align:left'>कुल नया पैसा आया</td><td>{ind(CT)}</td></tr></table>
<h2>भाग 3: ब्याज जो पार्टी के खाते में जुड़ा (3%)</h2>
<table><tr><th>तारीख़</th><th style='text-align:left'>पार्टी</th><th style='text-align:left'>विवरण</th><th>रक़म (₹)</th></tr>{brow}<tr class=t><td colspan=3 style='text-align:left'>कुल ब्याज</td><td>{ind(BT)}</td></tr></table>
<div class=box>अगस्त-नवंबर में पार्टियों से <b>₹{ind(CT)}</b> नया पैसा आया और <b>₹{ind(BT)}</b> ब्याज जुड़ा – कुल <b>₹{ind(CT+BT)}</b>। (Dooars Construction का पैसा डीज़ल एडवांस है, वह इसमें नहीं – उनका ₹2,07,730 एडवांस अलग है।)</div>
<h2>भाग 4: आज (1-Dec-2026) पार्टियों का बाक़ी</h2>
<div class=two><div><b>पार्टियों को लौटाना है</b><table><tr><th style='text-align:left'>पार्टी</th><th>रक़म (₹)</th><th>आख़िरी एंट्री</th></tr>{nrow}<tr class=t><td>कुल</td><td>{ind(NT)}</td><td></td></tr></table></div>
<div><b>पार्टियों से पंप को लेना है</b><table><tr><th style='text-align:left'>पार्टी</th><th>रक़म (₹)</th><th>आख़िरी एंट्री</th></tr>{lrow}<tr class=t><td>कुल</td><td>{ind(LT)}</td><td></td></tr></table></div></div>
<div style="page-break-before:always"></div>
<div class=hd><h1>दूसरी पार्टी को दिया पैसा (Other Party Debit)</h1><div>मालिक के खाते से दूसरी पार्टियों को गया पैसा</div></div>
<h2>भाग 1: जुलाई 2020-जुलाई 2026 (पुरानी फ़ाइल 01) – {len(pt_old)} एंट्री</h2>
<table><tr><th>#</th><th>तारीख़</th><th style='text-align:left'>पार्टी</th><th style='text-align:left'>विवरण</th><th>रक़म (₹)</th></tr>{ptrow}<tr class=t><td colspan=4 style='text-align:left'>कुल</td><td>{ind(PTO)}</td></tr></table>
<h2>भाग 2: 1 अगस्त-1 दिसंबर 2026 (रजिस्टर) – {len(pdb)} एंट्री</h2>
<table><tr><th>#</th><th>तारीख़</th><th style='text-align:left'>पार्टी</th><th style='text-align:left'>विवरण</th><th>रक़म (₹)</th></tr>{pdrow}<tr class=t><td colspan=4 style='text-align:left'>कुल</td><td>{ind(PDN)}</td></tr></table>
<div class=box>मालिक का कुल लिया (ख़ुद + दूसरी पार्टी) = ₹3,50,38,933, मालिक ने डाला ₹3,77,47,269 → <b>मालिक का ₹27,08,336 पंप में ज़्यादा लगा है</b>। मैनेजर के अनुसार अगस्त-30 नवंबर का Other Party Debit ₹13,37,427 है (फ़ाइल 01 में शामिल); रजिस्टर की ऊपर वाली सूची का जोड़ ₹{ind(PDN)} है (इसमें 1-Dec, लोन वापसी और पार्टी-से-पार्टी लेन-देन भी हैं) – यह अंतर मिलाना है।</div>
<h2>भाग 3: पार्टी-वार – अगस्त से 1-Dec-2026 (मिला / दिया / आज का बाक़ी)</h2>
<table><tr><th style='text-align:left'>पार्टी</th><th>पार्टी से मिला (₹)</th><th>पार्टी को दिया (₹)</th><th>आज का बाक़ी (₹) (+ लौटाना, − लेना)</th></tr>{pwrow}</table>
<div style="margin-top:8px;font-size:11px;color:#4a5568">स्रोत: मालिक – फ़ाइल 01 (HPCL Reports) की Owner Credit शीट; पार्टी – फ़ाइल 01 और रजिस्टर की Party Credit Accounts शीट। तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर) · {datetime.date.today():%d-%m-%Y}</div>
</div></body></html>"""
open('/tmp/owner_credit.html','w').write(H)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch(); pg=b.new_page(); pg.goto('file:///tmp/owner_credit.html'); pg.wait_for_timeout(600)
    pg.pdf(path=OUT,format='A4',print_background=True,margin={'top':'8mm','bottom':'8mm','left':'5mm','right':'5mm'}); b.close()
print('ok',len(rows),TOT,OLDT,CT,BT,NT,LT,[(k,sum(r[4] or 0 for r in v)) for k,v in G.items()])
