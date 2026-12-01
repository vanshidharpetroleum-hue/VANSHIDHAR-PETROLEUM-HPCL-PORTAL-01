"""Owner credit (malik ne pump me dala) ka entry-wise PDF. python tools/gen_owner_credit.py <ledgers.json> <out.pdf>"""
import sys,json,base64,collections,datetime
L=json.load(open(sys.argv[1])); OUT=sys.argv[2]
rows=next(x for x in L if x['title']=='Owner credit (pump me aaya)')['rows']
def ind(n):
    n=round(n or 0); s='-' if n<0 else ''; n=abs(n); t=str(n)
    if len(t)>3: h=t[:-3]; t=','.join([h[max(0,i-2):i] for i in range(len(h),0,-2)][::-1])+','+t[-3:]
    return s+t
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
edfs=sum(r[4] for r in rows if 'EDFS' in str(r[3]).upper() or 'EDFS' in str(r[2]).upper())
H=f"""<!doctype html><html><head><meta charset=utf-8><style>{ff}
body{{font-family:NSD,Arial,sans-serif;color:#172033;font-size:12px;margin:0}}.p{{padding:20px 26px}}
.hd{{background:#0b4f91;color:#fff;border-radius:12px;padding:15px 20px}}.hd h1{{margin:0;font-size:21px}}.hd div{{font-size:13px;opacity:.92;margin-top:3px}}
h2{{font-size:15px;color:#0b4f91;margin:16px 0 4px;border-bottom:2px solid #dce3ec}}
table{{width:100%;border-collapse:collapse;margin-top:6px;font-size:11.5px}}th,td{{border:1px solid #d5deea;padding:4px 6px;text-align:right}}th{{background:#eef3f9}}td:first-child{{text-align:left}}
tr{{page-break-inside:avoid}}tr.t td{{font-weight:bold;background:#f2f5f9}}tr.g td{{background:#0b4f91;color:#fff;font-weight:bold;text-align:left}}
.box{{border-left:4px solid #e08a00;background:#fff8ec;padding:8px 12px;margin-top:10px;border-radius:4px;font-size:13px}}.two{{display:grid;grid-template-columns:1fr 1fr;gap:14px}}</style></head><body><div class=p>
<div class=hd><h1>मालिक ने पंप में डाला (Owner Credit) – पूरा विवरण</h1><div>वंशीधर पेट्रोलियम, HPCL पंसा · जुलाई 2020 से 30 नवंबर 2026 · कुल {len(rows)} एंट्री · कुल ₹{ind(TOT)}</div></div>
<div class=two><div><h2>साल-वार</h2><table><tr><th>साल</th><th>एंट्री</th><th>रक़म (₹)</th></tr>{summ}<tr><td>अगस्त-नवंबर 2026</td><td>0</td><td>0</td></tr><tr class=t><td>कुल</td><td>{len(rows)}</td><td>{ind(TOT)}</td></tr></table></div>
<div><h2>किसके नाम से पैसा आया (बड़े 15)</h2><table><tr><th style='text-align:left'>खाता / भेजने वाला</th><th>रक़म (₹)</th></tr>{srow}</table></div></div>
<div class=box>अगस्त 2026 के बाद रजिस्टर में मालिक के पैसा डालने की कोई एंट्री नहीं है। <b>ध्यान दें:</b> इसमें SBI EDFS लोन ₹{ind(edfs)} भी मालिक के नाम से गिना गया है – यह बैंक का लोन है; CA से पूछ लें कि इसे मालिक का पैसा माना जाए या अलग।</div>
<h2>तारीख़-वार पूरी सूची</h2><table><tr><th>#</th><th>तारीख़</th><th style='text-align:left'>खाता / भेजने वाला</th><th style='text-align:left'>विवरण</th><th style='text-align:left'>किस खाते में</th><th>रक़म (₹)</th></tr>{det}
<tr class=t><td colspan=5 style='text-align:left'>कुल योग</td><td>{ind(TOT)}</td></tr></table>
<div style="margin-top:8px;font-size:11px;color:#4a5568">स्रोत: पुरानी फ़ाइल 01 (HPCL Reports) की Owner Credit शीट। तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर) · {datetime.date.today():%d-%m-%Y}</div>
</div></body></html>"""
open('/tmp/owner_credit.html','w').write(H)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch(); pg=b.new_page(); pg.goto('file:///tmp/owner_credit.html'); pg.wait_for_timeout(600)
    pg.pdf(path=OUT,format='A4',print_background=True,margin={'top':'8mm','bottom':'8mm','left':'5mm','right':'5mm'}); b.close()
print('ok',len(rows),TOT,edfs,[(k,sum(r[4] or 0 for r in v)) for k,v in G.items()])
