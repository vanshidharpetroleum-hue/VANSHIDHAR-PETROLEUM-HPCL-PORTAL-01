"""Ek party ka date-wise khata PDF. python tools/gen_party_ledger.py <recalc Register> "<NAAM>" <out.pdf>"""
import sys,base64,openpyxl,datetime
REG,NAME,OUT=sys.argv[1],sys.argv[2],sys.argv[3]
ws=openpyxl.load_workbook(REG,data_only=True)['Party Credit Accounts']
rows=[[ws.cell(r,c).value for c in range(1,8)] for r in range(3,ws.max_row+1) if str(ws.cell(r,2).value).strip().upper()==NAME.upper()]
rows.sort(key=lambda x:x[0])
def ind(n):
    n=round(n or 0); s='-' if n<0 else ''; n=abs(n); t=str(n)
    if len(t)>3: h=t[:-3]; t=','.join([h[max(0,i-2):i] for i in range(len(h),0,-2)][::-1])+','+t[-3:]
    return s+t
F='/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2'
ff=''.join("@font-face{font-family:NSD;font-weight:%s;src:url(data:font/woff2;base64,%s)}"%(w,base64.b64encode(open(F%w,'rb').read()).decode()) for w in (400,700))
bal=0; tr=''; tc=td=0
for i,(d,b,c,cr,dr,f,g) in enumerate(rows,1):
    cr=cr or 0; dr=dr or 0; bal+=cr-dr; tc+=cr; td+=dr
    st=f"<span class=grn>Ravish ka pump par {ind(bal)}</span>" if bal>0 else (f"<span class=red>Pump ka Ravish par {ind(-bal)}</span>" if bal<0 else "0 (barabar)")
    tr+=f"<tr><td>{i}</td><td>{d:%d-%m-%Y}</td><td style='text-align:left'>{c}</td><td>{ind(cr) if cr else '-'}</td><td>{ind(dr) if dr else '-'}</td><td>{st}</td></tr>"
assert abs(bal-(rows[-1][5] or 0))<1, (bal,rows[-1][5])
res=f"Ravish Singh se pump ko <b>₹{ind(-bal)} lena</b> hai" if bal<0 else f"Pump ko Ravish Singh ko <b>₹{ind(bal)} dena</b> hai"
H=f"""<!doctype html><html><head><meta charset=utf-8><style>{ff}
body{{font-family:NSD,Arial,sans-serif;color:#172033;font-size:13px;margin:0}}.p{{padding:22px 28px}}
.hd{{background:#0b4f91;color:#fff;border-radius:12px;padding:16px 20px}}.hd h1{{margin:0;font-size:22px}}.hd div{{font-size:13px;opacity:.92;margin-top:3px}}
table{{width:100%;border-collapse:collapse;margin-top:14px;font-size:12.5px}}th,td{{border:1px solid #d5deea;padding:6px 8px;text-align:right}}th{{background:#eef3f9}}td:nth-child(2),th:nth-child(2){{text-align:center;white-space:nowrap}}
tr.t td{{font-weight:bold;background:#f2f5f9}}.red{{color:#b42318;font-weight:bold}}.grn{{color:#11793a;font-weight:bold}}
.box{{border-left:4px solid #e08a00;background:#fff8ec;padding:10px 14px;margin-top:14px;border-radius:4px;font-size:14px}}.note{{font-size:11.5px;color:#4a5568;margin-top:8px}}
.ft{{margin-top:40px;font-size:12px;display:flex;justify-content:space-between}}</style></head><body><div class=p>
<div class=hd><h1>रविश सिंह – खाता (Ravish Singh Ledger)</h1><div>वंशीधर पेट्रोलियम, HPCL पंसा · तारीख़-वार हिसाब · {rows[0][0]:%d-%m-%Y} से {rows[-1][0]:%d-%m-%Y} तक</div></div>
<table><tr><th>#</th><th>तारीख़</th><th>विवरण</th><th>Ravish से मिला (₹)</th><th>Ravish को दिया (₹)</th><th>बाक़ी</th></tr>{tr}
<tr class=t><td></td><td></td><td style='text-align:left'>कुल</td><td>{ind(tc)}</td><td>{ind(td)}</td><td class={'red' if bal<0 else 'grn'}>{ind(bal)}</td></tr></table>
<div class=box>कुल मिला: ₹{ind(tc)} · कुल दिया: ₹{ind(td)}<br><b>नतीजा:</b> {res}।</div>
<div class=note>स्रोत: रजिस्टर "Party Credit Accounts" शीट। 13-Nov की ₹39,700 एंट्री = 4-Nov को रविश सिंह ने SBI CC खाते में ₹40,000 डाले (13-Nov तक बाक़ी)। 30-Nov और 1-Dec का पुराना कैश अलग लिखा है।</div>
<div class=ft><span>तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर) · {datetime.date.today():%d-%m-%Y}</span><span>रविश सिंह हस्ताक्षर: ____________</span></div>
</div></body></html>"""
open('/home/claude/ravish/ledger.html','w').write(H)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch(); pg=b.new_page(); pg.goto('file:///home/claude/ravish/ledger.html'); pg.wait_for_timeout(600)
    pg.pdf(path=OUT,format='A4',print_background=True,margin={'top':'8mm','bottom':'8mm','left':'5mm','right':'5mm'}); b.close()
print('ok',len(rows),bal)
