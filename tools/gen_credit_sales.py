"""Credit Sales (udhar) - sab tareekh ka hisaab aur party-wise baaki PDF. python tools/gen_credit_sales.py <recalc Register> <out.pdf>"""
import sys,base64,datetime,collections,openpyxl,warnings; warnings.filterwarnings('ignore')
REG,OUT=sys.argv[1],sys.argv[2]
ws=openpyxl.load_workbook(REG,data_only=True)['Credit Sales']
rows=[]
for r in range(3,ws.max_row+1):
    a=[ws.cell(r,c).value for c in range(1,8)]
    if isinstance(a[0],datetime.datetime) and a[1]: rows.append(a)
rows.sort(key=lambda x:x[0])
def ind(n):
    n=round(n or 0); s='-' if n<0 else ''; n=abs(n); t=str(n)
    if len(t)>3: h=t[:-3]; t=','.join([h[max(0,i-2):i] for i in range(len(h),0,-2)][::-1])+','+t[-3:]
    return s+t
key=lambda n:' '.join(str(n).replace('Rajindra','Rajendra').split()).title()
bal=collections.OrderedDict(); last={}; det=''
for i,(d,p,v,u,pd,_,_) in enumerate(rows,1):
    k=key(p); bal[k]=bal.get(k,0)+(u or 0)-(pd or 0); last[k]=d
    det+=f"<tr><td>{i}</td><td>{d:%d-%m-%Y}</td><td class=l>{k}</td><td class=l>{v or ''}</td><td>{ind(u) if u else '-'}</td><td>{ind(pd) if pd else '-'}</td><td class={'red' if bal[k]>0 else ('grn' if bal[k]<0 else '')}>{ind(bal[k])}</td></tr>"
lena=sorted([(k,b) for k,b in bal.items() if b>0],key=lambda z:-z[1]); adv=[(k,b) for k,b in bal.items() if b<0]; clr=sorted(k for k,b in bal.items() if b==0)
LT=sum(b for _,b in lena); OLD=sum(b for k,b in lena if k in ('Tutu Singh Japla','Roushan Singh Bihra'))
lrow=''.join(f"<tr><td class=l>{k}</td><td>{ind(b)}</td><td>{last[k]:%d-%m-%Y}</td><td class=l>{'Purana (Mar-2021)' if k in ('Tutu Singh Japla','Roushan Singh Bihra') else ''}</td></tr>" for k,b in lena)
arow=''.join(f"<tr><td class=l>{k}</td><td>{ind(-b)}</td><td>{last[k]:%d-%m-%Y}</td></tr>" for k,b in adv)
F='/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2'
ff=''.join("@font-face{font-family:NSD;font-weight:%s;src:url(data:font/woff2;base64,%s)}"%(w,base64.b64encode(open(F%w,'rb').read()).decode()) for w in (400,700))
H=f"""<!doctype html><html><head><meta charset=utf-8><style>{ff}
body{{font-family:NSD,Arial,sans-serif;color:#172033;font-size:11.5px;margin:0}}.p{{padding:18px 24px}}
.hd{{background:#0b4f91;color:#fff;border-radius:12px;padding:14px 18px}}.hd h1{{margin:0;font-size:20px}}.hd div{{font-size:12.5px;opacity:.92;margin-top:3px}}
h2{{font-size:15px;color:#0b4f91;margin:14px 0 4px;border-bottom:2px solid #dce3ec}}
table{{width:100%;border-collapse:collapse;margin-top:6px}}th,td{{border:1px solid #d5deea;padding:4px 6px;text-align:right}}th{{background:#eef3f9}}td.l,th.l{{text-align:left}}tr{{page-break-inside:avoid}}
tr.t td{{font-weight:bold;background:#f2f5f9}}.red{{color:#b42318;font-weight:bold}}.grn{{color:#11793a;font-weight:bold}}
.cards{{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-top:10px}}.c{{border:1px solid #dce3ec;border-radius:10px;padding:8px 10px}}.c .lb{{font-size:11.5px;color:#5a6b82;font-weight:bold}}.c .v{{font-size:18px;font-weight:700}}
.box{{border-left:4px solid #e08a00;background:#fff8ec;padding:8px 12px;margin-top:10px;border-radius:4px;font-size:12.5px}}</style></head><body><div class=p>
<div class=hd><h1>उधार (Credit Sales) – पूरा हिसाब</h1><div>वंशीधर पेट्रोलियम, HPCL पंसा · सभी तारीख़ · {rows[0][0]:%d-%m-%Y} से {rows[-1][0]:%d-%m-%Y} तक · बनाया: {datetime.date.today():%d-%m-%Y}</div></div>
<div class=cards><div class=c><div class=lb>कुल उधार बाक़ी (लेना)</div><div class="v red">₹{ind(LT)}</div></div>
<div class=c><div class=lb>इसमें पुराना (Mar-2021)</div><div class=v>₹{ind(OLD)}</div></div>
<div class=c><div class=lb>नया उधार (2026)</div><div class=v>₹{ind(LT-OLD)}</div></div></div>
<h2>1. किससे कितना लेना है (आज का बाक़ी)</h2>
<table><tr><th class=l>ग्राहक</th><th>बाक़ी ₹</th><th>आख़िरी एंट्री</th><th class=l>नोट</th></tr>{lrow}<tr class=t><td class=l>कुल</td><td>{ind(LT)}</td><td></td><td></td></tr></table>
<h2>2. एडवांस (ग्राहक ने पहले पैसा दिया – डीज़ल देना है)</h2>
<table><tr><th class=l>ग्राहक</th><th>एडवांस ₹</th><th>आख़िरी एंट्री</th></tr>{arow}</table>
<div class=box><b>साफ़ हो गए (बाक़ी ₹0):</b> {', '.join(clr)}।<br>2-Dec-2026: राहुल कुमार (₹2,000) और राहुल सिंह रामजीता (₹500) ने उधार लौटा दिया – खाता साफ़।</div>
<h2>3. तारीख़-वार पूरी सूची</h2>
<table><tr><th>#</th><th>तारीख़</th><th class=l>ग्राहक</th><th class=l>विवरण</th><th>उधार ₹</th><th>जमा ₹</th><th>उस ग्राहक का बाक़ी</th></tr>{det}</table>
<div style="margin-top:6px;font-size:10.5px;color:#4a5568">लाल = ग्राहक से लेना, हरा (माइनस) = ग्राहक का एडवांस। स्रोत: रजिस्टर की Credit Sales शीट।</div>
</div></body></html>"""
open('/tmp/credit.html','w').write(H)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch(); pg=b.new_page(); pg.goto('file:///tmp/credit.html'); pg.wait_for_timeout(500)
    pg.pdf(path=OUT,format='A4',print_background=True,margin={'top':'8mm','bottom':'8mm','left':'5mm','right':'5mm'}); b.close()
print('ok',LT,OLD,[(k,b) for k,b in adv],len(rows))
