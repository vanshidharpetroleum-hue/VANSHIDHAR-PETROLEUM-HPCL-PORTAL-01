import re,openpyxl,datetime,sys
from playwright.sync_api import sync_playwright
REG,NAME,TITLE,OUT=sys.argv[1:5]
w=openpyxl.load_workbook(REG,data_only=True);s=w['Credit Sales']
kul=max(r for r in range(3,s.max_row+1) if str(s.cell(r,2).value).strip().upper()=='KUL BAAKI')
def ind(v):
  n=str(int(round(abs(v))));h=n[-3:];r=n[:-3]
  while len(r)>2:h=r[-2:]+','+h;r=r[:-2]
  return ('−' if v<0 else '')+(r+','+h if r else h)
rows='';last=0;TD=TE=0
for r in range(3,kul):
  if str(s.cell(r,2).value).strip()==NAME and s.cell(r,7).value!='Radd':
    a=s.cell(r,1).value
    d=a.strftime('%d-%m-%Y') if isinstance(a,datetime.datetime) else ((datetime.datetime(1899,12,30)+datetime.timedelta(days=int(a))).strftime('%d-%m-%Y') if isinstance(a,(int,float)) else str(a or ''))
    D,E,F=s.cell(r,4).value or 0,s.cell(r,5).value or 0,s.cell(r,6).value;last=F;TD+=D;TE+=E
    rows+=f"<tr><td>{d}</td><td class=l>{s.cell(r,3).value or ''}</td><td>{ind(D) if D else ''}</td><td>{ind(E) if E else ''}</td><td><b>{ind(F)}</b></td></tr>"
rows+=f"<tr class=t><td></td><td class=l>कुल</td><td>{ind(TD)}</td><td>{ind(TE)}</td><td>{ind(last)}</td></tr>"
h=f"""<html><head><meta charset=utf-8><style>@page{{size:A4;margin:12mm}}body{{font-family:'Noto Sans Devanagari',sans-serif;font-size:12px}}.hd{{background:#0b3c8c;color:#fff;padding:9px;border-radius:8px;text-align:center}}.hd h1{{margin:0;font-size:21px}}table{{width:100%;border-collapse:collapse;margin-top:10px}}td,th{{border:1px solid #999;padding:5px;text-align:right}}th{{background:#dfe8f7;text-align:center}}.l{{text-align:left}}.t td{{font-weight:800;background:#fff3c4}}.b{{margin:14px 0;border:3px solid #b3121d;border-radius:10px;padding:10px;text-align:center;font-size:20px;font-weight:800;color:#b3121d}}</style></head><body>
<div class=hd><h1>वंशीधर पेट्रोलियम – HPCL पंसा</h1>{TITLE}</div>
<table><tr><th>तारीख</th><th>विवरण</th><th>उधार (तेल/कैश) ₹</th><th>जमा ₹</th><th>बाकी ₹</th></tr>{rows}</table>
<div class=b>{'लेना बाकी' if last>=0 else 'पंप को देना'}: ₹{ind(abs(last))}</div>
<p style="margin-top:30px">मैनेजर हस्ताक्षर: ______________ &nbsp;&nbsp;&nbsp; पार्टी हस्ताक्षर: ______________</p></body></html>"""
open('/tmp/pk.html','w').write(h);print(last)
with sync_playwright() as p:
  b=p.chromium.launch();g=b.new_page();g.goto('file:///tmp/pk.html');g.pdf(path=OUT,format='A4',print_background=True);b.close()
