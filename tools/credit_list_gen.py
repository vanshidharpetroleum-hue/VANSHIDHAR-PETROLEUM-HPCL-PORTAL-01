import re,openpyxl,datetime,sys
from playwright.sync_api import sync_playwright
REG,ASOF,DAY=sys.argv[1],sys.argv[2],int(sys.argv[3])
w=openpyxl.load_workbook(REG,data_only=True);s=w['Credit Sales']
kul=max(r for r in range(3,s.max_row+1) if str(s.cell(r,2).value).strip().upper()=='KUL BAAKI')
def ind(v):
  n=str(int(round(abs(v))));h=n[-3:];r=n[:-3]
  while len(r)>2:h=r[-2:]+','+h;r=r[:-2]
  return ('−' if v<0 else '')+(r+','+h if r else h)
last={}
for r in range(3,kul):
  b=s.cell(r,2).value;f=s.cell(r,6).value
  if s.cell(r,7).value=='Radd':continue
  if b and isinstance(f,(int,float)): last[b.strip()]=f
it=[(k,v) for k,v in last.items() if abs(v)>0.5]
pos=sorted([x for x in it if x[1]>0],key=lambda x:-x[1]);neg=sorted([x for x in it if x[1]<0],key=lambda x:x[1])
old={'Tutu Singh Japla':'(2021 पुराना 1,50,000)','Roushan Singh Bihra':'(2021 पुराना 20,000)'}
P=sum(v for k,v in pos);N=-sum(v for k,v in neg)
rows=''.join(f"<tr><td>{i+1}</td><td class=l>{k} <small>{old.get(k,'')}</small></td><td>{ind(v)}</td></tr>" for i,(k,v) in enumerate(pos))
rows2=''.join(f"<tr><td>{i+1}</td><td class=l>{k}</td><td>{ind(-v)}</td></tr>" for i,(k,v) in enumerate(neg))
t4='';i=0
for r in range(3,kul):
  a=s.cell(r,1).value
  d=a.date() if isinstance(a,datetime.datetime) else ((datetime.datetime(1899,12,30)+datetime.timedelta(days=int(a))).date() if isinstance(a,(int,float)) else None)
  if d==(datetime.datetime(1899,12,30)+datetime.timedelta(days=DAY)).date() and s.cell(r,7).value not in('Radd','Shift') and 'bhai Nirmal' not in str(s.cell(r,3).value):
    i+=1;D=s.cell(r,4).value or 0;E=s.cell(r,5).value or 0
    t4+=f"<tr><td>{i}</td><td class=l>{s.cell(r,2).value}</td><td class=l>{s.cell(r,3).value}</td><td>{ind(D) if D else ''}</td><td>{ind(E) if E else ''}</td></tr>"
dd=(datetime.datetime(1899,12,30)+datetime.timedelta(days=DAY)).strftime('%d-%m-%Y')
h=f"""<html><head><meta charset=utf-8><style>@page{{size:A4;margin:12mm}}body{{font-family:'Noto Sans Devanagari',sans-serif;font-size:12.5px}}.hd{{background:#0b3c8c;color:#fff;padding:9px;border-radius:8px;text-align:center}}.hd h1{{margin:0;font-size:21px}}h3{{color:#0b3c8c;border-bottom:2px solid #e31e24;margin:12px 0 5px}}table{{width:100%;border-collapse:collapse}}td,th{{border:1px solid #999;padding:4px 6px;text-align:right}}th{{background:#dfe8f7;text-align:center}}td:first-child{{text-align:center;width:30px}}.l{{text-align:left}}.t td{{font-weight:800;background:#fff3c4}}small{{color:#b3121d}}</style></head><body>
<div class=hd><h1>वंशीधर पेट्रोलियम – HPCL पंसा</h1>उधार (क्रेडिट सेल) – पार्टीवार बाकी लिस्ट · {ASOF}</div>
<h3>A. पंप को लेना है (ग्राहकों पर उधार) – {len(pos)} पार्टी</h3><table><tr><th>#</th><th>नाम</th><th>बाकी ₹</th></tr>{rows}<tr class=t><td></td><td class=l>कुल लेना</td><td>{ind(P)}</td></tr></table>
<h3>B. पंप को देना है (एडवांस) – {len(neg)} पार्टी</h3><table><tr><th>#</th><th>नाम</th><th>₹</th></tr>{rows2}<tr class=t><td></td><td class=l>कुल देना</td><td>{ind(N)}</td></tr></table>
<h3>C. सार</h3><table><tr><td class=l>कुल लेना (A)</td><td>{ind(P)}</td></tr><tr><td class=l>घटाएँ: पंप को देना (B)</td><td>−{ind(N)}</td></tr><tr><td class=l>शुद्ध उधार</td><td>{ind(P-N)}</td></tr><tr><td class=l>घटाएँ: 2021 पुराना (टुटू + रौशन)</td><td>−1,70,000</td></tr><tr class=t><td class=l>चालू उधार (रजिस्टर KUL BAAKI)</td><td>{ind(P-N-170000)}</td></tr></table>
<h3>D. आज ({dd}) की उधार / जमा एंट्री</h3><table><tr><th>#</th><th>नाम</th><th>विवरण</th><th>उधार ₹</th><th>जमा ₹</th></tr>{t4}</table>
<p style="margin-top:22px">मैनेजर हस्ताक्षर: ______________ &nbsp;&nbsp;&nbsp; मालिक हस्ताक्षर: ______________</p></body></html>"""
open('credit_list02.html','w').write(h);print(len(pos),len(neg),round(P),round(N),round(P-N-170000),i,round(s.cell(kul,6).value))
with sync_playwright() as p:
  b=p.chromium.launch();g=b.new_page();g.goto('file:///home/claude/hr/credit_list02.html');g.pdf(path='/home/claude/hr/Credit_Sales_Baki_List.pdf',format='A4',print_background=True);b.close()
