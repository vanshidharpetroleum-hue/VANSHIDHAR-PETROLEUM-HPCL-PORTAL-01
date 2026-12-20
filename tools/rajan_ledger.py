import sys
sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/x']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
import openpyxl
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
wb=openpyxl.load_workbook('/tmp/rc36/rg16.xlsx',data_only=True)
f=lambda v:'{:,.2f}'.format(v) if v else '–'
def tab(ws):
    rows=[[c.value for c in r][:7] for r in ws.iter_rows(min_row=2) if isinstance(r[1].value,str) and r[1].value.strip().lower().startswith('rajan')]
    b=0;t='';td=tc=0
    for d,n,c,dr,cr,F,s in rows:
        dr=dr or 0;cr=cr or 0;b+=dr-cr;td+=dr;tc+=cr
        t+=f"<tr><td>{d:%d-%m-%Y}</td><td class=l>{c}</td><td>{f(dr)}</td><td>{f(cr)}</td><td><b>{f(b)}</b></td></tr>"
    return t,td,tc,b
t1,d1,c1,b1=tab(wb['Credit Sales'])
t2,d2,c2,b2=tab(wb['Party Credit Accounts'])
body=f"""{LH}<h2 style='text-align:center'>राजन सिंह का हिसाब – 20-12-2026 तक</h2>
<h3>1. उधार (तेल लिया, पंप को पैसा लेना है)</h3>
<table><tr><th>तारीख</th><th class=l>विवरण</th><th>उधार ₹</th><th>जमा ₹</th><th>बाकी ₹</th></tr>{t1}
<tr class=tot><td></td><td class=l>कुल</td><td>{f(d1)}</td><td>{f(c1)}</td><td>{f(b1)}</td></tr></table>
<h3>2. पुराना पार्टी खाता (पंप ने राजन सिंह से लिया था)</h3>
<table><tr><th>तारीख</th><th class=l>विवरण</th><th>पंप ने लिया ₹</th><th>लौटाया ₹</th><th>पंप को देना ₹</th></tr>{t2}
<tr class=tot><td></td><td class=l>कुल</td><td>{f(d2)}</td><td>{f(c2)}</td><td>{f(b2)}</td></tr></table>
<h3>3. सारांश</h3><table>
<tr><td class=l>राजन सिंह से पंप को लेना (उधार)</td><td>₹{f(b1)}</td></tr>
<tr><td class=l>पंप को राजन सिंह को देना (पुराना खाता)</td><td>₹{f(b2)}</td></tr>
<tr class=tot><td class=l>शुद्ध: राजन सिंह से लेना</td><td>₹{f(b1-b2)}</td></tr></table>
<div style='display:flex;justify-content:space-between;margin-top:30px'><div>पार्टी के हस्ताक्षर: ____________</div><div>For VANSHIDHAR PETROLEUM<br><br>Dharmendra Kumar Singh (Manager)</div></div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:11px}} td,th{{padding:3px 5px !important}}</style></head><body>{body}</body></html>","/tmp/ch/Rajan_Singh_Hisaab_20Dec2026.pdf")
print(b1,b2,t2.count('<tr>'))
