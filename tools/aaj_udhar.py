import sys
sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/x']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
import openpyxl,datetime
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
ws=openpyxl.load_workbook('/tmp/rc36/rg16.xlsx',data_only=True)['Credit Sales']
D=datetime.datetime(2026,12,20)
f=lambda v:'{:,.2f}'.format(v)
oil=[];cash=[];ret=[]
for r in ws.iter_rows(min_row=3):
    v=[c.value for c in r][:7]
    if v[0]==D and isinstance(v[1],str):
        if (v[3] or 0)>0: (cash if 'cash diya' in str(v[2]) else oil).append(v)
        if (v[4] or 0)>0 and 'saaf' not in str(v[2]): ret.append(v)
def tb(rows,col,h):
    t='';s=0
    for i,v in enumerate(rows,1):
        a=v[col] or 0;s+=a;t+=f"<tr><td>{i}</td><td class=l><b>{v[1]}</b></td><td class=l>{v[2]}</td><td>{f(a)}</td><td>{f(v[5])}</td></tr>"
    return f"<table><tr><th>#</th><th class=l>नाम</th><th class=l>विवरण</th><th>{h} ₹</th><th>कुल बाकी ₹</th></tr>{t}<tr class=tot><td></td><td class=l>कुल ({len(rows)})</td><td></td><td>{f(s)}</td><td></td></tr></table>",s
t1,s1=tb(oil,3,'उधार');t2,s2=tb(cash,3,'दिया');t3,s3=tb(ret,4,'वापस')
body=f"""{LH}<h2 style='text-align:center'>आज का उधार – 20-12-2026</h2>
<h3>1. आज पंप से उधार तेल लेने वाले ({len(oil)} लोग)</h3>{t1}
<h3>2. पुराने कैश से उधार दिया</h3>{t2}
<h3>3. आज उधार वापस करने वाले</h3>{t3}
<table style='margin-top:10px'><tr><td class=l>आज उधार तेल (DSR के उधार खाने में)</td><td>₹{f(s1)}</td></tr><tr><td class=l>आज उधार वापसी</td><td>₹{f(s3)}</td></tr></table>
<div style='margin-top:25px;text-align:right'>For VANSHIDHAR PETROLEUM<br><br>Dharmendra Kumar Singh (Manager)</div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:11px}} td,th{{padding:3px 5px !important}}</style></head><body>{body}</body></html>","/tmp/ch/Aaj_Udhar_List_20Dec2026.pdf")
print(len(oil),s1,s2,s3)
