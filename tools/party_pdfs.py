import sys,re,os
sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/x']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
import openpyxl
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
wb=openpyxl.load_workbook('/tmp/rc36/rg16.xlsx',data_only=True)
f=lambda v:'{:,.2f}'.format(v) if v else '–'
norm=lambda s:re.sub(r'\s+',' ',str(s).strip().lower())
def collect(ws,start):
    d={}
    for r in ws.iter_rows(min_row=start):
        v=[c.value for c in r][:7]
        if isinstance(v[1],str) and v[1].strip() and v[1]!='KUL BAAKI' and hasattr(v[0],'year'):
            d.setdefault(norm(v[1]),{'name':v[1].strip(),'rows':[]})['rows'].append(v)
    return d
CS=collect(wb['Credit Sales'],3);PC=collect(wb['Party Credit Accounts'],2)
out='/home/claude/party_pdfs';os.makedirs(out,exist_ok=True)
summary=[]
def make(kind,info):
    rows=[r for r in info['rows'] if r[6]!='Record' or 'Ashwini' in str(r[2])]
    if not rows: return
    last=rows[-1][5] if isinstance(rows[-1][5],(int,float)) else 0
    if abs(last)<0.5: return
    t='';b=0
    for d,n,c,dr,cr,F,s in rows:
        t+=f"<tr><td>{d:%d-%m-%Y}</td><td class=l>{c or ''}</td><td>{f(dr or 0)}</td><td>{f(cr or 0)}</td><td><b>{f(F if isinstance(F,(int,float)) else 0)}</b></td></tr>"
    if kind=='U':
        h1,h2,h3,lab='उधार ₹','जमा / वापस ₹','बाकी ₹',f'{info["name"]} से पंप को लेना है'
    else:
        h1,h2,h3,lab='पंप ने लिया / जमा ₹','लौटाया / तेल दिया ₹','बाकी ₹',f'पंप को {info["name"]} को देना है'
    body=f"""{LH}<h2 style='text-align:center'>{info['name']} – खाता ({'उधार' if kind=='U' else 'पार्टी'}) – 20-12-2026 तक</h2>
<table><tr><th>तारीख</th><th class=l>विवरण</th><th>{h1}</th><th>{h2}</th><th>{h3}</th></tr>{t}</table>
<table style='margin-top:10px'><tr class=tot><td class=l>{lab}</td><td>₹{f(abs(last))}</td></tr></table>
<div style='display:flex;justify-content:space-between;margin-top:30px'><div>पार्टी के हस्ताक्षर: ____________</div><div>For VANSHIDHAR PETROLEUM<br><br>Dharmendra Kumar Singh (Manager)</div></div>"""
    fn=re.sub(r'[^A-Za-z0-9 ]','',info['name']).strip().replace(' ','_')
    path=f"{out}/{'Udhar' if kind=='U' else 'Party'}_{fn}_20Dec2026.pdf"
    render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:11px}} td,th{{padding:3px 5px !important}}</style></head><body>{body}</body></html>",path)
    summary.append((kind,info['name'],last))
for k,i in CS.items(): make('U',i)
for k,i in PC.items(): make('P',i)
for s in summary: print(s)
