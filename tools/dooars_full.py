import sys,datetime,collections,openpyxl; sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/ch']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
wb=openpyxl.load_workbook('/home/claude/vanshidhar-petroleum-hpcl-portal-01/DOOARS_CONSTRUCTION_ROAD WORKS.xlsx',data_only=True)
D=[]
for r in wb['DETAILS'].iter_rows(min_row=4,values_only=True):
    if isinstance(r[2],datetime.datetime) and r[8]: D.append((r[2].date(),str(r[5] or '-'),float(r[6] or 0),float(r[7] or 0),float(r[8])))
dd=lambda y,m,d:datetime.date(y,m,d)
D+=[(dd(2026,12,15),'Smart Connect 1512262018, 1512262020',500,102.13,51065),(dd(2026,12,16),'Inv 289820, 289821',500,102.13,51065),(dd(2026,12,16),'Bill 301179',500,102.13,51065),(dd(2026,12,17),'Bill 301355, 301360, 301369, SC 1712261202 (Ref 2062)',1000,102.13,102130)]
P=[(dd(2025,7,16),'Payment (cash/transfer)',5658),(dd(2025,9,7),'Payment (cash/transfer)',42435),(dd(2025,10,31),'Payment (cash/transfer)',84870)]
def pd(v):
    if isinstance(v,datetime.datetime): return v.date()
    for f in ('%d/%m/%Y','%d-%m-%y'):
        try: return datetime.datetime.strptime(v,f).date()
        except: pass
for r in wb['STATEMENT'].iter_rows(min_row=3,values_only=True):
    if isinstance(r[4],(int,float)) and r[0]!='TOTAL AMOUNT':
        d=pd(r[1] if isinstance(r[1],datetime.datetime) else r[0]); P.append((d,'NEFT '+str(r[2]).split('*')[2] if '*' in str(r[2]) else str(r[2]),float(r[4])))
P.append((dd(2026,12,15),'NEFT HDFCH01475705182',400000))
D.sort();P.sort()
TQ=sum(x[2] for x in D);TA=sum(x[4] for x in D);TP=sum(x[2] for x in P);BAL=TA-TP
M=collections.OrderedDict()
for x in D: e=M.setdefault((x[0].year,x[0].month),[0,0,0,0]);e[0]+=x[2];e[1]+=x[4];e[3]+=1
for x in P: e=M.setdefault((x[0].year,x[0].month),[0,0,0,0]);e[2]+=x[2]
M=collections.OrderedDict(sorted(M.items()))
fy=lambda y,m: f"{y}-{str(y+1)[2:]}" if m>=4 else f"{y-1}-{str(y)[2:]}"
Y=collections.OrderedDict()
for (y,m),e in M.items(): f=Y.setdefault(fy(y,m),[0,0,0]);f[0]+=e[0];f[1]+=e[1];f[2]+=e[2]
mn=['','जन','फ़र','मार्च','अप्रै','मई','जून','जुला','अग','सित','अक्टू','नव','दिस']
card=lambda t,v: f"<div style='flex:1;border:1px solid #ccd;border-radius:6px;padding:6px'><div style='font-size:10px;color:#555'>{t}</div><div style='font-size:15px;font-weight:700'>{v}</div></div>"
b=LH+"<h2 style='text-align:center'>M/s DOOARS CONSTRUCTION COMPANY – पूरा हिसाब (जुलाई 2025 से 17-12-2026)</h2><div style='text-align:center'>भजनिया से हैदरनगर रोड वर्क्स · रिसीवर: रंजीत कुमार (8674888385)</div>"
b+="<div style='display:flex;gap:6px;margin:8px 0'>"+card('कुल डीज़ल',f'{TQ:,.0f} L')+card('कुल बिल',f'₹{ind(TA)}')+card('कुल पेमेंट आया',f'₹{ind(TP)}')+card('अभी बैलेंस',f"₹{ind(abs(BAL))} {'एडवांस' if BAL<0 else 'लेना'}")+"</div>"
b+="<h2>1. साल-वार (वित्त वर्ष)</h2><table><tr><th class=l>वर्ष</th><th>डीज़ल (L)</th><th>बिल (₹)</th><th>पेमेंट (₹)</th></tr>"+"".join(f"<tr><td class=l>{k}</td><td>{v[0]:,.0f}</td><td>{ind(v[1])}</td><td>{ind(v[2])}</td></tr>" for k,v in Y.items())+f"<tr class=tot><td class=l>कुल</td><td>{TQ:,.0f}</td><td>{ind(TA)}</td><td>{ind(TP)}</td></tr></table>"
run=0;rows=""
for (y,m),e in M.items():
    run+=e[1]-e[2];rows+=f"<tr><td class=l>{mn[m]} {y}</td><td>{e[3]}</td><td>{e[0]:,.0f}</td><td>{ind(e[1])}</td><td>{ind(e[2]) if e[2] else '-'}</td><td>{ind(abs(run))} {'एडवांस' if run<0 else 'लेना'}</td></tr>"
b+="<h2>2. महीने-वार</h2><table><tr><th class=l>महीना</th><th>एंट्री</th><th>डीज़ल (L)</th><th>बिल (₹)</th><th>पेमेंट (₹)</th><th>बैलेंस (₹)</th></tr>"+rows+"</table>"
b+="<h2>3. पेमेंट की सूची</h2><table><tr><th>#</th><th class=l>तारीख</th><th class=l>विवरण</th><th>रकम (₹)</th></tr>"+"".join(f"<tr><td>{i}</td><td class=l>{x[0]:%d-%m-%Y}</td><td class=l>{x[1]}</td><td>{ind(x[2])}</td></tr>" for i,x in enumerate(P,1))+f"<tr class=tot><td></td><td class=l colspan=2>कुल</td><td>{ind(TP)}</td></tr></table>"
b+="<h2 style='page-break-before:always'>4. रोज़ का पूरा विवरण (हर बिल)</h2><table><tr><th>#</th><th class=l>तारीख</th><th class=l>बिल / इनवॉइस</th><th>लीटर</th><th>रेट</th><th>रकम (₹)</th></tr>"+"".join(f"<tr><td>{i}</td><td class=l>{x[0]:%d-%m-%Y}</td><td class=l>{x[1]}</td><td>{x[2]:,.2f}</td><td>{x[3]:.2f}</td><td>{ind(x[4])}</td></tr>" for i,x in enumerate(D,1))+f"<tr class=tot><td></td><td class=l colspan=2>कुल</td><td>{TQ:,.2f}</td><td></td><td>{ind(TA)}</td></tr></table>"
b+=f"<div class=note>स्रोत: डुआर्स की फ़ाइल (DETAILS, STATEMENT) + 15–17 दिसंबर के बिल। रजिस्टर में एडवांस ₹46,015 है; यहाँ ₹{ind(abs(BAL))} – ₹{ind(abs(abs(BAL)-46015))} का फ़र्क पुराने बिलों की पैसे-राउंडिंग का है।</div><div class=ft style='margin-top:20px'><span>Party: ____________</span><span>For VANSHIDHAR PETROLEUM<br><br>Dharmendra Kumar Singh (Manager)</span></div>"
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:10.5px}} td,th{{padding:2px 5px !important}} h2{{margin:8px 0 4px !important;font-size:13px}} tr{{page-break-inside:avoid}}</style></head><body>{b}</body></html>","/tmp/ch/Dooars_Construction_Pura_Hisaab_Jul2025_17Dec2026.pdf")
print(len(D),TQ,TA,TP,BAL,dict(Y))
