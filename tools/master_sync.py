import sys,datetime,openpyxl,re;sys.path.insert(0,'/home/claude/scripts')
from xcell import set_cell,sheet_path,strip_formula_values
from xsheet import replace_sheet
REG,DOO,ASOF=sys.argv[1],sys.argv[2],sys.argv[3]
wb=openpyxl.load_workbook(REG,data_only=True)
ws=wb['Credit Sales'];rows=[[f'CREDIT SALE (UDHAR) | {ASOF} tak'],["Source: Register 'Credit Sales' (har entry). Purana udhar Mar-2021 (Tutu + Roushan) shaamil. Dooars ka udhar/advance bhi."],[],['Date','Party','Vivaran','Udhar Rs.','Paid Rs.','Baaki (party) Rs.','Status']]
bal={}
for r in ws.iter_rows(min_row=3,values_only=True):
    if r[1] and r[1]!='KUL BAAKI' and isinstance(r[0],datetime.datetime):
        rows.append([r[0],r[1],r[2],r[3] or 0,r[4] or 0,round(r[5] or 0,2),r[6]]);bal[str(r[1]).strip()]=r[5] or 0
rows+=[[],[f'PARTY-WAR BAAKI ({ASOF})'],['Party','Baaki Rs.']]
for k,v in sorted(bal.items(),key=lambda x:-x[1]):
    if abs(v)>0.5:rows.append([k,round(v,2)])
tot=round(sum(bal.values()),2);old=sum(v for k,v in bal.items() if k in('Tutu Singh Japla','Roushan Singh Bihra'));doo=bal.get('Dooars Construction',0)
rows.append(['KUL BAAKI',tot]);KT=len(rows);rows.append(['Chalu grahak udhar (Dooars aur purana chhod kar)',round(tot-old-doo,2)]);KC=len(rows)
rows.append(['Dooars Construction (minus = advance)',round(doo,2)]);rows.append(['Purana udhar Mar-2021',old])
replace_sheet(sheet_path('.','Credit Sale Udhar'),rows)
dl=[['M/S DOOARS CONSTRUCTION COMPANY - Bhajniya to Haider Nagar Road Works'],[f'Mahina-war: diesel, bill, payment aur chalu baaki (DOOARS file DETAILS se) | {ASOF} tak'],[],['Mahina','Diesel (L)','Bill Rs.','Payment Rs.','Chalu baaki Rs. (+ = Dooars par)']]
dw=openpyxl.load_workbook(DOO,data_only=True)['DETAILS'];m={}
for r in dw.iter_rows(min_row=3,values_only=True):
    if isinstance(r[0],datetime.datetime):
        k=r[0].strftime('%Y-%m');e=m.setdefault(k,[0,0,0]);e[0]+=r[6] or 0;e[1]+=r[8] or 0;e[2]+=r[10] or 0
run=TL=TB=TP=0
for k in sorted(m):
    l,b,p=m[k];run+=b-p;TL+=l;TB+=b;TP+=p
    dl.append([datetime.datetime.strptime(k,'%Y-%m').strftime('%b-%Y'),round(l,2),round(b,2),p,round(run,2)])
dl.append(['TOTAL',round(TL,2),round(TB,2),TP,round(run,2)])
replace_sheet(sheet_path('.','Dooars Ledger'),dl)
for s,cells in [('Dashboard',{'E7':f"'Credit Sale Udhar'!B{KT}",'E8':f"'Credit Sale Udhar'!B{KC}"}),('Owner Summary',{'B17':f"'Credit Sale Udhar'!B{KT}",'B19':f"'Credit Sale Udhar'!B{KC}"})]:
    p=sheet_path('.',s);x=open(p).read()
    for k,f in cells.items():x=set_cell(x,k,formula=f)
    open(p,'w').write(strip_formula_values(x))
print(KT,KC,tot,doo)
