import subprocess,re,glob,datetime,openpyxl
from openpyxl.styles import Font,PatternFill,Alignment
D=re.compile(r'^\s*(\d{1,2} [A-Z][a-z]{2} \d{4})\s+(\d{1,2} [A-Z][a-z]{2} \d{4})\s+(.*)$')
num=re.compile(r'-?[\d,]+\.\d{2}')
tx=[];meta={};seen=set()
for f in glob.glob('/mnt/user-data/uploads/*Account_Statement_YB17981*.pdf'):
    t=subprocess.run(['pdftotext','-layout',f,'-'],capture_output=True,text=True).stdout
    if '39935706174' not in t: continue
    per=re.search(r'from (\d+ \w+ \d{4}) to (\d+ \w+ \d{4})',t).groups()
    if per in seen: continue
    seen.add(per)
    mo=re.search(r'Opening Balance as on [^:]*:\s*(-?[\d,.]+)',t)
    if not mo: continue
    ob=float(mo.group(1).replace(',',''))
    cur=None;prev=ob;rows=[]
    for line in t.splitlines():
        m=D.match(line)
        if m:
            rest=m.group(3);ns=num.findall(rest)
            if len(ns)>=2:
                bal=float(ns[-1].replace(',',''));amt=float(ns[-2].replace(',',''))
                desc=num.sub('',rest).strip()
                cur=[datetime.datetime.strptime(m.group(1),'%d %b %Y'),desc,0,0,bal];
                if bal>prev: cur[3]=amt
                else: cur[2]=amt
                prev=bal;rows.append(cur);continue
        if cur and line.strip() and not line.strip().startswith(('Txn Date','Code','Please','This is','Page')) and len(line.strip())<80 and cur[1].count(' | ')<4:
            s=re.sub(r'\s{2,}',' ',line.strip())
            if not num.fullmatch(s): cur[1]+=' | '+s
    end=datetime.datetime.strptime(per[1],'%d %b %Y')
    if end.day==1: rows=[r for r in rows if r[0]<end]
    prev=rows[-1][4] if rows else ob
    meta[per]=(ob,prev,len(rows));tx+=rows
tx.sort(key=lambda r:r[0])
wb=openpyxl.Workbook();ws=wb.active;ws.title='Saare Transactions'
H=PatternFill('solid',fgColor='0B4F8A');HF=Font(bold=True,color='FFFFFF')
ws.append(['SBI A/c 00000039935706174 (Haidernagar) – MS VANSHIDHAR PETROLEUM – saare transaction']);ws['A1'].font=Font(bold=True,size=13)
ws.append(['Date','Vivaran','Debit (nikla) Rs.','Credit (aaya) Rs.','Balance Rs.'])
for c in ws[2]:c.fill=H;c.font=HF
for r in tx:ws.append(r)
for row in ws.iter_rows(min_row=3):
    row[0].number_format='DD-MM-YYYY'
    for c in row[2:]:c.number_format='#,##0.00'
for col,w in zip('ABCDE',[12,70,15,15,16]):ws.column_dimensions[col].width=w
ws.freeze_panes='A3'
s=wb.create_sheet('Mahina-war');s.append(['Mahina','Opening Rs.','Kul Debit Rs.','Kul Credit Rs.','Closing Rs.','Transactions'])
for c in s[1]:c.fill=H;c.font=HF
mm={}
for r in tx:
    k=r[0].strftime('%Y-%m');e=mm.setdefault(k,[None,0,0,0,0]);e[1]+=r[2];e[2]+=r[3];e[3]=r[4];e[4]+=1
for k,(o,dbt,cr,cl,n) in sorted(mm.items()):
    op=round(cl-cr+dbt,2)
    s.append([datetime.datetime.strptime(k,'%Y-%m').strftime('%b-%Y'),op,round(dbt,2),round(cr,2),cl,n])
for row in s.iter_rows(min_row=2):
    for c in row[1:5]:c.number_format='#,##0.00'
for col,w in zip('ABCDEF',[12,16,16,16,16,12]):s.column_dimensions[col].width=w
s.append([])
L=sorted((datetime.datetime.strptime(p[0],'%d %b %Y'),v) for p,v in meta.items())
s.append(['Jaanch: har mahine ki closing = agle mahine ki opening?'])
for i,(d,v) in enumerate(L[:-1]):
    nx=L[i+1][1][0];df=round(nx-v[1],2)
    if abs(df)>1:s.append([d.strftime('%b-%Y'),'Closing',v[1],'Agla opening',nx,f'Farak {df:,.2f} – bank statement me entry chhooti (mahine ke aakhri din ki) ya statement nahi mila'])
s.append([]);s.append(['Note: Oct-2026 aur Nov-2026 me koi transaction nahi (bank: no transactions).'])
wb.save('/home/claude/sbi/SBI_06174_Statement_Jan2024_to_24Dec2026.xlsx')
for k,(o,dbt,cr,cl,n) in sorted(mm.items()):print(k,n,round(dbt),round(cr),cl)
# check closing vs next opening
print(sorted((datetime.datetime.strptime(p[0],'%d %b %Y'),v) for p,v in meta.items())[-1])
L=sorted((datetime.datetime.strptime(p[0],'%d %b %Y'),v) for p,v in meta.items())
for i,(d,v) in enumerate(L):
    nx=L[i+1][1][0] if i+1<len(L) else None
    print(d.strftime('%b-%Y'),v,'next_open',nx,'OK' if nx is None or abs(nx-v[1])<1 else 'MISMATCH')
