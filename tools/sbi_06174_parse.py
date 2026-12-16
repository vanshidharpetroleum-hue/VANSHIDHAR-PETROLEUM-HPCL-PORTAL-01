import re,subprocess,glob,datetime,json
files=sorted(glob.glob('/mnt/user-data/uploads/*179741[12]*.pdf'))
tx=[];bad=[]
num=lambda s:float(s.replace(',',''))
for f in files:
    t=subprocess.run(['pdftotext','-layout',f,'-'],capture_output=True,text=True).stdout
    m=re.search(r'Opening Balance as on [^:]*:\s*(-?[\d,]+\.\d\d)',t)
    if not m: bad.append(f);continue
    prev=num(m.group(1)); cur=None
    for line in t.splitlines():
        d=re.match(r'\s*(\d\d/\d\d/\d{4})\s+\d\d/\d\d/\d{4}\s+(.*)',line)
        if d:
            amts=re.findall(r'-?[\d,]+\.\d\d',d.group(2))
            bal=num(amts[-1]);amt=num(amts[-2])
            desc=re.sub(r'\s{2,}',' | ',d.group(2).split(amts[-2])[0].strip())
            delta=round(bal-prev,2)
            cur=dict(date=datetime.datetime.strptime(d.group(1),'%d/%m/%Y').date().isoformat(),desc=desc,debit=amt if delta<0 else 0,credit=amt if delta>0 else 0,bal=bal,file=f.split('/')[-1][:8])
            if abs(abs(delta)-amt)>0.02: cur['chk']=delta
            tx.append(cur);prev=bal
        elif cur and line.strip() and not re.search(r'computer generated|Page|Txn Date|Account|^\s*No\.',line):
            if len(cur['desc'])<220: cur['desc']+=' '+re.sub(r'\s{2,}',' ',line.strip())
json.dump(dict(tx=tx,bad=bad),open('/tmp/sbi6174/tx.json','w'),default=str)
print(len(tx),'bad',len(bad),'chk',sum('chk' in x for x in tx))
print(tx[0]);print(tx[-1])
