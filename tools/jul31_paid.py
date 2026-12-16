import openpyxl,datetime,sys
OLD,REG=(sys.argv[1],sys.argv[2]) if len(sys.argv)>2 and sys.argv[1].endswith('.xlsx') else (None,None)
REC={"VIVEK VERMA","RAVISH SINGH","GOLU SINGH","SURAJ MEHTA","SUCHUN SINGH","RAVI SINGH","RAJENDRA SINGH BADIHA","RANJAN PRAJAPATI","CHOTU SINGH PANSA (DUSRA)","NIRANJAN PRAJAPATI","GULAM SAREVER","JAIKUSH SINGH","SONU SINGH BADIHA","RAJAN SINGH"}
ALIAS={'SONU BADIHA':'SONU SINGH BADIHA'}
NEWREC={'VIVEK VERMA','RAVISH SINGH','GOLU SINGH','SURAJ MEHTA','JAIKUSH SINGH','NIRANJAN PRAJAPATI','GULAM SAREVER','CHOTU SINGH PANSA (DUSRA)'}
def jul31_rows():
    """Register ke hisaab se (8-Dec se user ne Register basis maana): (naam, baaki 1-Aug+liya-malik se, pump ne diya, ab lautana, aakhri, record?)"""
    r=openpyxl.load_workbook(REG,data_only=True); d={}; nm={}; LF={}
    for x in r['Party Credit Accounts'].iter_rows(min_row=3,values_only=True):
        if not (x[1] and isinstance(x[0],datetime.datetime)): continue
        k=str(x[1]).strip().upper()
        if 'DOOARS' in k or 'MITHI' in k: continue
        e=d.setdefault(k,[0,0,0,None]); nm.setdefault(k,str(x[1]).strip()); LF[k]=x[5] if isinstance(x[5],(int,float)) else LF.get(k)
        e[0]+=x[3] or 0
        if (x[4] or 0)>0:
            if str(x[6]).strip()=='Record' and k not in REC: e[1]+=x[4]   # malik ne apne paise se diya
            else: e[2]+=x[4]; e[3]=x[0]
    out=[]
    for k,(cr,own,paid,last) in d.items():
        base=cr-own
        if abs(base)<1 and paid<1: continue
        bal=LF.get(k) if LF.get(k) is not None else base-paid
        paid=base-bal
        out.append((nm[k],base,paid,bal,last,k in REC,k in NEWREC,cr,own))
    return out
def main_rows():
    return [z for z in jul31_rows() if not z[6]]
if __name__=='__main__':
    from playwright.sync_api import sync_playwright
    exec(open('/home/claude/scripts/owner_full_hindi.py').read().split('def L(v)')[0].split('o = openpyxl')[0].split('OLD, REG')[0])
    def ind(x):
        neg=x<0;s=str(int(round(abs(x))))
        if len(s)>3:
            h,t=s[:-3],s[-3:];g=[]
            while len(h)>2:g.insert(0,h[-2:]);h=h[:-2]
            if h:g.insert(0,h)
            s=",".join(g)+","+t
        return ("-" if neg else "")+s
    R=jul31_rows(); R.sort(key=lambda z:-z[2])
    main=[z for z in R if not z[5]]; rec=[z for z in R if z[5]]
    def tb(rows):
        return ''.join(f"<tr><td>{i}</td><td class=l>{z[0]}</td><td>{ind(z[1])}</td><td><b>{ind(z[2])}</b></td><td>{z[4]:%d-%m-%Y}</td><td class={'red' if z[3]>0 else 'grn'}>{ind(z[3])}</td></tr>" if z[4] else f"<tr><td>{i}</td><td class=l>{z[0]}</td><td>{ind(z[1])}</td><td>0</td><td>-</td><td class=red>{ind(z[3])}</td></tr>" for i,z in enumerate(rows,1))
    T=lambda rows,i:sum(z[i] for z in rows)
    F="/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2"
    CSS=f"""@font-face{{font-family:D;src:url(file://{F%400})}}@font-face{{font-family:D;font-weight:700;src:url(file://{F%700})}}
@page{{size:A4;margin:11mm}}body{{font-family:D,Arial;font-size:10.5pt}}.hd{{background:#0b4f8a;color:#fff;padding:11px 15px;border-radius:8px}}.hd h1{{margin:0;font-size:16pt}}
h2{{color:#0b4f8a;font-size:12.5pt;margin:12px 0 4px}}table{{width:100%;border-collapse:collapse}}td,th{{border:1px solid #dde3ec;padding:4px 6px;text-align:right}}th{{background:#eef3fa;font-size:9.5pt}}.l{{text-align:left}}
tr.t td{{background:#eef3fa;font-weight:700}}.red{{color:#b42318;font-weight:700}}.grn{{color:#067647;font-weight:700}}.box{{padding:8px 11px;border-left:4px solid #0b4f8a;background:#f3f7fc;margin-top:8px}}"""
    hdr="<tr><th>#</th><th class=l>पार्टी</th><th>ओपनिंग (1-अगस्त + बाद में लिया)</th><th>मालिक ने दिया</th><th>पंप ने दिया</th><th>आख़िरी भुगतान</th><th>अब लौटाना</th></tr>"
    A=sorted([z for z in R if not z[6]],key=lambda z:-z[2]); NR=sorted([z for z in R if z[6]],key=lambda z:-z[2])
    def tb2(rows):
        return ''.join(f"<tr><td>{i}</td><td class=l>{z[0]}{' <small>(रिकॉर्ड)</small>' if z[5] else ''}</td><td>{ind(z[7])}</td><td>{ind(z[8]) if z[8] else '-'}</td><td><b>{ind(z[2])}</b></td><td>{z[4].strftime('%d-%m-%Y') if z[4] else '-'}</td><td class={'red' if z[3]>0 else 'grn'}>{ind(z[3])}</td></tr>" for i,z in enumerate(rows,1))
    H=f"""<div class=hd><h1>दूसरी पार्टी – Register के हिसाब से (1 अगस्त से)</h1><div>वंशीधर पेट्रोलियम, पंसा · Register: 1 अगस्त का बाक़ी + अगस्त के बाद लिया − पंप ने दिया</div></div>
<div class=box style="font-size:12pt"><b>कुल रक़म:</b> {len(A)} पार्टियों का ओपनिंग <b>₹{ind(T(A,7))}</b> था, मालिक ने अपने पैसे से <b>₹{ind(T(A,8))}</b> दिए। अगस्त से अब तक इन्हें <b>₹{ind(T(A,2))}</b> दिए। अब कुल लौटाना <b>₹{ind(T(A,3))}</b> बचा।</div>
<h2>सभी पार्टियाँ – {len(A)}</h2><table>{hdr}{tb2(A)}<tr class=t><td></td><td class=l>कुल रक़म</td><td>₹{ind(T(A,7))}</td><td>₹{ind(T(A,8))}</td><td>₹{ind(T(A,2))}</td><td></td><td>₹{ind(T(A,3))}</td></tr></table>
<h2>सिर्फ़ रिकॉर्ड – अगस्त के बाद की नई पार्टी (जोड़ में नहीं) – {len(NR)}</h2><table>{hdr}{tb2(NR)}<tr class=t><td></td><td class=l>कुल</td><td>₹{ind(T(NR,7))}</td><td>₹{ind(T(NR,8))}</td><td>₹{ind(T(NR,2))}</td><td></td><td>₹{ind(T(NR,3))}</td></tr></table>
<div class=box>• "अब लौटाना" = 1 अगस्त का बाक़ी + अगस्त के बाद पार्टी से लिया − पंप ने दिया।<br>• SBI Loan (₹8.5 लाख) और Dooars Construction अलग खाते – इस लिस्ट में नहीं।<br>• उपेन्द्र कुमार सिंह: मालिक ने अपने पैसे से ₹3 लाख दिए – बाक़ी ₹19.5 लाख से घटकर ₹16.5 लाख; पंप के "दिया" में नहीं।</div>"""
    with sync_playwright() as p:
        b=p.chromium.launch();pg=b.new_page();pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{H}</body></html>",wait_until="networkidle");pg.pdf(path=sys.argv[3],format="A4",print_background=True);b.close()
    print(T(A,1),T(A,2),T(A,3),len(A))
