import openpyxl,datetime,sys
OLD,REG=(sys.argv[1],sys.argv[2]) if len(sys.argv)>2 and sys.argv[1].endswith('.xlsx') else (None,None)
REC={"VIVEK VERMA","RAVISH SINGH","GOLU SINGH","SURAJ MEHTA","SUCHUN SINGH","RAVI SINGH","RAJENDRA SINGH BADIHA","RANJAN PRAJAPATI","CHOTU SINGH PANSA (DUSRA)","NIRANJAN PRAJAPATI","GULAM SAREVER","JAIKUSH SINGH","SONU SINGH BADIHA","RAJAN SINGH"}
ALIAS={'SONU BADIHA':'SONU SINGH BADIHA'}
def jul31_rows():
    o=openpyxl.load_workbook(OLD,data_only=True); r=openpyxl.load_workbook(REG,data_only=True)
    paid={}; last={}
    for x in r['Party Credit Accounts'].iter_rows(min_row=3,values_only=True):
        if x[1] and isinstance(x[0],datetime.datetime) and (x[4] or 0)>0:
            k=str(x[1]).strip().upper(); paid[k]=paid.get(k,0)+x[4]; last[k]=x[0]
    out=[]
    for x in o['Other Party Credit Debit'].iter_rows(min_row=4,values_only=True):
        n=x[0]
        if not n or n=='TOTAL' or str(n).startswith('Dhyan') or n in ('SBI Loan','Dooars Construction'): continue
        k=ALIAS.get(str(n).strip().upper(),str(n).strip().upper())
        p=paid.get(k,0); b=x[3] or 0
        if k in ('RAJAN SINGH','SUCHUN SINGH'): b=p   # jitna liya utna diya (user, 8-Dec)
        if k=='SONU SINGH RANIDEVA': b=409318   # Register 1-Aug opening maana (user, 8-Dec)
        out.append((str(n).strip(),b,p,b-p,last.get(k),k in REC))
    return out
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
    hdr="<tr><th>#</th><th class=l>पार्टी</th><th>31-07-2026 का बाक़ी</th><th>अगस्त से दिया</th><th>आख़िरी भुगतान</th><th>अब बचा (पुराने में से)</th></tr>"
    A=sorted(R,key=lambda z:-z[2])
    def tb2(rows):
        return ''.join(f"<tr><td>{i}</td><td class=l>{z[0]}{' <small>(रिकॉर्ड)</small>' if z[5] else ''}</td><td>{ind(z[1])}</td><td><b>{ind(z[2])}</b></td><td>{z[4].strftime('%d-%m-%Y') if z[4] else '-'}</td><td class={'red' if z[3]>0 else 'grn'}>{ind(z[3])}</td></tr>" for i,z in enumerate(rows,1))
    H=f"""<div class=hd><h1>31 जुलाई 2026 की पार्टी – अगस्त से कितना दिया</h1><div>वंशीधर पेट्रोलियम, पंसा · पुरानी फ़ाइल (31-07-2026 बाक़ी) + Register (1 अगस्त – 7 दिसंबर 2026 भुगतान)</div></div>
<div class=box style="font-size:12pt"><b>कुल रक़म:</b> 31 जुलाई को {len(A)} पार्टियों का बाक़ी <b>₹{ind(T(A,1))}</b> था। अगस्त से अब तक इन्हें <b>₹{ind(T(A,2))}</b> दिए। पुराने बाक़ी में से अब <b>₹{ind(T(A,3))}</b> बचा।</div>
<h2>सभी पार्टियाँ – {len(A)}</h2><table>{hdr}{tb2(A)}<tr class=t><td></td><td class=l>कुल रक़म</td><td>₹{ind(T(A,1))}</td><td>₹{ind(T(A,2))}</td><td></td><td>₹{ind(T(A,3))}</td></tr></table>
<div class=box>• "अब बचा" = 31 जुलाई का बाक़ी − अगस्त से दिया (अगस्त के बाद पार्टी से नया लिया पैसा इसमें नहीं)। माइनस = पुराने बाक़ी से ज़्यादा दे दिया।<br>• SBI Loan (₹8.5 लाख) और Dooars Construction अलग खाते – इस लिस्ट में नहीं।<br>• उपेन्द्र कुमार सिंह को मालिक ने अपने पैसे से दिए ₹3 लाख सिर्फ़ रिकॉर्ड में, यहाँ "दिया" में नहीं।</div>"""
    with sync_playwright() as p:
        b=p.chromium.launch();pg=b.new_page();pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{H}</body></html>",wait_until="networkidle");pg.pdf(path=sys.argv[3],format="A4",print_background=True);b.close()
    print(T(A,1),T(A,2),T(A,3),len(A))
