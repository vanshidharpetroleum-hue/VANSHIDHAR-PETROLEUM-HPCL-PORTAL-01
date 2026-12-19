import openpyxl,sys
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
ws=openpyxl.load_workbook('/tmp/rc36/rg16.xlsx',data_only=True)['Party Credit Accounts']
rows=[[c.value for c in r][:7] for r in ws.iter_rows(min_row=2) if r[1].value=='Sonu Singh Ranideva']
f=lambda v:'{:,.2f}'.format(v) if v else '–'
bal=0;tr='';tl=0;tc=0;fuel=0;cash=0
for d,n,c,dr,cr,F,s in rows:
    dr=dr or 0;cr=cr or 0;bal+=dr-cr;tc+=dr;tl+=cr
    if any(k in c.lower() for k in ['diesel','petrol']): fuel+=cr
    else: cash+=cr if 'Opening' not in c else 0
    tr+=f"<tr><td>{d:%d-%m-%Y}</td><td class=l>{c}</td><td>{f(dr)}</td><td>{f(cr)}</td><td><b>{f(bal)}</b></td></tr>"
reg=rows[-1][5]
body=f"""<div class=hd><h1>वंशीधर पेट्रोलियम, HPCL पंसा</h1><div>सोनू सिंह रानीदेवा का खाता – शुरू (1-Aug-2026) से 19-12-2026 तक</div></div>
<div class=box>पंप को सोनू सिंह का पैसा लौटाना था। उन्होंने कैश/खाते में पैसा वापस लिया और तेल लेकर हिसाब घटाया।</div>
<table><tr><th>तारीख</th><th class=l>विवरण</th><th>जमा (पंप पर बाकी)</th><th>वापस / तेल लिया</th><th>बाकी</th></tr>{tr}
<tr class=tot><td></td><td class=l>कुल</td><td>{f(tc)}</td><td>{f(tl)}</td><td>{f(bal)}</td></tr></table>
<h2>सारांश</h2><table><tr><td class=l>शुरुआती बाकी (1-Aug-2026)</td><td>₹{f(541290)}</td></tr>
<tr><td class=l>कैश / खाते से लौटाया</td><td>₹{f(cash)}</td></tr><tr><td class=l>तेल (डीज़ल/पेट्रोल) लिया</td><td>₹{f(fuel)}</td></tr>
<tr class=tot><td class=l>हिसाब से पंप पर सोनू का बाकी</td><td>₹{f(bal)}</td></tr>
<tr><td class=l>रजिस्टर में दिख रहा बाकी</td><td class=red>₹{f(reg)}</td></tr><tr><td class=l>फ़र्क (31-Aug की एंट्री पर)</td><td class=red>₹{f(bal-reg)}</td></tr></table>
<div class="box warn">31-Aug की एंट्री के बाद रजिस्टर में बाकी ₹3,58,818 लिखा है, जबकि 5,41,290 − 50,500 = ₹4,90,790 होना चाहिए। ₹1,31,972 का फ़र्क है – इसकी जाँच करनी है।</div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{body}</body></html>","/tmp/ch/Sonu_Singh_Ranideva_Khata_Aug2026_19Dec2026.pdf")
print(bal,reg,fuel,cash)
