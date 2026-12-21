import sys
sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/x']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
import openpyxl
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
ws=openpyxl.load_workbook('/tmp/rc36/rg16.xlsx',data_only=True)['Party Credit Accounts']
rows=[[c.value for c in r][:7] for r in ws.iter_rows(min_row=2) if r[1].value and 'moon' in str(r[1].value).lower()]
f=lambda v:'{:,.2f}'.format(v) if v else '–'
bal=0;tr='';td=0;tc=0
for d,n,c,dr,cr,F,s in rows:
    dr=dr or 0;cr=cr or 0
    if 'round-off' in str(c): bal-=cr;tc+=cr
    if 'sudhar' in str(c) or 'round-off' in str(c):
        tr+=f"<tr><td>{d:%d-%m-%Y}</td><td class=l>{c} </td><td>–</td><td>{f(cr)}</td><td><b>{f(bal)}</b></td><td>{f(F)}</td></tr>";continue
    bal+=dr-cr;td+=dr;tc+=cr
    tr+=f"<tr><td>{d:%d-%m-%Y}</td><td class=l>{c}</td><td>{f(dr)}</td><td>{f(cr)}</td><td><b>{f(bal)}</b></td><td>{f(F)}</td></tr>"
reg=rows[-1][5]
body=f"""{LH}<h2 style='text-align:center'>मून सिंह (संध्या देवी) का खाता – शुरू से 21-12-2026 तक</h2>
<div class=box>पंप को मून सिंह का पैसा लौटाना था। उन्होंने तेल (डीज़ल/पेट्रोल) और कैश लेकर यह बाकी घटाया।</div>
<h3>1. जुलाई 2026 तक (पुरानी फ़ाइल से)</h3><table><tr><th class=l>विवरण</th><th>रकम ₹</th></tr>
<tr><td class=l>संध्या देवी / मून सिंह से पंप को मिला (लैंडलॉर्ड खाता)</td><td>5,00,000.00</td></tr>
<tr><td class=l>30-07-2026 तक लौटाया / तेल-कैश दिया (इसमें सितंबर 2025 में रामबांध रोड: डीज़ल 1,500 + खाते में 15,000 भी)</td><td>2,74,436.00</td></tr>
<tr class=tot><td class=l>31-07-2026 को पंप पर बाकी</td><td>2,25,564.00</td></tr></table>
<h3>2. 1-Aug-2026 से आज तक (रजिस्टर से)</h3><table><tr><th>तारीख</th><th class=l>विवरण</th><th>जमा ₹</th><th>लिया / घटा ₹</th><th>बाकी (जोड़ से) ₹</th><th>रजिस्टर बाकी ₹</th></tr>{tr}
<tr class=tot><td></td><td class=l>कुल</td><td>{f(td)}</td><td>{f(tc)}</td><td>{f(bal)}</td><td>{f(reg)}</td></tr></table>
<h3>सारांश</h3><table><tr><td class=l>कुल मिला (शुरू से)</td><td>₹5,00,000.00</td></tr><tr><td class=l>जुलाई 2026 तक लौटाया</td><td>₹2,74,436.00</td></tr><tr><td class=l>1-Aug-2026 का बाकी</td><td>₹{f(td)}</td></tr><tr><td class=l>1-Aug से कुल लिया (तेल + कैश)</td><td>₹{f(tc)}</td></tr>
<tr class=tot><td class=l>पंप पर मून सिंह का बाकी (जोड़-घटाव से)</td><td>₹{f(bal)}</td></tr><tr><td class=l>रजिस्टर में बाकी</td><td>₹{f(reg)}</td></tr></table>
{'' if abs(bal-reg)<1 else '''<div class="box warn">28-09-2026 को ट्रैक्टर डीज़ल ₹500 लिखा है पर रजिस्टर के बाकी में घटा नहीं, इसलिए ₹'''+f(reg-bal)+''' का फ़र्क है। पुरानी फ़ाइल की पार्टी-सूची में मून सिंह का 31-Jul बाकी ₹2,53,861 लिखा है, जबकि लैंडलॉर्ड खाते से ₹2,25,564 आता है – ₹28,297 का फ़र्क; रजिस्टर ₹2,25,564 से चल रहा है।</div>'''}
<div style='display:flex;justify-content:space-between;margin-top:30px'><div>पार्टी के हस्ताक्षर: ____________</div><div>For VANSHIDHAR PETROLEUM<br><br>Dharmendra Kumar Singh (Manager)</div></div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:10.5px}} td,th{{padding:3px 5px !important}}</style></head><body>{body}</body></html>","/tmp/ch/Moon_Singh_Khata_Shuru_se_21Dec2026.pdf")
print(bal,reg)
