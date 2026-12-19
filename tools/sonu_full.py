import sys
sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/x']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
import openpyxl
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
ws=openpyxl.load_workbook('/tmp/rc36/rg16.xlsx',data_only=True)['Party Credit Accounts']
rows=[[c.value for c in r][:7] for r in ws.iter_rows(min_row=2) if r[1].value and 'sonu' in str(r[1].value).lower()]
f=lambda v:'{:,.2f}'.format(v) if v else '–'
main=[r for r in rows if r[6]!='Record' or 'Ashwini' in (r[2] or '')]
sub=[r for r in rows if r[6]=='Record' and 'Ashwini' not in (r[2] or '')]
bal=0;tr='';tc=0
for d,n,c,dr,cr,F,s in main:
    dr=dr or 0;cr=cr or 0;bal+=dr-cr
    if dr==0: tc+=cr
    tr+=f"<tr><td>{d:%d-%m-%Y}</td><td class=l>{c}</td><td>{f(dr)}</td><td>{f(cr)}</td><td><b>{f(bal)}</b></td><td>{f(F)}</td></tr>"
reg=main[-1][5]
sb='';b2=0
for d,n,c,dr,cr,F,s in sub:
    b2+=(dr or 0)-(cr or 0);sb+=f"<tr><td>{d:%d-%m-%Y}</td><td class=l>{c}</td><td>{f(dr)}</td><td>{f(cr)}</td><td>{f(b2)}</td></tr>"
body=f"""{LH}<h2 style='text-align:center'>सोनू सिंह रानीदेवा – ₹7,00,000 का पूरा हिसाब (शुरू से 19-12-2026 तक)</h2>
<div class=box>सोनू सिंह रानीदेवा से पंप को ₹7,00,000 मिले थे। पंप ने कैश/खाते से लौटाया और उन्होंने डीज़ल-पेट्रोल लेकर बाकी घटाया।</div>
<h3>1. जुलाई 2026 तक (पुरानी फ़ाइल से)</h3><table><tr><th>तारीख</th><th class=l>विवरण</th><th>रकम ₹</th><th>बाकी ₹</th></tr>
<tr><td>–</td><td class=l>सोनू सिंह रानीदेवा से पंप को मिला</td><td>7,00,000.00</td><td>7,00,000.00</td></tr>
<tr><td>28-01-2026</td><td class=l>अश्विनी सिंह ने सोनू रानीदेवा के खाते में ट्रांसफ़र किया</td><td>− 50,000.00</td><td>6,50,000.00</td></tr>
<tr><td>08-05-2026</td><td class=l>सोनू रानीदेवा रोड वर्क्स (खाते से)</td><td>− 1,08,710.00</td><td>5,41,290.00</td></tr>
<tr class=tot><td></td><td class=l>31-07-2026 को पंप पर बाकी</td><td></td><td>5,41,290.00</td></tr></table>
<h3>2. 1-Aug-2026 से आज तक (रजिस्टर से)</h3>
<table><tr><th>तारीख</th><th class=l>विवरण</th><th>जमा ₹</th><th>लौटाया / तेल ₹</th><th>बाकी (जोड़ से) ₹</th><th>रजिस्टर बाकी ₹</th></tr>{tr}
<tr class=tot><td></td><td class=l>कुल (1-Aug से)</td><td></td><td>{f(tc)}</td><td>{f(bal)}</td><td>{f(reg)}</td></tr></table>
<h3>3. सारांश</h3><table>
<tr><td class=l>कुल मिला</td><td>₹7,00,000.00</td></tr>
<tr><td class=l>जुलाई 2026 तक लौटाया (50,000 + 1,08,710)</td><td>₹1,58,710.00</td></tr>
<tr><td class=l>1-Aug से लौटाया / तेल दिया</td><td>₹{f(tc)}</td></tr>
<tr><td class=l>कुल लौटाया</td><td>₹{f(158710+tc)}</td></tr>
<tr class=tot><td class=l>पंप पर सोनू का बाकी (जोड़-घटाव से)</td><td>₹{f(bal)}</td></tr>
<tr><td class=l>रजिस्टर में दिख रहा बाकी</td><td class=red>₹{f(reg)}</td></tr></table>
<div class="box warn">31-08-2026: 5,41,290 − 50,500 = ₹4,90,790 होना चाहिए, पर रजिस्टर में ₹3,58,818 लिखा है – ₹{f(bal-reg)} का फ़र्क। अगर अगस्त में सोनू को ₹1,31,972 और दिए गए थे तो उसकी एंट्री चाहिए, वरना असली बाकी ₹{f(bal)} है। ₹7 लाख कब और किस खाते में आया, यह पुरानी फ़ाइल में दर्ज नहीं है।</div>
<h3>4. अलग छोटा खाता (सोनू बड़िहा / रिकॉर्ड)</h3><table><tr><th>तारीख</th><th class=l>विवरण</th><th>जमा ₹</th><th>लिया ₹</th><th>बाकी ₹</th></tr>{sb}</table>
<div style='display:flex;justify-content:space-between;margin-top:30px'><div>पार्टी के हस्ताक्षर: ____________</div><div>For VANSHIDHAR PETROLEUM<br><br>Dharmendra Kumar Singh (Manager)</div></div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:10.5px}} td,th{{padding:3px 5px !important}}</style></head><body>{body}</body></html>","/tmp/ch/Sonu_Singh_Ranideva_7Lakh_Hisaab_19Dec2026.pdf")
print(bal,reg,tc,b2)
