import sys,re,datetime; sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/ch']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
FT='<div style="position:fixed;bottom:0;left:0;right:0;border-top:3px solid #0b3a7e;text-align:center;font-size:10px;color:#555;padding-top:4px">Petrol · Diesel · Lubricants &nbsp;|&nbsp; Pansa, Haidarnagar, Palamu &nbsp;|&nbsp; 6200656931</div>'
E_=[("03-11-2026","HSD supply (after previous advance adjusted)",38258,0),
("20-11-2026","HSD 1,500 L x 102.13 (invoices 289743–289748)",153195,0),
("30-11-2026","Payment received – HDFC NEFT to SBI CC",0,400000),
("30-11-2026","Ledger reconciliation adjustment",817,0),
("02-12-2026","HSD 1,500 L x 102.13",153195,0),
("03-12-2026","HSD 1,500 L x 102.13 (6 x 250 L, invoices 289805–289810)",153195,0),
("15-12-2026","Payment received – NEFT UTR HDFCH01475705182 (SBI CC)",0,400000),
("15-12-2026","HSD 500 L x 102.13 (receipts 1512262018, 1512262020)",51065,0),
("16-12-2026","HSD 500 L x 102.13 (invoices 289820, 289821)",51065,0)]
bal=0;td=tc=0
t="<table><tr><th>#</th><th class=l>Date</th><th class=l>Particulars</th><th>Debit – Supply (₹)</th><th>Credit – Payment (₹)</th><th>Balance (₹)</th></tr>"
for i,(d,p,dr,cr) in enumerate(E_,1):
    bal+=dr-cr;td+=dr;tc+=cr
    t+=f"<tr><td>{i}</td><td class=l>{d}</td><td class=l>{p}</td><td>{ind(dr) if dr else '-'}</td><td>{ind(cr) if cr else '-'}</td><td>{ind(abs(bal))} {'Dr' if bal>0 else 'Cr'}</td></tr>"
t+=f"<tr class=tot><td></td><td class=l colspan=2>TOTAL</td><td>{ind(td)}</td><td>{ind(tc)}</td><td>₹{ind(abs(bal))} {'Dr' if bal>0 else 'Cr'}</td></tr></table>"
sm=f"<table><tr><th class=l>Summary</th><th>Amount (₹)</th></tr><tr><td class=l>Total HSD supplied (3-Nov to 16-Dec)</td><td>{ind(td-817)}</td></tr><tr><td class=l>Reconciliation adjustment</td><td>817</td></tr><tr><td class=l>Total payments received (2 x NEFT)</td><td>{ind(tc)}</td></tr><tr class=tot><td class=l>Advance balance with Vanshidhar Petroleum (as on 16-12-2026)</td><td>₹{ind(-bal)} Cr</td></tr></table>"
b=f"""{LH}<div style='display:flex;justify-content:space-between;margin:10px 0'><div><b>Party:</b> M/s Dooars Construction Company</div><div style='text-align:right'><b>Statement period:</b> 03-11-2026 to 16-12-2026<br><b>Date:</b> 16-12-2026</div></div>
<h2 style='text-align:center'>PARTY LEDGER / ACCOUNT STATEMENT</h2>{t}<h2>Summary</h2>{sm}
<p style='margin-top:10px'>Dr = amount receivable from Dooars Construction &nbsp;·&nbsp; Cr = advance of Dooars Construction lying with us. Kindly verify and confirm the balance.</p>
<div class=ft style="margin-top:28px"><span>Party's signature: ____________</span><span>For VANSHIDHAR PETROLEUM<br><br><br>Dharmendra Kumar Singh (Manager)</span></div>{FT}"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:11px}} td,th{{padding:3px 5px !important}} h2{{margin:8px 0 4px !important}}</style></head><body>{b}</body></html>","/tmp/ch/Dooars_Construction_Ledger_16Dec2026.pdf")
print(bal)
