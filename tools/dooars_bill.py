import sys; sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/ch']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
rows=[("15-12-2026","10:14:46","Smart Connect 1512262018 (Trx 6121504456)","1","HSD (Diesel)",250,102.13),
("15-12-2026","10:23:57","Smart Connect 1512262020 (Trx 6121504463)","1","HSD (Diesel)",250,102.13),
("16-12-2026","09:38:13","Invoice 289820 (Txn 6121608471)","2","HSD (Diesel)",250,102.13),
("16-12-2026","09:44:08","Invoice 289821 (Txn 6121608472)","2","HSD (Diesel)",250,102.13),
("16-12-2026","16:10:15","Bill 301179 (Trns 6121604731)","1","HSD (Diesel)",500,102.13)]
t="<table><tr><th>#</th><th class=l>Date</th><th class=l>Time</th><th class=l>Receipt / Invoice No.</th><th>Nozzle</th><th class=l>Product</th><th>Qty (L)</th><th>Rate (₹/L)</th><th>Amount (₹)</th></tr>"
q=a=0
for i,(d,tm,no,nz,pr,l,r) in enumerate(rows,1):
    q+=l;a+=l*r;t+=f"<tr><td>{i}</td><td class=l>{d}</td><td class=l>{tm}</td><td class=l>{no}</td><td>{nz}</td><td class=l>{pr}</td><td>{l:.2f}</td><td>{r:.2f}</td><td>{l*r:,.2f}</td></tr>"
t+=f"<tr class=tot><td></td><td class=l colspan=5>TOTAL</td><td>{q:.2f}</td><td></td><td>₹{ind(a)}.00</td></tr></table>"
acc="<table><tr><th class=l>Date</th><th class=l>Particulars</th><th>Debit (₹)</th><th>Credit (₹)</th><th>Balance (₹)</th></tr>"
acc+="<tr><td class=l>14-12-2026</td><td class=l>Opening balance (amount due from Dooars)</td><td></td><td></td><td>98,660.00 Dr</td></tr>"
acc+="<tr><td class=l>15-12-2026</td><td class=l>Payment received - NEFT UTR HDFCH01475705182 (SBI CC)</td><td></td><td>4,00,000.00</td><td>3,01,340.00 Cr</td></tr>"
acc+="<tr><td class=l>15-12-2026</td><td class=l>HSD 500 L (receipts 1512262018, 1512262020)</td><td>51,065.00</td><td></td><td>2,50,275.00 Cr</td></tr>"
acc+="<tr><td class=l>16-12-2026</td><td class=l>HSD 500 L (invoices 289820, 289821)</td><td>51,065.00</td><td></td><td>1,99,210.00 Cr</td></tr>"
acc+="<tr class=tot><td class=l colspan=4>Advance balance available with Vanshidhar Petroleum</td><td>₹1,99,210.00 Cr</td></tr></table>"
b=f"""<div style='border-bottom:4px solid #c8102e;padding-bottom:8px;display:flex;align-items:center;gap:14px'>
<div style='width:62px;height:62px;border-radius:50%;background:#0b3a7e;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:22px;border:3px solid #c8102e'>VP</div>
<div style='flex:1'><div style='font-size:26px;font-weight:800;color:#0b3a7e;letter-spacing:1px'>VANSHIDHAR PETROLEUM</div>
<div style='font-size:12px;color:#c8102e;font-weight:700'>Authorised Dealer: Hindustan Petroleum Corporation Limited (HPCL)</div>
<div style='font-size:11px;color:#333'>Pansa, Haidarnagar, Distt. Palamu, Jharkhand · Mob: 6200656931 · Email: vanshidharpetroleum@gmail.com</div></div>
<div style='text-align:right;font-size:11px;color:#333'>Prop.: Ashwini Kumar Singh</div></div>
<div style='border-bottom:1px solid #0b3a7e;margin-top:2px'></div>
<div style='display:flex;justify-content:space-between;margin:10px 0;font-size:12px'><div><b>To,</b><br>M/s Dooars Construction Company<br><br><b>Subject:</b> Diesel (HSD) supply bill – 15 & 16 December 2026</div><div style='text-align:right'><b>Bill No.:</b> VP/DCC/2026-27/1215<br><b>Bill Date:</b> 16-12-2026</div></div>
<p style='font-size:12px'>Dear Sir,<br>Please find below the details of High Speed Diesel (HSD) supplied to your company on 15-12-2026 and 16-12-2026 from our HPCL retail outlet. Kindly arrange the payment / adjust against your advance.</p>
<h2>1. Supply details</h2>{t}
<div class=box>Amount in words: <b>Rupees One Lakh Fifty Three Thousand One Hundred Ninety Five Only</b> (1,500 L HSD × ₹102.13)</div>

<p style='font-size:12px;margin-top:12px'>Kindly verify and acknowledge. For any discrepancy, please contact us within 7 days.</p>
<div class=ft style="margin-top:30px"><span>Receiver's signature: ____________</span><span>For VANSHIDHAR PETROLEUM<br><br><br>Dharmendra Kumar Singh (Manager)</span></div><div style="position:fixed;bottom:0;left:0;right:0;border-top:3px solid #0b3a7e;text-align:center;font-size:10px;color:#555;padding-top:4px">Petrol · Diesel · Lubricants &nbsp;|&nbsp; Pansa, Haidarnagar, Palamu &nbsp;|&nbsp; 6200656931</div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:11px}} td,th{{padding:3px 5px !important}} h2{{margin:8px 0 4px !important}}</style></head><body>{b}</body></html>","/tmp/ch/Dooars_Construction_Bill_15-16Dec2026.pdf")
