import sys; sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/ch']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
def INR(x):
    a=f"{x:.2f}";ip,dp=a.split('.')
    if len(ip)>3:
        h,t=ip[:-3],ip[-3:];g=[]
        while len(h)>2:g.insert(0,h[-2:]);h=h[:-2]
        if h:g.insert(0,h)
        ip=','.join(g)+','+t
    return ip+'.'+dp
rows=[("24-12-2026","11:35:43","Bill 302961","1","HSD (Diesel)",250,102.13),
("24-12-2026","11:46:13","Bill 302968","1","HSD (Diesel)",250,102.13),
("24-12-2026","11:57:50","Bill 302976","1","HSD (Diesel)",250,102.13),
("24-12-2026","12:08:23","Bill 302981","1","HSD (Diesel)",250,102.13)]
t="<table><tr><th>#</th><th class=l>Date</th><th class=l>Time</th><th class=l>Receipt / Invoice No.</th><th>Nozzle</th><th class=l>Product</th><th>Qty (L)</th><th>Rate (₹/L)</th><th>Amount (₹)</th></tr>"
q=a=0
for i,(d,tm,no,nz,pr,l,r) in enumerate(rows,1):
    q+=l;a+=l*r;t+=f"<tr><td>{i}</td><td class=l>{d}</td><td class=l>{tm}</td><td class=l>{no}</td><td>{nz}</td><td class=l>{pr}</td><td>{l:.2f}</td><td>{r:.2f}</td><td>{INR(l*r)}</td></tr>"
t+=f"<tr class=tot><td></td><td class=l colspan=5>TOTAL</td><td>{q:.2f}</td><td></td><td>₹{INR(a)}</td></tr></table>"
acc="<table><tr><th class=l>Date</th><th class=l>Particulars</th><th>Debit (₹)</th><th>Credit (₹)</th><th>Balance (₹)</th></tr>"
acc+="<tr><td class=l>30-11-2026</td><td class=l>Opening balance – advance after NEFT ₹4,00,000</td><td></td><td></td><td>2,07,730.00 Cr</td></tr>"
acc+="<tr><td class=l>02-12-2026</td><td class=l>HSD 1,500 L</td><td>1,53,195.00</td><td></td><td>54,535.00 Cr</td></tr>"
acc+="<tr><td class=l>03-12-2026</td><td class=l>HSD 1,500 L</td><td>1,53,195.00</td><td></td><td>98,660.00 Dr</td></tr>"
acc+="<tr><td class=l>15-12-2026</td><td class=l>Payment received – NEFT HDFCH01475705182</td><td></td><td>4,00,000.00</td><td>3,01,340.00 Cr</td></tr>"
acc+="<tr><td class=l>15-12-2026</td><td class=l>HSD 500 L</td><td>51,065.00</td><td></td><td>2,50,275.00 Cr</td></tr>"
acc+="<tr><td class=l>16-12-2026</td><td class=l>HSD 1,000 L</td><td>1,02,130.00</td><td></td><td>1,48,145.00 Cr</td></tr>"
acc+="<tr><td class=l>17-12-2026</td><td class=l>HSD 1,000 L (Ref 2062)</td><td>1,02,130.00</td><td></td><td>46,015.00 Cr</td></tr>"
acc+="<tr><td class=l>19-12-2026</td><td class=l>HSD 1,500 L (Ref 2064)</td><td>1,53,195.00</td><td></td><td>1,07,180.00 Dr</td></tr>"
acc+="<tr><td class=l>20-12-2026</td><td class=l>HSD 500 L (Ref 2065)</td><td>51,065.00</td><td></td><td>1,58,245.00 Dr</td></tr>"
acc+="<tr><td class=l>22-12-2026</td><td class=l>Payment received – NEFT HDFCH01488749829</td><td></td><td>4,00,000.00</td><td>2,41,755.00 Cr</td></tr>"
acc+="<tr><td class=l>23-12-2026</td><td class=l>HSD 1,000 L (this bill, Ref 2066)</td><td>1,02,130.00</td><td></td><td>1,39,625.00 Cr</td></tr>"
acc+="<tr class=tot><td class=l colspan=2>December total</td><td>8,68,105.00</td><td>8,00,000.00</td><td>1,39,625.00 Cr</td></tr>"
acc+="<tr class=tot><td class=l colspan=4>Advance balance available with Vanshidhar Petroleum (after this bill)</td><td>₹1,39,625.00 Cr</td></tr></table>"
b=f"""<div style='border-bottom:4px solid #c8102e;padding-bottom:8px;display:flex;align-items:center;gap:14px'>
<div style='width:62px;height:62px;border-radius:50%;background:#0b3a7e;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:22px;border:3px solid #c8102e'>VP</div>
<div style='flex:1'><div style='font-size:26px;font-weight:800;color:#0b3a7e;letter-spacing:1px'>VANSHIDHAR PETROLEUM</div>
<div style='font-size:12px;color:#c8102e;font-weight:700'>Authorised Dealer: Hindustan Petroleum Corporation Limited (HPCL)</div>
<div style='font-size:11px;color:#333'>Pansa, Haidarnagar, Distt. Palamu, Jharkhand · Mob: 6200656931 · Email: vanshidharpetroleum@gmail.com</div></div>
<div style='text-align:right;font-size:11px;color:#333'>Prop.: Ashwini Kumar Singh</div></div>
<div style='border-bottom:1px solid #0b3a7e;margin-top:2px'></div>
<div style='text-align:center;margin:6px 0 2px'><span style='font-size:15px;font-weight:800;color:#0b3a7e;border:2px solid #0b3a7e;padding:2px 18px;letter-spacing:2px'>INVOICE / BILL</span></div><div style='display:flex;justify-content:space-between;margin:4px 0;font-size:11px'><div><b>To,</b><br>M/s Dooars Construction Company<br><br><b>Subject:</b> Diesel (HSD) supply bill – 24 December 2026 (by tanker)</div><div style='text-align:right'><b>Invoice No.:</b> VP/2026-27/2067<br><b>Invoice Date:</b> 24-12-2026<br><b>Supply:</b> HSD in buyer's tanker</div></div>
<p style='font-size:12px'>Dear Sir,<br>Please find below the details of High Speed Diesel (HSD) supplied to your company on 24-12-2026 (taken in your diesel tanker) from our HPCL retail outlet. Kindly arrange the payment / adjust against your advance.</p>
<h2 style="margin-top:4px">1. Supply details</h2>{t}
<div class=box>Amount in words: <b>Rupees One Lakh Two Thousand One Hundred Thirty Only</b> (1,000 L HSD × ₹102.13)</div>
<h2 style='margin-top:8px'>2. Summary – Road Works (July 2025 se 24-12-2026 tak)</h2>
<table><tr><th class=l>Particulars</th><th>Amount (₹)</th></tr>
<tr><td class=l>Total HSD (Diesel) liya – 1,13,671 L (aaj ke 1,000 L sahit)</td><td>1,09,71,486.11</td></tr>
<tr><td class=l>Total payment Dooars Construction ne diya (NEFT/RTGS)</td><td>1,09,57,963.00</td></tr>
<tr class=tot><td class=l>Balance – Dooars Construction se lena (Due)</td><td>₹13,523.11 Dr</td></tr></table>
<p style='font-size:10px;margin-top:4px'>Kindly verify and acknowledge. For any discrepancy, please contact us within 7 days.</p>
<div class=ft style="margin-top:8px"><span>Receiver's signature: ____________</span><span>For VANSHIDHAR PETROLEUM<br>Dharmendra Kumar Singh (Manager)</span></div><div style="position:fixed;bottom:0;left:0;right:0;border-top:3px solid #0b3a7e;text-align:center;font-size:10px;color:#555;padding-top:4px">Petrol · Diesel · Lubricants &nbsp;|&nbsp; Pansa, Haidarnagar, Palamu &nbsp;|&nbsp; 6200656931</div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:9.5px}} p{{margin:4px 0}} td,th{{padding:0px 4px !important;line-height:1.15}} .box{{padding:4px 8px !important;margin:4px 0 !important}} h2{{margin:8px 0 4px !important}}</style></head><body>{b}</body></html>","/tmp/ch/Dooars_Construction_Invoice_24Dec2026_No2067.pdf")
