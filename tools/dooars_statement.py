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
MON=[('Jul-2025', 60, 5658, 5658), ('Sep-2025', 450, 42435, 42435), ('Oct-2025', 900, 84870, 84870), ('Nov-2025', 3738.01, 352494.4, 400000), ('Dec-2025', 3586.21, 338211.92, 750000), ('Jan-2026', 20772.37, 1959005, 1600000), ('Feb-2026', 23137.85, 2182022.65, 2500000), ('Mar-2026', 14020.1, 1330903.77, 600000), ('Apr-2026', 12505.71, 1179318.77, 1600000), ('May-2026', 6349.37, 620985.59, 800000), ('Jun-2026', 6005.48, 613606.91, 0), ('Jul-2026', 3045.96, 311289.74, 975000), ('Aug-2026', 800, 81736, 0), ('Oct-2026', 5999.7, 612749.36, 400000), ('Nov-2026', 2300, 234899, 400000), ('Dec-2026', 10000, 1021300, 800000)]
PAY=[('16-07-2025', 5658), ('07-09-2025', 42435), ('10-10-2025', 63652.5), ('14-10-2025', 21217.5), ('11-11-2025', 400000), ('22-12-2025', 350000), ('31-12-2025', 400000), ('09-01-2026', 500000), ('16-01-2026', 600000), ('29-01-2026', 500000), ('05-02-2026', 600000), ('11-02-2026', 700000), ('19-02-2026', 600000), ('26-02-2026', 600000), ('18-03-2026', 600000), ('01-04-2026', 600000), ('11-04-2026', 500000), ('22-04-2026', 500000), ('08-05-2026', 500000), ('22-05-2026', 300000), ('28-06-2026', 250000), ('11-07-2026', 600000), ('Jul-2026', 125000), ('27-10-2026', 400000), ('30-11-2026', 400000), ('15-12-2026', 400000), ('22-12-2026', 400000)]

run=0;mt="<table><tr><th class=l>Month</th><th>HSD (L)</th><th>Diesel bill (₹)</th><th>Payment (₹)</th><th>Balance (₹)</th></tr>"
TL=TB=TP=0
for m,l,b,p in MON:
    run+=b-p;TL+=l;TB+=b;TP+=p
    mt+=f"<tr><td class=l>{m}</td><td>{INR(l)}</td><td>{INR(b)}</td><td>{INR(p) if p else '-'}</td><td>{INR(abs(run))} {'Dr' if run>0 else 'Cr'}</td></tr>"
mt+=f"<tr class=tot><td class=l>TOTAL</td><td>{INR(TL)}</td><td>{INR(TB)}</td><td>{INR(TP)}</td><td>{INR(abs(run))} {'Dr' if run>0 else 'Cr'}</td></tr></table>"
half=(len(PAY)+1)//2
def pt(L,o):return "<table><tr><th>#</th><th class=l>Date</th><th>Amount (₹)</th></tr>"+''.join(f"<tr><td>{i+o}</td><td class=l>{d}</td><td>{INR(a)}</td></tr>" for i,(d,a) in enumerate(L,1))+"</table>"
b=f"""<div style='border-bottom:4px solid #c8102e;padding-bottom:8px;display:flex;align-items:center;gap:14px'>
<div style='width:62px;height:62px;border-radius:50%;background:#0b3a7e;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:22px;border:3px solid #c8102e'>VP</div>
<div style='flex:1'><div style='font-size:26px;font-weight:800;color:#0b3a7e;letter-spacing:1px'>VANSHIDHAR PETROLEUM</div>
<div style='font-size:12px;color:#c8102e;font-weight:700'>Authorised Dealer: Hindustan Petroleum Corporation Limited (HPCL)</div>
<div style='font-size:11px;color:#333'>Pansa, Haidarnagar, Distt. Palamu, Jharkhand · Mob: 6200656931 · Email: vanshidharpetroleum@gmail.com</div></div>
<div style='text-align:right;font-size:11px;color:#333'>Prop.: Ashwini Kumar Singh</div></div>
<div style='border-bottom:1px solid #0b3a7e;margin-top:2px'></div>
<div style='text-align:center;margin:6px 0 4px'><span style='font-size:15px;font-weight:800;color:#0b3a7e;border:2px solid #0b3a7e;padding:2px 18px;letter-spacing:2px'>ACCOUNT STATEMENT</span></div>
<div style='display:flex;justify-content:space-between;font-size:11px;margin:4px 0'><div><b>To,</b><br>M/s Dooars Construction Company<br>Bhajniya to Haider Nagar Road Works</div><div style='text-align:right'><b>Period:</b> July 2025 to 24-12-2026<br><b>Date:</b> 24-12-2026</div></div>
<p style='font-size:11px'>Dear Sir,<br>Please find below the complete statement of High Speed Diesel (HSD) supplied to your company and payments received, from the start of work till date.</p>
<h2>1. Summary</h2><table><tr><th class=l>Particulars</th><th>Amount (₹)</th></tr>
<tr><td class=l>Total HSD (Diesel) supplied – {INR(TL)} L</td><td>{INR(TB)}</td></tr><tr><td class=l>Total payment received (NEFT / RTGS)</td><td>{INR(TP)}</td></tr>
<tr class=tot><td class=l>Balance payable by Dooars Construction (as on 24-12-2026)</td><td>₹{INR(run)} Dr</td></tr></table>
<h2>2. Month-wise statement – Road Works (Diesel)</h2>{mt}
<h2 style="page-break-before:always;margin-top:0">3. Payments received ({len(PAY)} entries)</h2><div style='display:flex;gap:10px'><div style='flex:1'>{pt(PAY[:half],0)}</div><div style='flex:1'>{pt(PAY[half:],half)}</div></div>
<h2>4. Bridge Works (Labour) – separate account</h2><table><tr><th class=l>Particulars</th><th>Amount (₹)</th></tr><tr><td class=l>Total labour payment (Feb–Jul 2026)</td><td>10,03,637.00</td></tr><tr><td class=l>Received (Dooars ₹8,91,000 + Rahul Singh ₹36,000)</td><td>9,27,000.00</td></tr><tr class=tot><td class=l>Balance payable – Bridge Works</td><td>₹76,637.00 Dr</td></tr></table>
<div class=box><b>Total payable by Dooars Construction:</b> Road Works ₹{INR(run)} + Bridge Works ₹76,637.00 = <b>₹{INR(run+76637)}</b></div>
<p style='font-size:10px'>Kindly verify and acknowledge. For any discrepancy, please contact us within 7 days.</p>
<div class=ft style="margin-top:8px"><span>Receiver's signature: ____________</span><span>For VANSHIDHAR PETROLEUM<br>Dharmendra Kumar Singh (Manager)</span></div><div style="position:fixed;bottom:0;left:0;right:0;border-top:3px solid #0b3a7e;text-align:center;font-size:10px;color:#555;padding-top:4px">Petrol · Diesel · Lubricants &nbsp;|&nbsp; Pansa, Haidarnagar, Palamu &nbsp;|&nbsp; 6200656931</div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:9.5px}} p{{margin:4px 0}} td,th{{padding:1px 4px !important;line-height:1.15}} .box{{padding:4px 8px !important;margin:4px 0 !important}} h2{{margin:8px 0 4px !important}}</style></head><body>{b}</body></html>","/tmp/ch/Dooars_Construction_Statement_Jul2025_to_24Dec2026.pdf")
