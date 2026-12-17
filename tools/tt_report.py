import sys; sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/ch']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
T=lambda h,rows:"<table><tr>"+"".join(f"<th class={'l' if i==0 else ''}>{x}</th>" for i,x in enumerate(h))+"</tr>"+"".join("<tr>"+"".join(f"<td class={'l' if i==0 else ''}>{x}</td>" for i,x in enumerate(r))+"</tr>" for r in rows)+"</table>"
b=LH+"<h2 style='text-align:center'>TANKER RECEIPT / DECANTATION REPORT</h2>"
b+=T(["Vivran","Detail"],[["Invoice No.","9027247699 (16-12-2026, 4:41 PM)"],["Indent No.","26047121"],["Supply location","Bokaro Depot"],["Tank lorry","JH10AS4941 (Kumar)"],["Product","MS 4,000 L + HSD 8,000 L"],["Invoice amount","₹12,10,302.58"],["Decantation","17-12-2026"]])
b+="<h2>1. Tanker compartment dip (Invoice vs Pump par)</h2>"+T(["Compartment","Invoice dip (cm)","Pump par dip (cm)","Fark (cm)"],[["1","113.9","113.6","−0.3"],["2","112.4","112.3","−0.1"],["3","112.5","112.4","−0.1"],["Kul","","","−0.5"]])
b+="<h2>2. Density</h2>"+T(["Product","Invoice density","Observed density","Temp (°C)","Density @15°C (pump)"],[["MS (Petrol)","748.4","744","20.5","748.9"],["HSD (Diesel)","829.8","825","21.0","829.2"]])
b+="<h2>3. Tank stock – tanker utarne se pehle aur baad</h2>"+T(["Product","Pehle dip","Pehle stock (L)","+ Tanker (L)","Hona chahiye (L)","Baad dip","Asli stock (L)","Kami (L)"],[["HSD (Diesel)","19.0 cm","1,168","8,000","9,168","77.5 cm","8,926","−242"],["MS (Petrol)","55.5 cm","3,653","4,000","7,653","91.8 cm","7,610","−43"]])
b+="<div class=box>Diesel me <b>242 L (3.0%)</b> aur petrol me <b>43 L (1.1%)</b> kam nikla. Tanker compartment dip me sirf 0.5 cm ka fark hai, isliye diesel ki kami ki jaanch zaroori hai (tank calibration / decantation ke samay bikri / pipeline).</div>"
b+="<div class=ft style='margin-top:26px'><span>Driver ka hastakshar: ____________</span><span>For VANSHIDHAR PETROLEUM<br><br><br>Dharmendra Kumar Singh (Manager)</span></div>"
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:11px}} td,th{{padding:3px 5px !important}} h2{{margin:8px 0 4px !important}}</style></head><body>{b}</body></html>","/tmp/ch/Tanker_Decantation_17Dec2026.pdf")
