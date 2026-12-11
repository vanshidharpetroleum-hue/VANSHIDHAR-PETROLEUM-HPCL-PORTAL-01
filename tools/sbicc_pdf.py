import sys,datetime; sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/ch']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
import openpyxl
ws=openpyxl.load_workbook('/tmp/rc36/rg16.xlsx',data_only=True)['SBI CC Bank Ledger']
rows=[r for r in ws.iter_rows(min_row=3,values_only=True) if isinstance(r[0],datetime.datetime)]
mon={};h="<table><tr><th>#</th><th class=l>तारीख</th><th class=l>विवरण</th><th>जमा (₹)</th><th>निकासी (₹)</th><th>बैलेंस (₹)</th></tr>"
for i,r in enumerate(rows,1):
    c,d=float(r[3] or 0),float(r[4] or 0);k=r[0].strftime('%m-%Y');m=mon.setdefault(k,[0,0,0]);m[0]+=c;m[1]+=d;m[2]=r[5]
    h+=f"<tr><td>{i}</td><td class=l>{r[0]:%d-%m-%Y}</td><td class=l>{r[2]}{' <b>(सिर्फ़ रिकॉर्ड)</b>' if r[6]=='Record' else ''}</td><td>{ind(c) if c else '-'}</td><td>{ind(d) if d else '-'}</td><td>{ind(r[5])}</td></tr>"
h+="</table>"
nm={'08':'अगस्त','09':'सितंबर','10':'अक्टूबर','11':'नवंबर','12':'दिसंबर'}
s="<table><tr><th class=l>महीना</th><th>जमा (₹)</th><th>निकासी (₹)</th><th>महीने के अंत का बैलेंस (₹)</th></tr>"
tc=td=0
for k,v in mon.items(): tc+=v[0];td+=v[1];s+=f"<tr><td class=l>{nm[k[:2]]} 2026</td><td>{ind(v[0])}</td><td>{ind(v[1])}</td><td>{ind(v[2])}</td></tr>"
s+=f"<tr class=tot><td class=l>कुल</td><td>{ind(tc)}</td><td>{ind(td)}</td><td>₹{ind(rows[-1][5])}</td></tr></table>"
b=f"<div class=hd><h1>SBI CC खाता (45496939063): पूरा विवरण</h1><div>वंशीधर पेट्रोलियम, HPCL पंसा · 24-08-2026 से 11-12-2026 तक · स्रोत: रजिस्टर</div></div><h2>महीने-वार सारांश</h2>{s}<div class=box>आज का बैलेंस (रजिस्टर): <b>₹{ind(rows[-1][5])}</b></div><h2 style='margin-top:16px'>सारी एंट्री ({len(rows)})</h2>{h}"
b+="<div class=note>• 9 से 11 दिसंबर का UPI अभी नहीं जुड़ा है (DSR नहीं आया)।<br>• बैंक ने नवंबर का ब्याज ₹21,554 काटा है, जो रजिस्टर में अभी नहीं चढ़ा है।<br>• \"सिर्फ़ रिकॉर्ड\" वाली एंट्री मालिक का पैसा है और पंप के खर्च में नहीं गिनी गई है।</div><div class=ft><span>तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर) · 11-12-2026</span><span>हस्ताक्षर: ____________</span></div>"
render(f"<html><head><meta charset=utf-8><style>{CSS} tr{{page-break-inside:avoid}} td{{white-space:nowrap}} td.l+td.l{{white-space:normal}}</style></head><body>{b}</body></html>","/tmp/ch/SBI_CC_Khata_11Dec2026.pdf")
print(len(rows),mon)
