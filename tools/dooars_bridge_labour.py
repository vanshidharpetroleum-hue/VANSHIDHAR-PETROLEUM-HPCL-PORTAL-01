import openpyxl,sys
sys.argv=['x'];exec(open('/home/claude/hr/hr.py').read().split('# ---------- DSR')[0])
wb=openpyxl.load_workbook('/mnt/user-data/uploads/f1403ce3-ASHWINI_SINGH_DOOARS_CONSTRUCTION_BUILD_A_BRIDGE_WORKS.xlsx',data_only=True);ws=wb['Payment Sheet']
adv=[]
for row in ws.iter_rows(values_only=True):
    v=[x for x in row if x is not None]
    if len(v)>=5 and isinstance(v[0],int) and hasattr(v[3],'day'):adv.append(v[:5])
src={}
for a in adv:src[a[4].strip()]=src.get(a[4].strip(),0)+a[2]
nm={'Pump':'पंप से','Aks':'अश्विनी सिंह (AKS)','Rahul':'राहुल'}
rows=''.join(f"<tr><td>{a[0]}</td><td>{a[3]:%d-%m-%Y}</td><td class=l>{a[1]}</td><td class=l>{nm.get(a[4].strip(),a[4])}</td><td>{ind(a[2])}</td></tr>" for a in adv)
mon=[('फ़रवरी 2026',57915,12160,45755),('मार्च 2026',139982,44990,91552),('अप्रैल 2026',247561,52000,195561),('मई 2026',251422,81880,169542),('जून 2026',227867,49500,178367),('जुलाई 2026',78890,0,78890)]
mt=''.join(f"<tr><td class=l>{a}</td><td>{ind(b)}</td><td>{ind(c)}</td><td>{ind(d)}</td></tr>" for a,b,c,d in mon)
st=''.join(f"<tr><td class=l>{nm.get(k,k)}</td><td>{ind(v)}</td></tr>" for k,v in src.items())
H=top('डुआर्स कंस्ट्रक्शन – ब्रिज वर्क्स (लेबर) खाता','M/s मिठी कंस्ट्रक्शन / अश्विनी कुमार सिंह · Dooars Construction Road Works','22-12-2026')+f"""
<div class=kp><div class=k><div class=a>कुल लेबर बिल (फ़रवरी–जुलाई)</div><div class=b>₹10,03,637</div></div><div class='k g'><div class=a>मिला (डुआर्स + राहुल)</div><div class=b>₹9,27,000</div></div><div class='k r'><div class=a>डुआर्स पर बाकी</div><div class=b>₹76,637</div></div></div>
<h2>1. महीने-वार लेबर बिल</h2><table><tr><th class=l>महीना</th><th>कुल लेबर बिल ₹</th><th>एडवांस ₹</th><th>बाकी पेमेंट ₹</th></tr>{mt}<tr class=t><td class=l>कुल</td><td>10,03,637</td><td>2,40,530</td><td>7,59,667</td></tr></table>
<h2>2. मिला पैसा – डुआर्स कंस्ट्रक्शन और राहुल सिंह</h2><table><tr><th class=l>तारीख</th><th class=l>विवरण</th><th>रकम ₹</th></tr>
<tr><td class=l>24-04 से 10-05-2026</td><td class=l>राहुल सिंह – लेबर एडवांस</td><td>36,000</td></tr>
<tr><td class=l>12-05-2026</td><td class=l>Dooars Construction Bridge Works RTGS 5107</td><td>1,98,000</td></tr>
<tr><td class=l>02-07-2026</td><td class=l>Dooars Construction Bridge Works RTGS 5107</td><td>1,48,500</td></tr>
<tr><td class=l>19-07-2026</td><td class=l>Dooars Construction Bridge Works RTGS 5107</td><td>1,98,000</td></tr>
<tr><td class=l>11-08-2026</td><td class=l>Dooars Construction RTGS</td><td>1,98,000</td></tr>
<tr><td class=l>29-10-2026</td><td class=l>Dooars Construction NEFT (UTR HDFCH01362122650)</td><td>1,48,500</td></tr>
<tr class=t><td class=l colspan=2>कुल मिला</td><td>9,27,000</td></tr></table>
<h2>3. डुआर्स पर बाकी</h2><table><tr><td class=l>कुल लेबर बिल (फ़रवरी–जुलाई)</td><td>₹10,03,637</td></tr><tr><td class=l>− मिला (डुआर्स ₹8,91,000 + राहुल ₹36,000)</td><td>₹9,27,000</td></tr><tr class=t><td class=l>डुआर्स कंस्ट्रक्शन से लेना बाकी</td><td class=red>₹76,637</td></tr></table>
<div class=box>अगस्त–अक्टूबर की लेबर शीट फ़ाइल में नहीं है; उस महीने का काम हो तो जोड़ना होगा। MNB Works RA Bill 01 (PCC ₹1,495 + RCC ₹1,78,635 + TMT ₹3,40,200) का कुल <b>₹5,20,330</b> है, यह जानकारी के लिए दिया है।</div>
<h2>4. लेबर को पैसा किसने दिया</h2><div class=two><div><table><tr><th class=l>किसने</th><th>₹</th></tr>{st}<tr class=t><td class=l>कुल दिया</td><td>{ind(sum(src.values()))}</td></tr></table></div><div><div class='box r'><b>पंप का पैसा लगा है:</b> लेबर को दिए गए पैसे में बड़ा हिस्सा पंप से गया है। डुआर्स से बाकी पैसा आते ही पंप के खाते में वापस डालें।</div></div></div>
<h2 class=pb>5. लेबर को एडवांस / पेमेंट की पूरी लिस्ट</h2><table><tr><th style=width:6%>क्र.</th><th style=width:14%>तारीख</th><th class=l>विवरण</th><th class=l style=width:18%>किसने दिया</th><th style=width:13%>रकम ₹</th></tr>{rows}<tr class=t><td colspan=4 class=l>कुल</td><td>{ind(sum(a[2] for a in adv))}</td></tr></table>
<div class=ft><span>स्रोत: ASHWINI SINGH DOOARS CONSTRUCTION BUILD A BRIDGE WORKS.xlsx · तैयार: धर्मेन्द्र कुमार सिंह</span><span>हस्ताक्षर: ______________</span></div>"""
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch();pg=b.new_page();pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{H}</body></html>");pg.pdf(path='/home/claude/hr/Dooars_Bridge_Works_Labour_Khata_22Dec2026.pdf',format='A4',print_background=True);b.close()
print(src,sum(src.values()))
