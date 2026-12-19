import sys
sys.argv=['x','/tmp/rc36/rg16.xlsx','/tmp/x']
exec(open('/home/claude/scripts/balance_lists.py').read().split('# ---------- Other Party')[0])
src=open('/home/claude/scripts/dooars_bill.py').read()
LH=src[src.index("<div style='border-bottom:4px"):src.index("<div style='display:flex;justify-content:space-between")]
f=lambda v,d=2:f"{v:,.{d}f}"
P={'MS':dict(n='पेट्रोल (MS)',op=3732.70,pu=8000,sl=10874.61,rate=103.12,srs=1162713.33,pinv=824935.30),
   'HSD':dict(n='डीज़ल (HSD)',op=4215.02,pu=16000,sl=19117.14,rate=99.73,srs=1952433.51,pinv=1595669.86)}
rows='';T=[0]*8
for k,p in P.items():
    cl=p['op']+p['pu']-p['sl'];opv=p['op']*p['rate'];clv=cl*p['rate'];slc=p['sl']*p['rate']
    rows+=f"<tr><td class=l><b>{p['n']}</b></td><td>{f(p['op'])}</td><td>{f(opv,0)}</td><td>{f(p['pu'])}</td><td>{f(p['pinv'],0)}</td><td>{f(p['sl'])}</td><td>{f(p['srs'],0)}</td><td>{f(cl)}</td><td>{f(clv,0)}</td></tr>"
    p['cl']=cl
    for i,v in enumerate([opv,p['pinv'],p['srs'],clv]):T[i]+=v
rows+=f"<tr class=tot><td class=l>कुल</td><td></td><td>{f(T[0],0)}</td><td>24,000.00</td><td>{f(T[1],0)}</td><td>{f(P['MS']['sl']+P['HSD']['sl'])}</td><td>{f(T[2],0)}</td><td></td><td>{f(T[3],0)}</td></tr>"
body=f"""{LH}<h2 style='text-align:center'>GST / स्टॉक सारांश – नवंबर 2026</h2>
<h3>1. स्टॉक मिलान (लीटर और रकम)</h3>
<div class=box>अक्टूबर की क्लोज़िंग (31-10-2026) + नवंबर की खरीद − नवंबर की बिक्री = नवंबर की क्लोज़िंग (30-11-2026)। स्टॉक की रकम खरीद दर पर (MS ₹103.12, HSD ₹99.73), बिक्री की रकम DSR से।</div>
<table><tr><th class=l>तेल</th><th>ओपनिंग (L)<br>31-10-2026</th><th>ओपनिंग ₹</th><th>खरीद (L)</th><th>खरीद ₹</th><th>बिक्री (L)</th><th>बिक्री ₹</th><th>क्लोज़िंग (L)<br>30-11-2026</th><th>क्लोज़िंग ₹</th></tr>{rows}</table>
<h3>2. नवंबर की खरीद (HPCL)</h3>
<table><tr><th class=l>तारीख</th><th class=l>इनवॉइस नं.</th><th>पेट्रोल (L)</th><th>डीज़ल (L)</th><th>रकम ₹</th></tr>
<tr><td class=l>06-11-2026</td><td class=l>9026334675</td><td>4,000</td><td>8,000</td><td>12,10,302.58</td></tr>
<tr><td class=l>14-11-2026</td><td class=l>9026512451</td><td>4,000</td><td>8,000</td><td>12,10,302.58</td></tr>
<tr class=tot><td class=l>कुल</td><td></td><td>8,000</td><td>16,000</td><td>24,20,605.16</td></tr></table>
<h3>3. GSTR-3B सारांश (नवंबर 2026)</h3>
<table><tr><th class=l>खाना</th><th class=l>विवरण</th><th>रकम ₹</th><th>टैक्स ₹</th></tr>
<tr><td class=l>3.1(e)</td><td class=l>Non-GST बिक्री: पेट्रोल + डीज़ल</td><td>{f(T[2],0)}</td><td>0</td></tr>
<tr><td class=l>3.1(a)</td><td class=l>GST वाली बिक्री (मोबिल/लुब्रिकेंट)</td><td>0</td><td>0</td></tr>
<tr><td class=l>5</td><td class=l>Non-GST खरीद: HPCL से पेट्रोल + डीज़ल</td><td>{f(T[1],0)}</td><td>0</td></tr>
<tr><td class=l>4</td><td class=l>ITC (इनपुट टैक्स क्रेडिट)</td><td>0</td><td>0</td></tr>
<tr class=tot><td class=l colspan=3>भरने लायक GST</td><td>NIL</td></tr></table>
<div class="box warn">पेट्रोल-डीज़ल GST से बाहर हैं (VAT HPCL के रेट में शामिल)। HPCL के बिल में किसी चार्ज पर GST हो तो GSTR-2B से ITC देखें। रजिस्टर में नवंबर का स्टॉक खाता 4-Nov तक ही भरा है, इसलिए क्लोज़िंग स्टॉक हिसाब से निकाला है – 30-Nov की डिप से मिलान करें। रिटर्न भरने से पहले CA से पक्का करें।</div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS} body{{font-size:11px}} td,th{{padding:3px 5px !important}}</style></head><body>{body}</body></html>","/tmp/ch/GST_Stock_Summary_Nov2026.pdf")
print(P['MS']['cl'],P['HSD']['cl'],T)
