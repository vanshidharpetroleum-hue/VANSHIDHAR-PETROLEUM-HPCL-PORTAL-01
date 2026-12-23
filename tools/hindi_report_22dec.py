exec(open('/home/claude/hr/hr.py').read().split('# ---------- DSR')[0])
noz=[('MS-1','पेट्रोल',291047.99,291184.11,0,136.12,106.92,14554),('MS-2','पेट्रोल',245323.30,245323.30,0,0,106.92,0),('MS-3','पेट्रोल',1045609.27,1045609.27,0,0,106.92,0),('HSD-1','डीज़ल',483395.13,483540.20,0,145.07,102.13,14816),('HSD-2','डीज़ल',288812098,288812098,0,0,102.13,0),('HSD-3','डीज़ल',1556530.36,1556530.36,0,0,102.13,0)]
nz=''.join(f"<tr><td class=l>{a}</td><td class=l>{b}</td><td>{ind(c,2)}</td><td>{ind(d,2)}</td><td>{e}</td><td><b>{ind(f,2)}</b></td><td>{g}</td><td>{ind(h)}</td></tr>" for a,b,c,d,e,f,g,h in noz)
DSR=top('रोज़ की बिक्री रिपोर्ट (DSR)',SUB+' · मैनेजर: धर्मेन्द्र कुमार सिंह','22-12-2026<br>मंगलवार')+f"""
<div class=kp><div class='k g'><div class=a>आज की कुल बिक्री</div><div class=b>₹29,370</div></div><div class=k><div class=a>पेट्रोल बिका</div><div class=b>136.12 L</div></div><div class=k><div class=a>डीज़ल बिका</div><div class=b>145.07 L</div></div><div class='k g'><div class=a>पैसे का मिलान</div><div class=b>सिर्फ़ ₹7 कम</div></div></div>
<h2>1. मीटर रीडिंग</h2><table><tr><th class=l style=width:9%>नोज़ल</th><th class=l style=width:9%>तेल</th><th>सुबह मीटर</th><th>शाम मीटर</th><th style=width:8%>टेस्टिंग L</th><th>बिक्री (L)</th><th style=width:8%>रेट ₹</th><th>रकम ₹</th></tr>{nz}
<tr class=t><td class=l colspan=5>कुल पेट्रोल (₹106.92) + डीज़ल (₹102.13)</td><td>281.19</td><td></td><td>29,370</td></tr></table>
<h2>2. टैंक का स्टॉक और टैंकर</h2><table><tr><th class=l>तेल</th><th>ओपनिंग (L)</th><th>टैंकर (इनवॉइस)</th><th>टैंकर (डिप से उतरा)</th><th>आज बिका (L)</th><th>शाम किताब से (L)</th><th>23-Dec सुबह डिप (L)</th><th>कमी/बढ़त (L)</th></tr>
<tr><td class=l>पेट्रोल (MS)</td><td>6,153.08</td><td>4,000</td><td class=grn>4,007.92 (+7.92)</td><td>136.12</td><td>10,016.96</td><td><b>10,049 (114.4 cm)</b></td><td class=grn>+32.04</td></tr>
<tr><td class=l>डीज़ल (HSD)</td><td>787.81</td><td>8,000</td><td class=grn>8,063.09 (+63.09)</td><td>145.07</td><td>8,642.74</td><td><b>8,830 (76.9 cm)</b></td><td class=grn>+187.26</td></tr></table>
<div class=box><b>टैंकर 9027354470:</b> उतरने से पहले MS 77.5 cm / HSD 14.5 cm, बाद में MS 114.8 cm / HSD 77.0 cm। दोनों में इनवॉइस से थोड़ा ज़्यादा उतरा। डेंसिटी भी ठीक है (MS +0.4, HSD −0.7)। ओपनिंग = टैंकर से पहले की डिप + सुबह की बिक्री (MS 70 L, HSD 4.90 L)। डीज़ल +187 L = टैंकर में 63 L ज़्यादा + 22-Dec सुबह की कम डिप (21-Dec में −128.8 L आया था); दिसंबर में कुल डीज़ल कमी अब सिर्फ़ −8.29 L।</div>
<div class=two><div><h2>3. पैसा कहाँ से आया</h2><table><tr><th class=l>तरीका</th><th>रकम ₹</th></tr>
<tr><td class=l>नकद (कैश)</td><td>10,094</td></tr><tr><td class=l>HP Pay (बिक्री)</td><td>6,091</td></tr><tr><td class=l>Google Pay</td><td>7,274</td></tr><tr><td class=l>उधार – राजन सिंह बिहरा</td><td>5,904</td></tr>
<tr class=t><td class=l>बिक्री का कुल पैसा</td><td>29,363</td></tr><tr><td class=l>कुल बिक्री</td><td>29,370</td></tr><tr><td class=l>फ़र्क</td><td class=grn>₹7 कम (ठीक)</td></tr></table></div>
<div><h2>4. बिक्री से अलग पैसा</h2><table><tr><th class=l>विवरण</th><th>₹</th></tr>
<tr><td class=l>विनोद चौधरी – पुराना उधार वापस (HP Pay, बिक्री से अलग)</td><td>1,200</td></tr><tr><td class=l>मिंटू खान – धर्मेन्द्र के PhonePe पर (स्टाफ़ पेमेंट)</td><td>5,000</td></tr><tr><td class=l>रतनचंद मेहता को लौटाया (पुराने कैश से)</td><td>51,190</td></tr></table></div></div>
<div class='box g'><b>मिलान ठीक:</b> बिक्री का पैसा सिर्फ़ ₹7 कम है। विनोद चौधरी का ₹1,200 (HP Pay) बिक्री से अलग है, कुल HP Pay ₹7,291 आया।</div>
<h2>5. कैश का हिसाब</h2><table><tr><td class=l>कल रात गल्ले में</td><td>51,930</td></tr><tr><td class=l>− रतनचंद मेहता को दिया</td><td>51,190</td></tr><tr><td class=l>+ आज की बिक्री का कैश</td><td>10,094</td></tr><tr class=t><td class=l>रात को गल्ले में (गिना हुआ)</td><td>₹10,834</td></tr><tr><td class=l>फ़र्क</td><td class=grn>₹0 – ठीक</td></tr></table>
<div class=ft><span>मैनेजर हस्ताक्षर: ______________</span><span>मालिक हस्ताक्षर: ______________</span></div>"""
d7=[('16-12',493.69,2784.02,337117),('17-12',399.45,2541.42,302264),('18-12',515.50,1970.11,256324),('19-12',403.66,3285.33,378690),('20-12',300.19,1928.99,229104),('21-12',221.47,927.26,118381),('22-12',136.12,145.07,29370)]
t7=''.join(f"<tr><td class=l>{a}</td><td>{ind(b,2)}</td><td>{ind(c,2)}</td><td>{ind(e)}</td></tr>" for a,b,c,e in d7)
top=[('बाबू सिंह',20339),('सुचुन सिंह',18641),('गुड्डू सिंह पतीला',16077),('बबलू अमित सिंह',14500),('अरविंद सिंह',13623),('राजन सिंह',12903),('रवीश सिंह',11500),('जुनैद काबरा',8999),('बाकी 18 ग्राहक',25024)]
tt=''.join(f"<tr><td class=l>{a}</td><td>{ind(b)}</td></tr>" for a,b in top)
OWN=globals()['top'] if False else None
def T(t,s,b):return f"<div class=top><div><h1>{t}</h1><div class=s>{s}</div></div><div class=badge>{b}</div></div>"
OWN=T('मालिक की रिपोर्ट',SUB+' · श्री अश्विनी कुमार सिंह जी के लिए','22-12-2026<br>मंगलवार')+f"""
<div class=kp><div class='k g'><div class=a>डुआर्स से आया</div><div class=b>₹4,00,000</div></div><div class=k><div class=a>आज की बिक्री</div><div class=b>₹29,370</div></div><div class='k r'><div class=a>HPCL को देना</div><div class=b>₹9.66 लाख</div></div><div class='k g'><div class=a>SBI CC में बचा</div><div class=b>₹4.22 लाख</div></div></div>
<h2>1. आज क्या-क्या हुआ</h2><table>
<tr><td class=l style=width:4%>1</td><td class=l><b>टैंकर उतरा:</b> पेट्रोल 4,008 L + डीज़ल 8,063 L (इनवॉइस से 71 L ज़्यादा)। अब स्टॉक पेट्रोल 10,017 L, डीज़ल 8,643 L।</td></tr>
<tr><td class=l>2</td><td class=l><b>डुआर्स कंस्ट्रक्शन ने ₹4,00,000 भेजे</b> (डीज़ल का)। अब डुआर्स का ₹2,41,755 एडवांस पंप के पास है।</td></tr>
<tr><td class=l>3</td><td class=l>बिक्री कम (₹29,370) रही, क्योंकि दिन में टैंकर उतर रहा था और डीज़ल मशीन/ITPS बंद थी।</td></tr>
<tr><td class=l>4</td><td class=l>रतनचंद मेहता को ₹51,190 कैश लौटाया। अब बाकी ₹8,660।</td></tr>
<tr><td class=l>5</td><td class=l>SBI CC स्टेटमेंट (1–22 Dec) से मिलान हुआ। सिर्फ़ ₹1,500 (पप्पू सिंह) का फ़र्क है।</td></tr></table>
<h2>2. अभी पंप के पास क्या है</h2><table><tr><th class=l>चीज़</th><th>रकम</th><th class=l>नोट</th></tr>
<tr><td class=l>गल्ले में कैश</td><td>₹10,834</td><td class=l>गिना हुआ, हिसाब से मिलता है</td></tr>
<tr><td class=l>SBI CC में बचा</td><td>₹4,22,077</td><td class=l>₹30 लाख लिमिट में से</td></tr>
<tr><td class=l>EDFS खाता 06174</td><td>₹48,743</td><td class=l></td></tr>
<tr><td class=l>टैंक में पेट्रोल</td><td>10,017 L</td><td class=l>करीब ₹10.71 लाख (बिक्री रेट)</td></tr>
<tr><td class=l>टैंक में डीज़ल</td><td>8,643 L</td><td class=l>करीब ₹8.83 लाख – 3 दिन का</td></tr></table>
<div class=two><div><h2>3. पंप को किससे लेना है</h2><table><tr><th class=l>किससे</th><th>₹</th></tr>{tt}<tr class=t><td class=l>चालू उधार कुल</td><td>1,41,606</td></tr><tr><td class=l>पुराना उधार 2021</td><td>1,70,000</td></tr><tr><td class=l>डुआर्स – ब्रिज लेबर</td><td>76,637</td></tr></table></div>
<div><h2>4. पंप को किसे देना है</h2><table><tr><th class=l>किसे</th><th>₹</th></tr><tr><td class=l>HPCL</td><td class=red>9,65,526</td></tr><tr><td class=l>डुआर्स – डीज़ल एडवांस</td><td>2,41,755</td></tr><tr><td class=l>रतनचंद मेहता</td><td>8,660</td></tr><tr><td class=l>SBI CC लोन (इस्तेमाल)</td><td>25,77,923</td></tr></table>
<h2>5. पिछले 7 दिन</h2><table><tr><th class=l>तारीख</th><th>पेट्रोल L</th><th>डीज़ल L</th><th>बिक्री ₹</th></tr>{t7}</table></div></div>
<h2 class=pb>6. अगस्त 2026 से आज तक</h2><table>
<tr><td class=l>कुल बिक्री</td><td>₹1,21,10,821</td></tr><tr><td class=l>बिक्री का मुनाफ़ा (Gross)</td><td class=grn>₹2,77,535</td></tr><tr><td class=l>− पंप खर्च</td><td>₹52,670</td></tr><tr><td class=l>− स्टाफ़ पेमेंट</td><td>₹1,10,872</td></tr><tr><td class=l>− ब्याज</td><td>₹1,09,229</td></tr>
<tr class=t><td class=l>शुद्ध नतीजा (अगस्त से)</td><td class=grn>₹4,764 मुनाफ़ा</td></tr><tr><td class=l>सिर्फ़ दिसंबर का मुनाफ़ा</td><td class=grn>₹78,345</td></tr></table>
<div class='box g'><b>सीधी बात:</b> टैंकर स्टॉक में आने के बाद हिसाब साफ़ हुआ। अगस्त से पंप थोड़े मुनाफ़े (₹4,764) में है, और दिसंबर में ₹78,345 का मुनाफ़ा है।</div>
<h2>7. अब क्या करना है</h2><table>
<tr><td class=l style=width:4%>1</td><td class=l>डीज़ल मशीन और ITPS चालू रखें – डीज़ल की बिक्री रुकनी नहीं चाहिए।</td></tr>
<tr><td class=l>2</td><td class=l>SBI CC के ₹4.22 लाख अगले डीज़ल टैंकर (2–3 दिन में) के साथ HPCL को भेजें, तब तक ब्याज बचेगा।</td></tr>
<tr><td class=l>3</td><td class=l>डुआर्स से ब्रिज लेबर का ₹76,637 मँगवाएँ।</td></tr>
<tr><td class=l>4</td><td class=l>पप्पू सिंह का ₹1,500 किस खाते में आया, यह बताएँ। डीज़ल टैंक में पानी की जाँच करवाएँ।</td></tr>
<tr><td class=l>5</td><td class=l>कल सुबह की हाथ की डिप भेजें, उसी से आज की असली क्लोज़िंग पक्की होगी।</td></tr></table>
<div class=ft><span>स्रोत: रजिस्टर, DSR, SBI CC स्टेटमेंट, HPCL स्टेटमेंट · तैयार: धर्मेन्द्र कुमार सिंह</span><span>मालिक हस्ताक्षर: ______________</span></div>"""
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch()
    for html,out in [(DSR,'DSR_22-12-2026_Hindi.pdf'),(OWN,'Owner_Report_22-12-2026_Hindi.pdf')]:
        pg=b.new_page();pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{html}</body></html>");pg.pdf(path='/home/claude/hr/'+out,format='A4',print_background=True)
    b.close()
