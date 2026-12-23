exec(open('/home/claude/hr/hr.py').read().split('# ---------- DSR')[0])
def T(t,s,b):return f"<div class=top><div><h1>{t}</h1><div class=s>{s}</div></div><div class=badge>{b}</div></div>"
noz=[('MS-1','पेट्रोल',291184.11,291704.18,5.5,514.57,106.92,55018),('MS-2','पेट्रोल',245323.30,245323.30,0,0,106.92,0),('MS-3','पेट्रोल',1045609.27,1045609.27,0,0,106.92,0),('HSD-1','डीज़ल',483540.20,486162.84,5.5,2617.14,102.13,267289),('HSD-2','डीज़ल',288812098,288812098,0,0,102.13,0),('HSD-3','डीज़ल',1556530.36,1556530.36,0,0,102.13,0)]
nz=''.join(f"<tr><td class=l>{a}</td><td class=l>{b}</td><td>{ind(c,2)}</td><td>{ind(d,2)}</td><td>{e}</td><td><b>{ind(f,2)}</b></td><td>{g}</td><td>{ind(h)}</td></tr>" for a,b,c,d,e,f,g,h in noz)
DSR=T('रोज़ की बिक्री रिपोर्ट (DSR)',SUB+' · मैनेजर: धर्मेन्द्र कुमार सिंह','23-12-2026<br>बुधवार')+f"""
<div class=kp><div class='k g'><div class=a>आज की कुल बिक्री</div><div class=b>₹3,22,306</div></div><div class=k><div class=a>पेट्रोल बिका</div><div class=b>514.57 L</div></div><div class=k><div class=a>डीज़ल बिका</div><div class=b>2,617.14 L</div></div><div class='k g'><div class=a>पैसे का मिलान</div><div class=b>₹0 – पूरा</div></div></div>
<h2>1. मीटर रीडिंग</h2><table><tr><th class=l style=width:9%>नोज़ल</th><th class=l style=width:9%>तेल</th><th>सुबह मीटर</th><th>शाम मीटर</th><th style=width:8%>टेस्टिंग L</th><th>बिक्री (L)</th><th style=width:8%>रेट ₹</th><th>रकम ₹</th></tr>{nz}
<tr class=t><td class=l colspan=5>कुल पेट्रोल (₹106.92) + डीज़ल (₹102.13)</td><td>3,131.71</td><td></td><td>3,22,306</td></tr></table>
<h2>2. टैंक का स्टॉक</h2><table><tr><th class=l>तेल</th><th>सुबह की डिप</th><th>ओपनिंग (L)</th><th>आज बिका (L)</th><th>शाम किताब से (L)</th><th>डेंसिटी (15°)</th></tr>
<tr><td class=l>पेट्रोल (MS)</td><td>114.4 cm</td><td>10,049.00</td><td>514.57</td><td><b>9,534.43</b></td><td>756.5</td></tr>
<tr><td class=l>डीज़ल (HSD)</td><td>76.9 cm</td><td>8,830.00</td><td>2,617.14</td><td><b>6,212.86</b></td><td>833.7</td></tr></table>
<div class=box>DSR में पेट्रोल की ओपनिंग 10,094 L लिखी है, पर हाथ की डिप 10,049 L है – रजिस्टर में डिप वाला सही आँकड़ा लिया है।</div>
<div class=two><div><h2>3. पैसा कहाँ से आया</h2><table><tr><th class=l>तरीका</th><th>रकम ₹</th></tr>
<tr><td class=l>नकद (कैश)</td><td>52,383</td></tr><tr><td class=l>HP Pay (बिक्री)</td><td>36,105</td></tr><tr><td class=l>Google Pay</td><td>79,073</td></tr><tr><td class=l>मालिक – मम्मी D Zire पेट्रोल</td><td>500</td></tr><tr><td class=l>सोनू सिंह रानीदेवा (पार्टी)</td><td>500</td></tr><tr><td class=l>उधार (नीचे लिस्ट)</td><td>1,53,745</td></tr>
<tr class=t><td class=l>कुल आया</td><td>3,22,306</td></tr><tr><td class=l>फ़र्क</td><td class=grn>₹0</td></tr></table></div>
<div><h2>4. आज का उधार</h2><table><tr><th class=l>ग्राहक</th><th>₹</th></tr><tr><td class=l>डुआर्स कंस्ट्रक्शन (1,500 L, इनवॉइस 2066)</td><td>1,53,195</td></tr><tr><td class=l>अजीत सिंह अधौरा</td><td>400</td></tr><tr><td class=l>शंकर दयाल सिंह (नया)</td><td>100</td></tr><tr><td class=l>विवेक सिंह</td><td>50</td></tr><tr class=t><td class=l>कुल</td><td>1,53,745</td></tr></table>
<h2>5. बिक्री से अलग आया</h2><table><tr><td class=l>अजीत सिंह – पुराना उधार (कैश)</td><td>5,200</td></tr><tr><td class=l>सुचुन सिंह – पुराना उधार (HP Pay)</td><td>5,000</td></tr></table></div></div>
<h2>6. कैश का हिसाब</h2><table><tr><td class=l>कल रात गल्ले में</td><td>10,834</td></tr><tr><td class=l>+ अजीत सिंह का पुराना उधार</td><td>5,200</td></tr><tr><td class=l>+ आज की बिक्री का कैश</td><td>52,383</td></tr><tr class=t><td class=l>रात को गल्ले में होना चाहिए</td><td>₹68,417</td></tr></table>
<div class=ft><span>मैनेजर हस्ताक्षर: ______________</span><span>मालिक हस्ताक्षर: ______________</span></div>"""
d7=[('17-12',399.45,2541.42,302264),('18-12',515.50,1970.11,256324),('19-12',403.66,3285.33,378690),('20-12',300.19,1928.99,229104),('21-12',221.47,927.26,118381),('22-12',136.12,145.07,29370),('23-12',514.57,2617.14,322306)]
t7=''.join(f"<tr><td class=l>{a}</td><td>{ind(b,2)}</td><td>{ind(c,2)}</td><td>{ind(e)}</td></tr>" for a,b,c,e in d7)
top=[('बाबू सिंह',20339),('गुड्डू सिंह पतीला',16077),('बबलू अमित सिंह',14500),('सुचुन सिंह',13641),('अरविंद सिंह',13623),('राजन सिंह',12903),('रवीश सिंह',11500),('जुनैद काबरा',8999),('बाकी 17 ग्राहक',20374)]
tt=''.join(f"<tr><td class=l>{a}</td><td>{ind(b)}</td></tr>" for a,b in top)
OWN=T('मालिक की रिपोर्ट',SUB+' · श्री अश्विनी कुमार सिंह जी के लिए','23-12-2026<br>बुधवार')+f"""
<div class=kp><div class='k g'><div class=a>आज की बिक्री</div><div class=b>₹3,22,306</div></div><div class=k><div class=a>डीज़ल बिका</div><div class=b>2,617 L</div></div><div class='k r'><div class=a>HPCL को देना</div><div class=b>₹9.24 लाख</div></div><div class='k g'><div class=a>SBI CC में बचा</div><div class=b>₹5.01 लाख</div></div></div>
<h2>1. आज क्या-क्या हुआ</h2><table>
<tr><td class=l style=width:4%>1</td><td class=l><b>अच्छी बिक्री ₹3,22,306</b> – डीज़ल 2,617 L, पेट्रोल 515 L। पैसा पूरा मिला (₹0 फ़र्क)।</td></tr>
<tr><td class=l>2</td><td class=l>डुआर्स कंस्ट्रक्शन ने अपने टैंकर में 1,500 L डीज़ल लिया (₹1,53,195, इनवॉइस 2066)। डुआर्स का एडवांस अब ₹88,560।</td></tr>
<tr><td class=l>3</td><td class=l>पुराना उधार वापस: अजीत सिंह ₹5,200 (कैश), सुचुन सिंह ₹5,000 (HP Pay)।</td></tr>
<tr><td class=l>4</td><td class=l>छोटू सिंह के खाते में मालिक को दिया ₹1 लाख (21-Oct) जुड़ा – ₹72,000 लौटाए, ₹28,000 बाकी। छोटू सिंह का कुल बाकी ₹2,51,950।</td></tr></table>
<h2>2. अभी पंप के पास क्या है</h2><table><tr><th class=l>चीज़</th><th>रकम</th><th class=l>नोट</th></tr>
<tr><td class=l>गल्ले में कैश</td><td>₹68,417</td><td class=l>हिसाब से – गिनकर पक्का करें</td></tr>
<tr><td class=l>SBI CC में बचा</td><td>₹5,01,150</td><td class=l>₹30 लाख लिमिट में से</td></tr>
<tr><td class=l>EDFS खाता 06174</td><td>₹48,743</td><td class=l></td></tr>
<tr><td class=l>टैंक में पेट्रोल</td><td>9,534 L</td><td class=l>करीब 18 दिन का</td></tr>
<tr><td class=l>टैंक में डीज़ल</td><td>6,213 L</td><td class=l class=red>करीब 2–3 दिन का – टैंकर बुक करें</td></tr></table>
<div class=two><div><h2>3. पंप को किससे लेना है</h2><table><tr><th class=l>किससे</th><th>₹</th></tr>{tt}<tr class=t><td class=l>चालू उधार कुल</td><td>1,31,956</td></tr><tr><td class=l>डुआर्स – ब्रिज लेबर</td><td>76,637</td></tr><tr><td class=l>पुराना उधार 2021</td><td>1,70,000</td></tr></table></div>
<div><h2>4. पंप को किसे देना है</h2><table><tr><th class=l>किसे</th><th>₹</th></tr><tr><td class=l>HPCL</td><td class=red>9,24,421</td></tr><tr><td class=l>डुआर्स – डीज़ल एडवांस</td><td>88,560</td></tr><tr><td class=l>छोटू सिंह</td><td>2,51,950</td></tr><tr><td class=l>रतनचंद मेहता</td><td>8,660</td></tr><tr><td class=l>SBI CC लोन (इस्तेमाल)</td><td>24,98,850</td></tr></table>
<h2>5. पिछले 7 दिन</h2><table><tr><th class=l>तारीख</th><th>पेट्रोल L</th><th>डीज़ल L</th><th>बिक्री ₹</th></tr>{t7}</table></div></div>
<h2 class=pb>6. अगस्त 2026 से आज तक</h2><table>
<tr><td class=l>कुल बिक्री</td><td>₹1,24,33,127</td></tr><tr><td class=l>बिक्री का मुनाफ़ा (Gross)</td><td class=grn>₹3,00,086</td></tr><tr><td class=l>− पंप खर्च</td><td>₹52,670</td></tr><tr><td class=l>− स्टाफ़ पेमेंट</td><td>₹1,10,872</td></tr><tr><td class=l>− ब्याज</td><td>₹1,09,229</td></tr>
<tr class=t><td class=l>शुद्ध नतीजा (अगस्त से)</td><td class=grn>₹27,315 मुनाफ़ा</td></tr><tr><td class=l>सिर्फ़ दिसंबर का मुनाफ़ा</td><td class=grn>₹1,00,895</td></tr></table>
<div class='box g'><b>सीधी बात:</b> दिसंबर में पंप ₹1 लाख के मुनाफ़े में है। आज की अच्छी बिक्री से अगस्त से कुल नतीजा भी ₹27,315 मुनाफ़े में आ गया।</div>
<h2>7. अब क्या करना है</h2><table>
<tr><td class=l style=width:4%>1</td><td class=l><b>डीज़ल टैंकर कल बुक करें</b> – 6,213 L बचा है, रोज़ 2,500 L तक बिक रहा है। SBI CC के ₹5 लाख HPCL को भेजें।</td></tr>
<tr><td class=l>2</td><td class=l>डुआर्स का एडवांस ₹88,560 बचा (करीब 867 L) – नया पेमेंट मँगवाएँ। ब्रिज लेबर ₹76,637 भी।</td></tr>
<tr><td class=l>3</td><td class=l>छोटू सिंह का दिसंबर का ब्याज तय करें (₹6,719 / ₹7,559)।</td></tr>
<tr><td class=l>4</td><td class=l>गल्ले का कैश गिनें (₹68,417 होना चाहिए)। कल सुबह की डिप भेजें।</td></tr></table>
<div class=ft><span>स्रोत: रजिस्टर, DSR · तैयार: धर्मेन्द्र कुमार सिंह</span><span>मालिक हस्ताक्षर: ______________</span></div>"""
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch()
    for html,out in [(DSR,'DSR_23-12-2026_Hindi.pdf'),(OWN,'Owner_Report_23-12-2026_Hindi.pdf')]:
        pg=b.new_page();pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{html}</body></html>");pg.pdf(path='/home/claude/hr/'+out,format='A4',print_background=True)
    b.close()
