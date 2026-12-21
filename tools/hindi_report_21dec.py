from playwright.sync_api import sync_playwright
F="/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2"
def ind(x,d=0):
    neg=x<0;x=abs(x);s=f"{x:.{d}f}";a,_,b=s.partition('.');
    if len(a)>3:
        h,t=a[:-3],a[-3:];g=[]
        while len(h)>2:g.insert(0,h[-2:]);h=h[:-2]
        if h:g.insert(0,h)
        a=','.join(g)+','+t
    return ('−' if neg else '')+a+('.'+b if b else '')
R=lambda x:'₹'+ind(x) if x>=0 else '−₹'+ind(-x)
CSS=f"""@font-face{{font-family:D;src:url(file://{F%400})}}@font-face{{font-family:D;font-weight:700;src:url(file://{F%700})}}
*{{box-sizing:border-box}}@page{{size:A4;margin:10mm}}body{{font-family:D,Arial;font-size:10.5pt;color:#1c2430;margin:0}}
.top{{background:linear-gradient(120deg,#0b4f8a,#1673c4);color:#fff;border-radius:10px;padding:12px 16px;display:flex;justify-content:space-between;align-items:center}}
.top h1{{margin:0;font-size:18pt}}.top .s{{font-size:9.5pt;opacity:.92}}.badge{{background:#fff;color:#0b4f8a;border-radius:8px;padding:6px 12px;font-weight:700;text-align:center}}
.kp{{display:flex;gap:8px;margin:10px 0}}.k{{flex:1;border-radius:9px;padding:8px 10px;background:#f3f7fc;border:1px solid #d9e4f2}}.k .a{{font-size:8.5pt;color:#5a6676}}.k .b{{font-size:14pt;font-weight:700;margin-top:2px}}
.k.g{{background:#ecfaf1;border-color:#bfe8cf}}.k.r{{background:#fff1f0;border-color:#f6c9c4}}.k.y{{background:#fff8e6;border-color:#f3dc9f}}
h2{{font-size:12pt;color:#0b4f8a;margin:12px 0 5px;border-left:5px solid #1673c4;padding-left:7px}}
table{{width:100%;border-collapse:collapse;table-layout:fixed}}th{{background:#e8f0fa;color:#203550;font-size:9pt;padding:5px;border:1px solid #d3deec;text-align:right}}
td{{padding:4px 6px;border:1px solid #e3e9f1;text-align:right}}.l{{text-align:left}}tr:nth-child(even) td{{background:#fafcff}}tr.t td{{background:#e8f0fa!important;font-weight:700}}
.red{{color:#b42318;font-weight:700}}.grn{{color:#067647;font-weight:700}}
.box{{border-radius:8px;padding:8px 12px;margin:8px 0;background:#fff8e6;border-left:5px solid #e0a100}}.box.r{{background:#fff1f0;border-left-color:#b42318}}.box.g{{background:#ecfaf1;border-left-color:#12a150}}
.two{{display:flex;gap:10px}}.two>div{{flex:1}}.ft{{margin-top:14px;display:flex;justify-content:space-between;font-size:9pt;color:#555;border-top:1px solid #ccd;padding-top:6px}}.pb{{page-break-before:always}}"""
def top(t,s,b):return f"<div class=top><div><h1>{t}</h1><div class=s>{s}</div></div><div class=badge>{b}</div></div>"
SUB="वंशीधर पेट्रोलियम · HPCL डीलर, पंसा, हैदरनगर, पलामू"
# ---------- DSR ----------
noz=[('MS-1','पेट्रोल',290821.52,291047.99,5,221.47,106.92,23680),('MS-2','पेट्रोल',245323.30,245323.30,0,0,106.92,0),('MS-3','पेट्रोल',1045609.27,1045609.27,0,0,106.92,0),('HSD-1','डीज़ल',482462.87,483395.13,5,927.26,102.13,94701),('HSD-2','डीज़ल',288812098,288812098,0,0,102.13,0),('HSD-3','डीज़ल',1556530.36,1556530.36,0,0,102.13,0)]
nz=''.join(f"<tr><td class=l>{a}</td><td class=l>{b}</td><td>{ind(c,2)}</td><td>{ind(d,2)}</td><td>{e}</td><td><b>{ind(f,2)}</b></td><td>{g}</td><td>{ind(h)}</td></tr>" for a,b,c,d,e,f,g,h in noz)
ud=[('सुचुन सिंह','ट्रैक्टर डीज़ल (बिल 302341)',3052),('मिंटू खान','नया खाता',5000),('उमा शंकर मेहता','अब कुल बाकी ₹4,500',3000),('विनोद चौधरी','नया खाता',1200),('अंकित मालाकार','',200),('गुंजन दुबे','नया खाता',138)]
ut=''.join(f"<tr><td class=l>{a}</td><td class=l>{b}</td><td>{ind(c)}</td></tr>" for a,b,c in ud)
DSR=top('रोज़ की बिक्री रिपोर्ट (DSR)',SUB+' · मैनेजर: धर्मेन्द्र कुमार सिंह','21-12-2026<br>सोमवार')+f"""
<div class=kp><div class='k g'><div class=a>आज की कुल बिक्री</div><div class=b>₹1,18,381</div></div><div class=k><div class=a>पेट्रोल बिका</div><div class=b>221.47 L</div></div><div class=k><div class=a>डीज़ल बिका</div><div class=b>927.26 L</div></div><div class='k y'><div class=a>पैसे का मिलान</div><div class=b>₹105 ज़्यादा</div></div></div>
<h2>1. मीटर रीडिंग</h2><table><tr><th class=l style=width:9%>नोज़ल</th><th class=l style=width:9%>तेल</th><th>सुबह मीटर</th><th>शाम मीटर</th><th style=width:8%>टेस्टिंग L</th><th>बिक्री (L)</th><th style=width:8%>रेट ₹</th><th>रकम ₹</th></tr>{nz}
<tr class=t><td class=l colspan=5>कुल पेट्रोल (₹106.92) + डीज़ल (₹102.13)</td><td>1,148.73</td><td></td><td>1,18,381</td></tr></table>
<h2>2. टैंक का स्टॉक</h2><table><tr><th class=l>तेल</th><th>सुबह की डिप</th><th>ओपनिंग (L)</th><th>आज बिका (L)</th><th>शाम किताब से (L)</th><th>डेंसिटी (15°)</th></tr>
<tr><td class=l>पेट्रोल (MS)</td><td>80.1 cm</td><td>6,357.95</td><td>221.47</td><td><b>6,136.48</b></td><td>750.4</td></tr>
<tr><td class=l>डीज़ल (HSD)</td><td>25.9 cm</td><td>1,843.87</td><td>927.26</td><td class=red>916.61</td><td>832.2</td></tr></table>
<div class='box r'><b>डीज़ल खत्म होने पर:</b> टैंक में सिर्फ़ 917 L बचा है, जो 1,200 L के न्यूनतम से नीचे है। टैंकर (MS 4,000 L + HSD 8,000 L, इनवॉइस 9027354470) बोकारो से रवाना हो चुका है। उतरने से पहले और बाद की डिप लेनी है।</div>
<div class=two><div><h2>3. पैसा कहाँ से आया</h2><table><tr><th class=l>तरीका</th><th>रकम ₹</th></tr>
<tr><td class=l>नकद (कैश)</td><td>51,930</td></tr><tr><td class=l>HP Pay</td><td>21,558</td></tr><tr><td class=l>Google Pay</td><td>27,408</td></tr>
<tr><td class=l>मून सिंह (हार्वेस्टर डीज़ल)</td><td>5,000</td></tr><tr><td class=l>उधार</td><td>12,590</td></tr>
<tr class=t><td class=l>कुल आया</td><td>1,18,486</td></tr><tr><td class=l>कुल बिक्री</td><td>1,18,381</td></tr><tr><td class=l>फ़र्क</td><td class=grn>₹105 ज़्यादा</td></tr></table></div>
<div><h2>4. आज का उधार</h2><table><tr><th class=l>ग्राहक</th><th class=l>विवरण</th><th style=width:22%>रकम ₹</th></tr>{ut}<tr class=t><td class=l colspan=2>कुल उधार</td><td>12,590</td></tr></table></div></div>
<div class=box><b>ध्यान दें:</b> HP Pay के ₹21,558 में राजन सिंह के पुराने उधार के ₹5,000 भी हैं। इसलिए आज की बिक्री का असली पैसा ₹1,13,486 है, यानी बिक्री से ₹4,895 कम।</div>
<h2>5. आज वापस आया पुराना उधार</h2><table><tr><th class=l>ग्राहक</th><th class=l>कैसे</th><th>रकम ₹</th><th>अब बाकी ₹</th></tr>
<tr><td class=l>राजन सिंह</td><td class=l>HP Pay</td><td>5,000</td><td>6,999</td></tr><tr><td class=l>विवेक सिंह</td><td class=l>कैश</td><td>3,000</td><td>135</td></tr><tr><td class=l>नेपाली पासवान</td><td class=l>कैश</td><td>150</td><td>0</td></tr></table>
<h2>6. कैश का हिसाब</h2><table><tr><td class=l>कल शाम गिना हुआ कैश</td><td>1,28,000</td></tr><tr><td class=l>+ विवेक सिंह और नेपाली पासवान से वापस आया कैश</td><td>3,150</td></tr><tr><td class=l>− रतनचंद मेहता के ज़रिए SBI CC में डाला (पुराना कैश)</td><td>1,31,150</td></tr><tr><td class=l>+ आज की बिक्री का कैश</td><td>51,930</td></tr><tr class=t><td class=l>रात को गल्ले में</td><td>₹51,930</td></tr></table>
<div class=ft><span>मैनेजर हस्ताक्षर: ______________</span><span>मालिक हस्ताक्षर: ______________</span></div>"""
# ---------- OWNER ----------
d7=[('15-12',346.38,2554.27,297903),('16-12',493.69,2784.02,337117),('17-12',399.45,2541.42,302264),('18-12',515.50,1970.11,256324),('19-12',403.66,3285.33,378690),('20-12',300.19,1928.99,229104),('21-12',221.47,927.26,118381)]
t7=''.join(f"<tr><td class=l>{a}</td><td>{ind(b,2)}</td><td>{ind(c,2)}</td><td>{ind(e)}</td></tr>" for a,b,c,e in d7)
top10=[('डुआर्स कंस्ट्रक्शन',158245),('बाबू सिंह',20339),('सुचुन सिंह',18641),('गुड्डू सिंह पतीला',16077),('बबलू अमित सिंह',14500),('अरविंद सिंह',13623),('रवीश सिंह',11500),('जुनैद काबरा',8999),('राजन सिंह',6999),('बाकी 19 ग्राहक',31223)]
tt=''.join(f"<tr><td class=l>{a}</td><td>{ind(b)}</td></tr>" for a,b in top10)
G=-955805+1210303;OP=-1223576+1210303
OWN=top('मालिक की रिपोर्ट',SUB+' · श्री अश्विनी कुमार सिंह जी के लिए','21-12-2026<br>सोमवार')+f"""
<div class=kp><div class='k g'><div class=a>आज की बिक्री</div><div class=b>₹1,18,381</div></div><div class=k><div class=a>दिसंबर की बिक्री (1–21)</div><div class=b>₹32.71 लाख</div></div><div class='k r'><div class=a>HPCL को देना</div><div class=b>₹9.73 लाख</div></div><div class='k y'><div class=a>उधार लेना है</div><div class=b>₹3.00 लाख</div></div></div>
<h2>1. आज क्या-क्या हुआ (मुख्य बातें)</h2><table>
<tr><td class=l style=width:4%>1</td><td class=l>बिक्री ₹1,18,381 – पेट्रोल 221 L, डीज़ल 927 L। डीज़ल कम बिका क्योंकि टैंक लगभग खाली है।</td></tr>
<tr><td class=l>2</td><td class=l><b>नया टैंकर बुक हुआ:</b> पेट्रोल 4,000 L + डीज़ल 8,000 L = ₹12,10,303 (इनवॉइस 9027354470, गाड़ी JH02AK9949)।</td></tr>
<tr><td class=l>3</td><td class=l>HPCL को SBI CC से दो पेमेंट भेजे: ₹40,000 और ₹2,11,765।</td></tr>
<tr><td class=l>4</td><td class=l>रतनचंद मेहता ने SBI CC में ₹1,90,000 डाले। इसमें पंप का पुराना कैश ₹1,31,150 था, उनका अपना ₹58,850 है, जो उन्हें लौटाना है।</td></tr>
<tr><td class=l>5</td><td class=l>पुराना उधार वापस आया: राजन सिंह ₹5,000, विवेक सिंह ₹3,000, नेपाली पासवान ₹150। 4 नए उधार खाते खुले।</td></tr>
<tr><td class=l>6</td><td class=l>मून सिंह ने हार्वेस्टर में ₹5,000 का डीज़ल लिया। अब पंप को मून सिंह से ₹2,460 लेना है।</td></tr></table>
<h2>2. अभी पंप के पास क्या है</h2><table><tr><th class=l>चीज़</th><th>रकम</th><th class=l>नोट</th></tr>
<tr><td class=l>गल्ले में कैश</td><td>₹51,930</td><td class=l>सिर्फ़ आज की बिक्री का</td></tr>
<tr><td class=l>SBI CC खाते में बचा</td><td>₹14,803</td><td class=l>₹30 लाख की लिमिट में से</td></tr>
<tr><td class=l>EDFS खाता 06174</td><td>₹48,743</td><td class=l>SBI CC में डालने से ब्याज बचेगा</td></tr>
<tr><td class=l>टैंक में पेट्रोल</td><td>6,136 L</td><td class=l>करीब ₹6.56 लाख</td></tr>
<tr><td class=l>टैंक में डीज़ल</td><td class=red>917 L</td><td class=l>न्यूनतम से नीचे, टैंकर आ रहा है</td></tr>
<tr><td class=l>रास्ते में टैंकर</td><td>₹12.10 लाख</td><td class=l>MS 4,000 + HSD 8,000 L</td></tr></table>
<div class=two><div><h2>3. पंप को किससे लेना है</h2><table><tr><th class=l>किससे</th><th>₹</th></tr>{tt}<tr class=t><td class=l>कुल चालू उधार</td><td>3,00,147</td></tr><tr><td class=l>पुराना उधार 2021 (टुटू, रौशन)</td><td>1,70,000</td></tr><tr><td class=l>दूसरी पार्टियों से (मून सिंह आदि)</td><td>5,02,460</td></tr></table></div>
<div><h2>4. पंप को किसे देना है</h2><table><tr><th class=l>किसे</th><th>₹</th></tr>
<tr><td class=l>HPCL (टैंकर के बाद)</td><td class=red>9,72,817</td></tr><tr><td class=l>SBI CC लोन (इस्तेमाल हुआ)</td><td>29,85,197</td></tr><tr><td class=l>दूसरी पार्टियाँ (2020 से)</td><td>32,01,293</td></tr><tr><td class=l>&nbsp;&nbsp;– इनमें रतनचंद मेहता (नया)</td><td>58,850</td></tr></table>
<h2>5. पिछले 7 दिन</h2><table><tr><th class=l>तारीख</th><th>पेट्रोल L</th><th>डीज़ल L</th><th>बिक्री ₹</th></tr>{t7}</table></div></div>
<h2 class=pb>6. अगस्त 2026 से आज तक – पंप कमा रहा है या नहीं?</h2><table><tr><th class=l>चीज़</th><th>रकम</th></tr>
<tr><td class=l>कुल बिक्री (अगस्त से)</td><td>₹1,20,81,451</td></tr><tr><td class=l>बिक्री का मुनाफ़ा (रास्ते वाला टैंकर स्टॉक में गिनकर)</td><td class=grn>{R(G)}</td></tr>
<tr><td class=l>− पंप का खर्च</td><td>₹52,670</td></tr><tr><td class=l>− स्टाफ़ की तनख्वाह</td><td>₹1,05,872</td></tr><tr><td class=l>− बैंक/HPCL ब्याज</td><td>₹1,09,229</td></tr>
<tr class=t><td class=l>शुद्ध नतीजा (अगस्त से)</td><td class=red>{R(OP)}</td></tr></table>
<div class=box><b>सीधी बात:</b> अगस्त से पंप लगभग बराबरी पर है। बिक्री से ₹2.54 लाख कमाए, पर खर्च, स्टाफ़ और ब्याज मिलाकर ₹2.68 लाख गए। सबसे बड़ा खर्च ब्याज है। उधार जल्दी वसूलकर SBI CC में डालें, तो ब्याज घटेगा और मुनाफ़ा बढ़ेगा।</div>
<h2>7. जुलाई 2020 से आज तक (एक नज़र में)</h2><table>
<tr><td class=l>कुल बिक्री (6.5 साल)</td><td>₹19.90 करोड़</td></tr><tr><td class=l>बिक्री का मुनाफ़ा</td><td>₹17.18 लाख</td></tr><tr><td class=l>खर्च + स्टाफ़ + ब्याज</td><td>₹68.72 लाख</td></tr>
<tr class=t><td class=l>शुद्ध नतीजा</td><td class=red>−₹51.53 लाख</td></tr><tr><td class=l>मालिक पर बाकी (2020 से)</td><td>₹24.96 लाख</td></tr>
<tr><td class=l>पंप की असली स्थिति (है + लेना − देना)</td><td class=red>−₹23.69 लाख</td></tr></table>
<h2>8. अब क्या करना है</h2><table>
<tr><td class=l style=width:4%>1</td><td class=l><b>टैंकर उतरते ही</b> उतरने से पहले और बाद की डिप लें और भेजें। HPCL को ₹9.73 लाख रोज़ की बिक्री से भेजते रहें।</td></tr>
<tr><td class=l>2</td><td class=l><b>डुआर्स से ₹1.58 लाख</b> इसी हफ़्ते मँगवाएँ। ब्रिज वाले काम पर तय करें: पूरी मज़दूरी (₹9.25 लाख) लेनी है या RA Bill।</td></tr>
<tr><td class=l>3</td><td class=l>बाबू, सुचुन, गुड्डू, बबलू, अरविंद से हर हफ़्ते उधार वसूली करें। नए उधार पर ₹5,000 की लिमिट रखें।</td></tr>
<tr><td class=l>4</td><td class=l>EDFS के ₹48,743 SBI CC में डालें। रतनचंद मेहता के ₹58,850 लौटाने की तारीख तय करें।</td></tr>
<tr><td class=l>5</td><td class=l>HSD-3 का मीटर चेक करवाएँ (17-Dec को 697 L कूदा था)। SBI CC का 10-Oct से 21-Dec का स्टेटमेंट मँगवाएँ।</td></tr></table>
<div class=ft><span>स्रोत: रजिस्टर, DSR, HPCL स्टेटमेंट · तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर)</span><span>मालिक हस्ताक्षर: ______________</span></div>"""
with sync_playwright() as p:
    b=p.chromium.launch()
    for html,out in [(DSR,'DSR_21-12-2026_Hindi.pdf'),(OWN,'Owner_Report_21-12-2026_Hindi.pdf')]:
        pg=b.new_page();pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{html}</body></html>");pg.pdf(path='/home/claude/hr/'+out,format='A4',print_background=True)
    b.close()
