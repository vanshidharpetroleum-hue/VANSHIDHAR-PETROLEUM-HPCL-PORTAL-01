from playwright.sync_api import sync_playwright
F="/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2"
CSS=f"""@font-face{{font-family:D;src:url(file://{F%400})}}@font-face{{font-family:D;font-weight:700;src:url(file://{F%700})}}
*{{box-sizing:border-box}}@page{{size:A4;margin:9mm 11mm 9mm 9mm}}body{{font-family:Arial,D;font-size:9.5pt;margin:0}}.pg{{page-break-after:always}}
.hd{{display:flex;justify-content:space-between;border-bottom:3px solid #0b4f8a;padding-bottom:4px;margin-bottom:6px}}.hd b{{font-size:13pt;color:#0b4f8a}}
table{{width:99%;border-collapse:collapse;margin-bottom:6px;table-layout:fixed}}td,th{{border:1px solid #777;padding:0 4px;height:21px}}th{{background:#e8eef7;font-size:8.5pt;height:26px}}
h3{{margin:6px 0 3px;color:#0b4f8a;font-size:10.5pt}}.cov{{text-align:center;padding-top:200px}}.cov h1{{font-size:30pt;color:#0b4f8a;margin:0}}.small{{font-size:8.5pt;color:#444}}"""
def hd(t):return f"<div class=hd><b>{t}</b><span>वंशीधर पेट्रोलियम, HPCL पंसा · तारीख: ____/____/20____ · पेज नं. ____</span></div>"
def tbl(cols,n,w=None):
    h=''.join(f"<th{(' style=width:'+w[i]) if w else ''}>{c}</th>" for i,c in enumerate(cols))
    return f"<table><tr>{h}</tr>"+("<tr>"+"<td></td>"*len(cols)+"</tr>")*n+"</table>"
P=[]
P.append("<div class='pg cov'><h1>वंशीधर पेट्रोलियम</h1><h2>HPCL डीलर, पंसा, हैदरनगर, पलामू (झारखंड)</h2><h2 style='margin-top:40px'>पेट्रोल पंप हिसाब बुक</h2><p>वर्ष: 20____ से 20____ &nbsp; · &nbsp; बुक नं. ______</p><p style='margin-top:80px'>मालिक: श्री अश्विनी कुमार सिंह &nbsp;·&nbsp; मैनेजर: धर्मेन्द्र कुमार सिंह</p></div>")
P.append("<div class=pg>"+hd('सूची और भरने का तरीका')+"""<table><tr><th>भाग</th><th>क्या लिखें</th><th>कब</th></tr>
<tr><td>1. रोज़ का पन्ना (DSR)</td><td>मीटर, डिप, बिक्री, कैश, UPI, उधार, खर्च</td><td>रोज़ शाम</td></tr>
<tr><td>2. उधार खाता</td><td>हर ग्राहक का अलग पन्ना – उधार और वापसी</td><td>जब भी उधार/वापसी</td></tr>
<tr><td>3. दूसरी पार्टी खाता</td><td>जिनसे पंप ने पैसा लिया, जिन्हें तेल/पैसा दिया</td><td>जब भी लेन-देन</td></tr>
<tr><td>4. HPCL खाता</td><td>टैंकर इनवॉइस, NEFT, HP Pay सेटलमेंट</td><td>हर टैंकर/पेमेंट</td></tr>
<tr><td>5. बैंक (SBI CC) खाता</td><td>जमा, निकासी, ब्याज, बाकी</td><td>रोज़ / स्टेटमेंट से</td></tr>
<tr><td>6. कैश बुक</td><td>गल्ले में आया-गया, रात का गिना कैश</td><td>रोज़</td></tr>
<tr><td>7. खर्च व स्टाफ़</td><td>बिजली, मरम्मत, तनख्वाह, एडवांस</td><td>जब भी</td></tr>
<tr><td>8. महीने का सार</td><td>महीने की बिक्री, खरीद, खर्च, उधार, मुनाफ़ा</td><td>महीने के आख़िर में</td></tr></table>
<h3>ज़रूरी नियम</h3><ol><li>सुबह की हाथ की डिप = पिछले दिन की क्लोज़िंग स्टॉक।</li><li>कुल आया (कैश+UPI+उधार+पार्टी+खर्च) = कुल बिक्री; फ़र्क हो तो उसी दिन कारण लिखें।</li><li>हर उधार पर बिल नंबर और ग्राहक के हस्ताक्षर।</li><li>पुराना उधार वापस आए तो वह बिक्री में नहीं, उधार खाते में "वापस" में लिखें।</li><li>डीज़ल/पेट्रोल 3,000 L से नीचे जाए तो टैंकर बुक करें।</li><li>हर रात कैश गिनकर कैश बुक में लिखें और हस्ताक्षर करें।</li></ol></div>""")
day=hd('1. रोज़ का पन्ना (DSR)')+"<h3>A. मीटर रीडिंग</h3>"+tbl(['नोज़ल','तेल','ओपनिंग मीटर','क्लोज़िंग मीटर','टेस्टिंग (L)','शुद्ध बिक्री (L)','रेट ₹','रकम ₹'],0)
day=day.replace('</table>',''.join(f"<tr><td>{n}</td><td>{'MS' if n.startswith('MS') else 'HSD'}</td>"+'<td></td>'*6+"</tr>" for n in ['MS-1','MS-2','MS-3','HSD-1','HSD-2','HSD-3'])+"<tr><th colspan=5>कुल पेट्रोल / डीज़ल</th><td></td><td></td><td></td></tr></table>")
day+="<h3>B. टैंक स्टॉक</h3><table><tr><th>तेल</th><th>सुबह की डिप (cm)</th><th>ओपनिंग (L)</th><th>टैंकर (L)</th><th>बिक्री (L)</th><th>किताब क्लोज़िंग (L)</th><th>डेंसिटी / तापमान</th></tr><tr><td>पेट्रोल (MS)</td>"+'<td></td>'*6+"</tr><tr><td>डीज़ल (HSD)</td>"+'<td></td>'*6+"</tr></table>"
day+="<h3>C. पैसा कहाँ से आया</h3><table><tr><th style='width:28%'>तरीका</th><th style='width:18%'>रकम ₹</th><th>विवरण</th></tr>"+''.join(f"<tr><td>{m}</td><td></td><td></td></tr>" for m in ['कैश','HP Pay','Google Pay / PhonePe','उधार (नीचे लिस्ट)','दूसरी पार्टी','मालिक','खर्च (कैश से)','<b>कुल आया</b>','<b>कुल बिक्री</b>','<b>कम / ज़्यादा</b>'])+"</table>"
day+="<h3>D. आज का उधार</h3>"+tbl(['नाम','गाड़ी / बिल नं.','तेल','लीटर','रकम ₹','हस्ताक्षर'],5)
day+="<h3>E. कैश</h3><table><tr><td>पिछला कैश ₹</td><td></td><td>आज का कैश ₹</td><td></td><td>खर्च/बैंक में ₹</td><td></td><td>रात को गिना ₹</td><td></td></tr></table><p>मैनेजर हस्ताक्षर: ____________ &nbsp;&nbsp; मालिक हस्ताक्षर: ____________</p>"
for i in range(31):P.append(f"<div class=pg>{day}</div>")
led=lambda t,cols,w:f"<div class=pg>{hd(t)}<p>नाम: ______________________ &nbsp; मोबाइल: ______________ &nbsp; पता: ______________</p>{tbl(cols,34,w)}</div>"
for i in range(10):P.append(led('2. उधार खाता',['तारीख','विवरण / बिल नं.','उधार दिया ₹','वापस आया ₹','बाकी ₹','हस्ताक्षर'],['11%','35%','13%','13%','13%','15%']))
for i in range(5):P.append(led('3. दूसरी पार्टी खाता',['तारीख','विवरण','पंप ने लिया ₹','पंप ने दिया / तेल ₹','पंप को देना बाकी ₹'],['11%','41%','16%','16%','16%']))
for i in range(3):P.append(f"<div class=pg>{hd('4. HPCL खाता')}{tbl(['तारीख','इनवॉइस / NEFT / HP Pay','रेफ़ / UTR','MS L','HSD L','खरीद ₹','भेजा ₹','HPCL को देना ₹'],36)}</div>")
for i in range(3):P.append(f"<div class=pg>{hd('5. बैंक (SBI CC) खाता')}{tbl(['तारीख','विवरण','UTR','जमा ₹','निकासी ₹','बाकी ₹'],36)}</div>")
for i in range(4):P.append(f"<div class=pg>{hd('6. कैश बुक')}{tbl(['तारीख','विवरण','आया ₹','गया ₹','बाकी ₹','हस्ताक्षर'],36)}</div>")
for i in range(3):P.append(f"<div class=pg>{hd('7. खर्च व स्टाफ़')}{tbl(['तारीख','किस्म','विवरण','रकम ₹','किसको दिया','हस्ताक्षर'],36)}</div>")
P.append("<div>"+hd('8. महीने का सार')+tbl(['महीना','बिक्री ₹','पेट्रोल L','डीज़ल L','HPCL खरीद ₹','खर्च+स्टाफ़ ₹','ब्याज ₹','उधार बाकी ₹','मुनाफ़ा ₹'],12)+"<h3>महीने के आख़िर में बाकी</h3>"+tbl(['कैश ₹','SBI CC ₹','HPCL को देना ₹','उधार लेना ₹','पार्टी को देना ₹','स्टॉक MS / HSD L'],2)+"</div>")
with sync_playwright() as p:
    b=p.chromium.launch();pg=b.new_page();pg.set_content(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{''.join(P)}</body></html>");pg.pdf(path='/home/claude/book/Hisab_Book_Khali_Print.pdf',format='A4',print_background=True);b.close()
