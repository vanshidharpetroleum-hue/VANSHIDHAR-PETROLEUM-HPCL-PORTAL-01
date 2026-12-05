"""(4-Dec-2026 tak) Owner ke liye saral Hindi (Devanagari) hisaab PDF. Chalana: python tools/gen_owner_hindi.py <recalc Register.xlsx> <out.pdf>"""
import sys,base64
REGF,OUT=sys.argv[1],sys.argv[2]
sys.argv=['x',REGF]
exec(open(__file__.replace('gen_owner_hindi_dec.py','gen_owner_all.py')).read().split('CSS=open')[0])
F='/tmp/fnt/package/files/noto-sans-devanagari-devanagari-%s-normal.woff2'
ff=''.join("@font-face{font-family:NSD;font-weight:%s;src:url(data:font/woff2;base64,%s)}"%(w,base64.b64encode(open(F%w,'rb').read()).decode()) for w in (400,700))
L=lambda v:('₹%.2f करोड़'%(v/1e7) if abs(v)>=1e7 else '₹%.2f लाख'%(v/1e5)).replace('₹-','-₹')
cls=lambda v:'red' if v<0 else 'grn'
DEC=dict(fy='Dec-2026',hsd=1544.08+3093.33+3395.83,ms=656.97+609.26+733.05,sales=1034598,purchase=1210302.58,exp=0,staff=3340,interest=0)
DEC['gross']=DEC['sales']-DEC['purchase']; DEC['net']=DEC['gross']-DEC['exp']-DEC['staff']-DEC['interest']
allr=allr+[DEC]; T={k:sum(x[k] for x in allr) for k in ['hsd','ms','sales','purchase','gross','exp','staff','interest','net']}
FYH={'Dec-2026':'1–4 दिसंबर 2026','2020-21':'2020-21 (जुलाई से)','2026-27':'2026-27 (अप्रैल-जुलाई)','Aug-Nov 2026':'अगस्त-नवंबर 2026'}
yrow=''.join(f"<tr><td>{FYH.get(x['fy'],x['fy'])}</td><td>{ind(x['sales'])}</td><td>{ind(x['purchase'])}</td><td class={cls(x['gross'])}>{ind(x['gross'])}</td><td>{ind(x['exp']+x['staff']+x['interest'])}</td><td class={cls(x['net'])}><b>{ind(x['net'])}</b></td></tr>" for x in allr)
MH={'Aug-26':'अगस्त','Sep-26':'सितंबर','Oct-26':'अक्टूबर','Nov-26':'नवंबर'}
mrow=''.join(f"<tr><td>{MH.get(mn_[i],mn_[i])}</td><td>{ind(rs['vals'][i])}</td><td class={cls(rgp['vals'][i])}>{ind(rgp['vals'][i])}</td><td>{ind(re_['vals'][i]+rst['vals'][i]+ri['vals'][i])}</td><td class={cls(rop['vals'][i])}><b>{ind(rop['vals'][i])}</b></td></tr>" for i in range(len(mn_)))
FYP={'2026-27':'2026-27 (Apr-Jul)'}
PD={k:fy.get(FYP.get(k,k),0) for k in own}
PAN_REG=sum(d for _,_,d in pm); OAN=sum(rod['vals'])  # File 01 ke owner debit me party transfer pehle se shamil hai
MOVE=PD.get('2026-27',0); PD['2026-27']=0  # manager: yeh 13,37,427 Aug-30 Nov 2026 ka hai
own2={k:((c,d-MOVE) if k=='2026-27' else (c,d)) for k,(c,d) in own.items()}
orow=''.join(f"<tr><td>{FYH.get(k,k)}</td><td>{ind(c)}</td><td>{ind(d-PD[k])}</td><td>{ind(PD[k])}</td><td>{ind(d)}</td><td class={cls(c-d)}>{ind(c-d)}</td></tr>" for k,(c,d) in own2.items())
OCN=100000; PUP=100000  # 27-Nov: Ashwini ne personal se Upendra ko 1,00,000 (malik ka credit + party ko diya)
orow+=f"<tr><td>अगस्त-30 नवंबर 2026</td><td>{ind(OCN)}</td><td>{ind(OAN)}</td><td>{ind(MOVE+PUP)}</td><td>{ind(OAN+MOVE+PUP)}</td><td class=red>{ind(OCN-OAN-MOVE-PUP)}</td></tr>"
import openpyxl as _ox, datetime as _dt
_P=_ox.load_workbook(REGF,data_only=True)['Party Credit Accounts']; DPG=0; DUP=0
for _r in range(3,_P.max_row+1):
    _a=_P.cell(_r,1).value; _e=_P.cell(_r,5).value or 0
    if isinstance(_a,_dt.datetime) and _a>=_dt.datetime(2026,12,1) and _e:
        if 'upendra' in str(_P.cell(_r,2).value).lower(): DUP+=_e
        else: DPG+=_e
DOC=DUP; DOW=20000  # Dec: malik ne Upendra ko personal se 2L (credit); 5-Dec Vicky Singh ki mummy ko 20,000 (malik ka kharcha)
orow+=f"<tr><td>1–5 दिसंबर 2026</td><td>{ind(DOC)}</td><td>{ind(DOW)}</td><td>{ind(DPG+DUP)}</td><td>{ind(DOW+DPG+DUP)}</td><td class={cls(DOC-DOW-DPG-DUP)}>{ind(DOC-DOW-DPG-DUP)}</td></tr>"
oc=oc+OCN+DOC; PT=sum(PD.values())+MOVE+PUP+DPG+DUP; KL=sum(d for c,d in own.values())+OAN+PUP+DOW+DPG+DUP; OD=KL-PT; FR=oc-KL
give=[(n,v) for n,_,v in rows if v and v[0]>0 and n!='Dooars Construction']; take=[(n,v) for n,_,v in rows if v and v[0]<0]
prow=''.join(f"<tr><td>{n}</td><td>{ind(v[0])}</td><td>{v[1]}</td></tr>" for n,v in sorted(give,key=lambda z:-z[1][0]))
trow=''.join(f"<tr><td>{n}</td><td>{ind(-v[0])}</td><td>{v[1]}</td></tr>" for n,v in take)
ud=sorted(((k,v[0]-v[1]) for k,v in cs.items() if v[0]-v[1]>0),key=lambda z:-z[1])
urow=''.join(f"<tr><td>{k}</td><td>{ind(b)}</td><td style='text-align:left'>{'पुराना (मार्च-2021)' if k in ('Tutu Singh Japla','Roushan Singh Bihra') else ''}</td></tr>" for k,b in ud)
UD=sum(b for _,b in ud); ADVv=globals().get('ADV',0)
nb=sum(x['total'] for x in nov); nms=sum(x['ms'] for x in nov); nhs=sum(x['hsd'] for x in nov); nsh=sum(x['short'] for x in nov)
give_t=sum(v[0] for _,v in give); take_t=sum(-v[0] for _,v in take)
CSS=ff+"""*{box-sizing:border-box}body{margin:0;font-family:NSD,Arial,sans-serif;color:#172033;font-size:13.5px;line-height:1.55}
.p{padding:22px 30px}.hd{background:#0b4f91;color:#fff;border-radius:12px;padding:18px 22px}.hd h1{margin:0;font-size:25px}.hd .s{font-size:14px;opacity:.92;margin-top:4px}
h2{font-size:17px;margin:20px 0 6px;color:#0b4f91;border-bottom:2px solid #dce3ec;padding-bottom:3px}
table{width:100%;border-collapse:collapse;font-size:12.5px;margin-top:4px}th,td{border:1px solid #d5deea;padding:5px 8px;text-align:right}th{background:#eef3f9}td:first-child,th:first-child{text-align:left}
tr.t td{font-weight:bold;background:#f2f5f9}.red{color:#b42318}.grn{color:#11793a}
.cards{display:grid;grid-template-columns:repeat(3,1fr);gap:9px;margin-top:10px}.c{border:1px solid #dce3ec;border-radius:10px;padding:8px 10px}.c .l{font-size:12px;color:#5a6b82;font-weight:bold}.c .v{font-size:19px;font-weight:700}
.box{border-left:4px solid #e08a00;background:#fff8ec;padding:8px 12px;margin-top:10px;border-radius:4px}.info{border-left:4px solid #0b4f91;background:#eef5fd;padding:8px 12px;margin-top:10px;border-radius:4px}
.note{font-size:12px;color:#4a5568;margin-top:4px}ol,ul{margin:4px 0;padding-left:22px}tr{page-break-inside:avoid}h2{page-break-after:avoid}.box,.info,.cards{page-break-inside:avoid}
.ft{margin-top:24px;font-size:12px;color:#5a6b82;display:flex;justify-content:space-between;border-top:1px solid #dce3ec;padding-top:6px}"""
H=f"""<!doctype html><html><head><meta charset=utf-8><style>{CSS}</style></head><body><div class=p>
<div class=hd><h1>वंशीधर पेट्रोलियम – HPCL, पंसा</h1><div class=s>मालिक श्री अश्विनी कुमार सिंह जी के लिए पूरा हिसाब · जुलाई 2020 से 5 दिसंबर 2026 तक<br>तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर) · तारीख: 05-12-2026</div></div>

<h2>1. एक नज़र में (जुलाई 2020 से 4 दिसंबर 2026)</h2>
<div class=cards>
<div class=c><div class=l>कुल बिक्री</div><div class=v>{L(T['sales'])}</div></div>
<div class=c><div class=l>कुल तेल ख़रीद (HPCL)</div><div class=v>{L(T['purchase'])}</div></div>
<div class=c><div class=l>बिक्री − ख़रीद</div><div class="v {cls(T['gross'])}">{L(T['gross'])}</div></div>
<div class=c><div class=l>डीज़ल (HSD) बिका</div><div class=v>{ind(T['hsd'])} लीटर</div></div>
<div class=c><div class=l>पेट्रोल (MS) बिका</div><div class=v>{ind(T['ms'])} लीटर</div></div>
<div class=c><div class=l>पंप ख़र्च + स्टाफ़ + बैंक ब्याज</div><div class=v>{L(T['exp']+T['staff']+T['interest'])}</div></div></div>
<div class=box><b>सीधी भाषा में:</b> 6 साल 4 महीने में पंप ने लगभग <b>{L(T['sales'])}</b> का तेल बेचा और HPCL से <b>{L(T['purchase'])}</b> का तेल ख़रीदा। बिक्री में से ख़रीद घटाने पर <b>{L(T['gross'])}</b> बचे। इसमें से पंप का ख़र्च ({L(T['exp'])}), स्टाफ़ की तनख़्वाह ({L(T['staff'])}) और बैंक का ब्याज ({L(T['interest'])}) घटाने पर हिसाब <b class=red>{L(T['net'])}</b> आता है।</div>
<div class=info><b>ध्यान दें:</b> यह "पैसा आया − पैसा गया" का हिसाब है, पक्का मुनाफ़ा-घाटा नहीं। इसमें <b>टैंक में बचा तेल</b> और <b>HPCL खाते में जमा/बाक़ी पैसा</b> नहीं जोड़ा गया है। पक्का मुनाफ़ा-घाटा CA इन दोनों को जोड़कर बनाएगा।</div>

<h2>2. साल-वार हिसाब (रुपये में)</h2>
<table><tr><th>साल (अप्रैल-मार्च)</th><th>बिक्री</th><th>ख़रीद</th><th>बिक्री − ख़रीद</th><th>ख़र्च + स्टाफ़ + ब्याज</th><th>बचत / (घाटा)</th></tr>{yrow}
<tr class=t><td>कुल</td><td>{ind(T['sales'])}</td><td>{ind(T['purchase'])}</td><td>{ind(T['gross'])}</td><td>{ind(T['exp']+T['staff']+T['interest'])}</td><td class={cls(T['net'])}>{ind(T['net'])}</td></tr></table>
<div class=note>हरा = बचत, लाल = घाटा (माइनस)। 1 से 26 अगस्त 2026 पंप बंद था। 1–4 दिसंबर: DSR की बिक्री; ख़रीद में 1 दिसंबर को उतरा टैंकर (इनवॉइस 9026847025, 30-11-2026) – पेट्रोल 4,000 L ₹4,12,467.65 + डीज़ल 8,000 L ₹7,97,834.93 = ₹12,10,302.58। इसका ज़्यादातर तेल अभी टैंक में है, इसलिए दिसंबर का घाटा असली नहीं है।</div>

<h2>3. अगस्त 2026 से महीने-वार असली मुनाफ़ा</h2>
<table><tr><th>महीना</th><th>बिक्री</th><th>तेल पर मुनाफ़ा (स्टॉक जोड़कर)</th><th>ख़र्च + स्टाफ़ + ब्याज</th><th>शुद्ध मुनाफ़ा / (घाटा)</th></tr>{mrow}
<tr class=t><td>कुल</td><td>{ind(sum(rs['vals']))}</td><td>{ind(sum(rgp['vals']))}</td><td>{ind(sum(re_['vals'])+sum(rst['vals'])+sum(ri['vals']))}</td><td class={cls(sum(rop['vals']))}>{ind(sum(rop['vals']))}</td></tr></table>
<div class=note>यहाँ टैंक का स्टॉक भी जोड़ा गया है, इसलिए यह असली मुनाफ़ा है। अक्टूबर में घाटा ज़्यादा ख़र्च/ब्याज की वजह से है।</div>

<h2>4. मालिक का लेन-देन</h2>
<p>"मालिक ने दिया" = मालिक ने पंप में पैसा डाला। "मालिक ने लिया" = पंप से मालिक के काम के लिए पैसा गया।</p>
<table><tr><th>साल</th><th>मालिक ने दिया</th><th>मालिक ने ख़ुद लिया</th><th>मालिक के कहने पर दूसरी पार्टी को दिया</th><th>मालिक के खाते कुल लिया</th><th>फ़र्क़</th></tr>{orow}
<tr class=t><td>कुल</td><td>{ind(oc)}</td><td>{ind(OD)}</td><td>{ind(PT)}</td><td>{ind(KL)}</td><td class={cls(FR)}>{ind(FR)}</td></tr></table>
<div class=box>मालिक ने पंप में कुल <b>{L(oc)}</b> डाले। मालिक ने ख़ुद <b>{L(OD)}</b> लिए और उनके खाते से दूसरी पार्टियों को <b>{L(PT)}</b> दिए गए – यानी मालिक के खाते में कुल <b>{L(KL)}</b> गया। <b>फ़र्क़: {L(FR)}</b> (माइनस = मालिक ने डाले से ज़्यादा पंप से लिया/दिलवाया)।</div>
<div class=note><b>ध्यान दें:</b> पुरानी फ़ाइल 01 में "मालिक ने लिया" की रक़म में दूसरी पार्टी को दिया पैसा पहले से शामिल है, इसलिए उसे अलग नहीं जोड़ा गया (पहले वाली रिपोर्ट में यह दो बार गिना गया था)। 27-Nov (₹1,00,000) और 2-Dec (₹2,00,000) को मालिक ने अपने निजी खाते से उपेन्द्र कुमार सिंह को पैसा लौटाया (पंप से नहीं) – यह मालिक का डाला और पार्टी को दिया दोनों में जुड़ा है। 1–4 दिसंबर में पंप से पार्टियों को ₹{ind(DPG)} दिया/घटाया गया (रविश, जयकुश, गुड्डू ब्याज, मून सिंह, सोनू सिंह, गोलू सिंह)। ₹13,37,427 (दूसरी पार्टी) मैनेजर के अनुसार अगस्त-30 नवंबर 2026 का है – फ़ाइल 01 में यह 2026-27 में दर्ज था, इसलिए वहाँ से हटाकर अगस्त-नवंबर में दिखाया है (एक ही बार गिना)। रजिस्टर की पार्टी शीट में अगस्त-नवंबर का जोड़ ₹{ind(PAN_REG)} है – अंतर मिलाना है।</div>

<h2>5. दूसरी पार्टियों का हिसाब (उधार लिया हुआ पैसा)</h2>
<p>इन लोगों से पंप/मालिक के काम के लिए पैसा लिया गया था। यह रक़म <b>इनको लौटानी है</b>:</p>
<table><tr><th>पार्टी</th><th>लौटाना बाक़ी (₹)</th><th>आख़िरी एंट्री</th></tr>{prow}
<tr class=t><td>कुल</td><td>{ind(give_t)}</td><td></td></tr></table>
<div class=note>छोटू सिंह, गुड्डू सिंह और मून सिंह पर 3% ब्याज की शर्त है। जिन पार्टियों का बाक़ी 0 हो गया है, वे यहाँ नहीं दिखाई गईं। Dooars Construction का पुराना पार्टी खाता (₹43,446, 28-10-2026) यहाँ नहीं गिना गया – उनका सही हिसाब ₹2,07,730 एडवांस है (भाग 6)।</div>
<p style="margin-top:8px">उल्टा, इन लोगों से <b>पंप को पैसा लेना है</b>:</p>
<table><tr><th>पार्टी</th><th>लेना बाक़ी (₹)</th><th>आख़िरी एंट्री</th></tr>{trow}
<tr class=t><td>कुल</td><td>{ind(take_t)}</td><td></td></tr></table>
<div class=note>रविश सिंह: 2 दिसंबर को ₹80,000 दिए, फिर ₹21,500 + ₹3,000 + ₹35,000 + ₹5,000 लिए – अब उनसे ₹5,900 लेना है। जयकुश सिंह से ₹79 लेना है। गोलू सिंह का हिसाब 4 दिसंबर को ₹50,000 देकर साफ़।</div>

<h2>6. ग्राहकों का उधार (क्रेडिट सेल) – जो पैसा वसूलना है</h2>
<table><tr><th>ग्राहक</th><th>बाक़ी (₹)</th><th style="text-align:left">नोट</th></tr>{urow}
<tr class=t><td>कुल</td><td>{ind(UD)}</td><td></td></tr></table>
<div class=box>कुल <b>₹{ind(UD)}</b> उधार वसूलना है। इसमें मार्च 2021 का पुराना ₹1,70,000 (टुटू सिंह + रौशन सिंह) है, जो बहुत पुराना है। इसके बिना नया उधार <b>₹{ind(UD-170000)}</b> है।</div>
<div class=info><b>Dooars Construction:</b> 30 नवंबर को ₹4,00,000 आने के बाद उनका ₹2,07,730 एडवांस था। 2 और 3 दिसंबर को टैंकर से 1,500 + 1,500 लीटर डीज़ल (₹1,53,195 + ₹1,53,195) दिया। एडवांस ख़त्म, अब उनसे <b>₹98,660 लेना है</b> (ऊपर की सूची में शामिल)।</div>

<h2>7. नवंबर 2026 (1 से 30 तारीख़)</h2>
<div class=cards>
<div class=c><div class=l>बिक्री</div><div class=v>₹{ind(nb)}</div></div>
<div class=c><div class=l>पेट्रोल / डीज़ल</div><div class=v>{ind(nms)} / {ind(nhs)} ली.</div></div>
<div class=c><div class=l>शुद्ध मुनाफ़ा (स्टॉक जोड़कर)</div><div class="v {cls(rop['vals'][-1])}">₹{ind(rop['vals'][-1])}</div></div>
<div class=c><div class=l>मालिक ने लिया</div><div class=v>₹{ind(rod['vals'][-1])}</div></div>
<div class=c><div class=l>स्टाफ़ को दिया</div><div class=v>₹{ind(rst['vals'][-1])}</div></div>
<div class=c><div class=l>कैश कम आया (शॉर्ट)</div><div class=v>₹{ind(nsh)}</div></div></div>
<h3 style="font-size:15px;margin:14px 0 4px">30 नवंबर का दिन</h3>
<ul><li>पेट्रोल 319.40 लीटर बिका = ₹34,150 (डीज़ल नहीं बिका)। कैश ₹10,182, UPI ₹20,415, कुल जमा ₹34,097, शॉर्ट ₹53।</li>
<li>मालिक ने ₹1,100 कैश लिया। स्टाफ़ सौरभ को ₹100। उधार: राजेन्द्र सिंह ₹400, विवेक सिंह ₹500। अंकित मलाकार ने ₹200 पुराना उधार लौटाया।</li>
<li>बलजीत विश्वकर्मा को ₹50,000 दिए (₹6,500 आज की बिक्री + ₹43,500 पुराना कैश), जो GPay से SBI CC खाते में आ गए। आज GPay में कुल ₹63,915 आए।</li></ul>

<h2>7-ख. दिसंबर 2026 (1 से 4 तारीख़)</h2>
<table><tr><th>दिन</th><th>पेट्रोल L</th><th>डीज़ल L</th><th>बिक्री ₹</th><th>नकद</th><th>UPI</th><th>पार्टी</th><th>उधार</th><th>स्टाफ़</th><th>शॉर्ट(+)/ज़्यादा(−)</th></tr>
<tr><td>1 दिसंबर</td><td colspan=9 style='text-align:center'>पंप बंद – रात को टैंकर (पेट्रोल 4,000 + डीज़ल 8,000 L) उतरा; डिप से पेट्रोल 81.69 L, डीज़ल 145.94 L कम</td></tr>
<tr><td>2 दिसंबर</td><td>733.05</td><td>3,395.83</td><td>4,25,194</td><td>55,562</td><td>1,56,498</td><td>49,000</td><td>1,63,895</td><td>0</td><td class=red>239</td></tr>
<tr><td>3 दिसंबर</td><td>609.26</td><td>3,093.33</td><td>3,81,064</td><td>62,135</td><td>94,069</td><td>64,712</td><td>1,60,155</td><td>0</td><td class=grn>−7</td></tr>
<tr><td>4 दिसंबर</td><td>656.97</td><td>1,544.08</td><td>2,28,340</td><td>62,238</td><td>98,816</td><td>23,001</td><td>40,651</td><td>3,340</td><td class=red>294</td></tr>
<tr class=t><td>कुल</td><td>1,999.28</td><td>8,033.24</td><td>10,34,598</td><td>1,79,935</td><td>3,49,383</td><td>1,36,713</td><td>3,64,701</td><td>3,340</td><td class=red>526</td></tr></table>
<div class=note>4 दिसंबर की बिक्री में ग्रीस ₹400 शामिल। स्टाफ़ एडवांस: सौरभ ₹240 + धर्मेन्द्र ₹3,100। 5 दिसंबर को मालिक के कहने पर विक्की सिंह की मम्मी को ₹20,000 नकद (पंप का पुराना कैश) दिया – मालिक के खाते में।</div>

<h2>8. बैंक और स्टॉक (4 दिसंबर)</h2>
<ul><li><b>SBI CC खाता:</b> 24 अगस्त 2026 को ₹30,00,000 की CC लिमिट। रजिस्टर के हिसाब से 4 दिसंबर को खाते में <b>₹4,40,998</b> (2 दिसंबर ₹2,48,113 + 3 दिसंबर UPI ₹94,069 + 4 दिसंबर UPI ₹98,816), यानी लगभग <b>₹25,59,002 CC लोन बक़ाया</b>। बैंक ब्याज/चार्ज इसमें नहीं।</li>
<li><b>HPCL खाता:</b> 30 नवंबर का टैंकर बिल ₹12,10,302.58 (पेट्रोल 4,000 + डीज़ल 8,000 L), तेल 1 दिसंबर रात उतरा – रजिस्टर की तेल ख़रीद में दिसंबर में दर्ज। उसके बाद कोई नया भुगतान नहीं – HPCL में पंप का <b>₹10,757.97</b> जमा।</li>
<li><b>टैंक स्टॉक:</b> 4 दिसंबर सुबह डिप – पेट्रोल 3,397 L, डीज़ल 2,456 L। 4 दिसंबर की बिक्री के बाद किताब से पेट्रोल लगभग 2,740 L, डीज़ल लगभग <b>912 L</b> – डीज़ल का टैंकर जल्दी मँगाना है।</li></ul>
<div style="display:none">
<ul><li><b>SBI CC खाता:</b> 24 अगस्त 2026 को State Bank of India ने ₹30,00,000 की CC लोन लिमिट दी। 30 नवंबर को खाते में ₹7,475 बचा (रजिस्टर), यानी बैंक का <b>लगभग ₹29,92,525 CC लोन बक़ाया</b> है, जिस पर ब्याज लगता है। 30 नवंबर को Dooars के ₹4 लाख और ₹63,915 आए, और HPCL को तेल के लिए ₹12,04,000 भेजे गए।</li>
<li><b>HPCL खाता:</b> 30 नवंबर को नया टैंकर बिल ₹12,10,302.58 (पेट्रोल 4,000 + डीज़ल 8,000 लीटर), तेल 1 दिसंबर को उतरा। HPCL में पंप का <b>₹10,757.97</b> जमा है।</li>
<li><b>टैंक स्टॉक (DSR):</b> पेट्रोल 796.82 लीटर, डीज़ल 1,002.20 लीटर। असली डिप (नाप) 1 दिसंबर सुबह लेकर मिलाया जाएगा।</li></ul>

</div>
<h2>9. जो बातें अभी पक्की करनी हैं</h2>
<ol><li>1 दिसंबर टैंकर में पेट्रोल 81.69 L और डीज़ल 145.94 L कम (डीज़ल 21.86 L टैंकर में ही कम) – HPCL को शिकायत।</li>
<li>3 दिसंबर DSR में MS-3 की ओपनिंग 10,45,599.27 लिखी, जबकि 2 दिसंबर की क्लोज़िंग 10,45,594.27 (5 L अंतर)।</li>
<li>मून सिंह: 28 सितंबर का ₹500 ट्रैक्टर डीज़ल बाक़ी से नहीं कटा।</li><li>पुरानी फ़ाइल में पार्टियों का कुल ₹58,53,325 लिखा है, पर पार्टी-वार जोड़ ₹17,33,325 आता है। ₹41,20,000 का यह फ़र्क़ CA से मिलाना है।</li>
<li>SBI CC: रजिस्टर और बैंक स्टेटमेंट में ₹571.62 का छोटा फ़र्क़ है। 9 बैंक स्टेटमेंट PDF दोबारा चाहिए।</li>
<li>रविश सिंह के 27 नवंबर वाले ₹20,000 ("खाते में किसी का डाला") की पुष्टि।</li></ol>

<h2>शब्दों का मतलब</h2>
<ul><li><b>MS</b> = पेट्रोल, <b>HSD</b> = डीज़ल। <b>DSR</b> = रोज़ की बिक्री रिपोर्ट।</li>
<li><b>शॉर्ट</b> = जितना पैसा आना चाहिए था, उससे कम आया। <b>एडवांस</b> = पार्टी ने पहले पैसा दे दिया, तेल बाद में लेगी।</li>
<li><b>CC खाता</b> = SBI का कैश-क्रेडिट खाता, जिस पर बैंक ब्याज लेता है।</li></ul>
<div class=ft><span>तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर)</span><span>वंशीधर पेट्रोलियम, HPCL पंसा · हस्ताक्षर: ____________</span></div>
</div></body></html>"""
open('/home/claude/hindi/owner_hindi.html','w').write(H)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch(); pg=b.new_page(); pg.goto('file:///home/claude/hindi/owner_hindi.html'); pg.wait_for_timeout(800)
    pg.pdf(path=OUT,format='A4',print_background=True,margin={'top':'8mm','bottom':'8mm','left':'4mm','right':'4mm'}); b.close()
print('ok',OUT)
