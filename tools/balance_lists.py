import openpyxl, datetime, sys
from playwright.sync_api import sync_playwright

SRC = sys.argv[1]; OUT = sys.argv[2]; ASOF = "24-12-2026"
wb = openpyxl.load_workbook(SRC, data_only=True)

def ind(x):
    x = round(x); neg = x < 0; s = str(abs(int(x)))
    if len(s) > 3:
        h, t = s[:-3], s[-3:]; g = []
        while len(h) > 2: g.insert(0, h[-2:]); h = h[:-2]
        if h: g.insert(0, h)
        s = ",".join(g) + "," + t
    return ("-" if neg else "") + s

def collect(sheet, last=None):
    ws = wb[sheet]; d = {}
    for r in range(3, (last or ws.max_row) + 1):
        dt, n, c, cr, dr, f, g = [ws.cell(r, k).value for k in range(1, 8)]
        if not n or not isinstance(dt, datetime.datetime): continue
        k = str(n).strip().upper()
        e = d.setdefault(k, {"name": str(n).strip(), "in": 0, "out": 0, "sheet": 0, "last": dt, "n": 0})
        e["in"] += cr or 0; e["out"] += dr or 0; e["sheet"] = f or 0; e["last"] = dt; e["n"] += 1
    for k2, e in d.items(): e["bal"] = e["sheet"] if k2 == "MOON SINGH" else e["in"] - e["out"]
    return list(d.values())

FONT = "/tmp/fnt/package/files/noto-sans-devanagari-devanagari-400-normal.woff2"
FONTB = "/tmp/fnt/package/files/noto-sans-devanagari-devanagari-700-normal.woff2"
CSS = f"""@font-face{{font-family:D;src:url(file://{FONT})}}@font-face{{font-family:D;font-weight:700;src:url(file://{FONTB})}}
@page{{size:A4;margin:12mm}}body{{font-family:Arial,D,sans-serif;font-size:10.5pt;color:#1a1a1a}}
.hd{{background:#0b4f8a;color:#fff;padding:12px 16px;border-radius:8px}}.hd h1{{margin:0;font-size:16pt}}.hd div{{font-size:9pt;opacity:.9}}
table{{width:100%;border-collapse:collapse;margin-top:10px}}th{{background:#eef3fa;font-size:9pt;text-align:right;padding:6px;border:1px solid #d5dde8}}
td{{padding:5px 6px;border:1px solid #e1e6ee;text-align:right}}td.l,th.l{{text-align:left}}tr.tot td{{background:#eef3fa;font-weight:700}}
.red{{color:#b42318;font-weight:700}}.grn{{color:#067647;font-weight:700}}h2{{font-size:12pt;margin:16px 0 0;color:#0b4f8a}}
.box{{margin-top:12px;padding:9px 12px;border-left:4px solid #e0a100;background:#fff8e6}}.note{{font-size:8.5pt;color:#555;margin-top:6px}}
.ft{{margin-top:22px;font-size:9pt;display:flex;justify-content:space-between}}"""

def table(rows, head_in, head_out, cls_fn, lab_fn, tot_label):
    h = f"<table><tr><th>#</th><th class=l>Party</th><th>Aakhri entry</th><th>{head_in}</th><th>{head_out}</th><th>Baaki (₹)</th><th class=l>Kiska</th></tr>"
    for i, e in enumerate(rows, 1):
        h += (f"<tr><td>{i}</td><td class=l>{e['name']}</td><td>{e['last']:%d-%m-%Y}</td><td>{ind(e['in'])}</td><td>{ind(e['out'])}</td>"
              f"<td class={cls_fn(e['bal'])}>{ind(abs(e['bal']))}</td><td class='l {cls_fn(e['bal'])}'>{lab_fn(e['bal'])}</td></tr>")
    return h + "</table>"

def render(html, path):
    with sync_playwright() as p:
        b = p.chromium.launch(); pg = b.new_page()
        pg.set_content(html, wait_until="networkidle"); pg.pdf(path=path, format="A4", print_background=True)
        b.close()

# ---------- Other Party ----------
op = collect("Party Credit Accounts")
REC = {"VIVEK VERMA", "RAVISH SINGH", "GOLU SINGH", "SURAJ MEHTA", "SUCHUN SINGH", "RAVI SINGH", "RAJENDRA SINGH BADIHA", "RANJAN PRAJAPATI", "CHOTU SINGH PANSA (DUSRA)", "NIRANJAN PRAJAPATI", "GULAM SAREVER", "JAIKUSH SINGH", "SONU SINGH BADIHA", "RAJAN SINGH"}
recs = [e for e in op if e["name"].upper() in REC]
op = [e for e in op if abs(e["bal"]) >= 1 and "DOOARS" not in e["name"].upper() and e["name"].upper() not in REC]
pay = sorted([e for e in op if e["bal"] > 0], key=lambda e: -e["bal"])
rec = sorted([e for e in op if e["bal"] < 0], key=lambda e: e["bal"])
tp = sum(e["bal"] for e in pay); tr = -sum(e["bal"] for e in rec)
mism = [e for e in op if abs(e["sheet"] - e["bal"]) >= 1]
cls = lambda b: "grn" if b > 0 else "red"; lab = lambda b: "Pump ko lautana" if b > 0 else "Party se lena"
body = f"""<div class=hd><h1>Other Party Balance List</h1><div>वंशीधर पेट्रोलियम, HPCL पंसा · {ASOF} तक · स्रोत: Register "Party Credit Accounts"</div></div>
<h2>Pump ko lautana hai (party se paisa liya) — {len(pay)} party</h2>{table(pay,'Party se mila (₹)','Party ko diya (₹)',cls,lab,'')}
<table><tr class=tot><td class=l>Kul lautana</td><td>₹{ind(tp)}</td></tr></table>
<h2>Party se lena hai — {len(rec)} party</h2>{table(rec,'Party se mila (₹)','Party ko diya (₹)',cls,lab,'')}
<table><tr class=tot><td class=l>Kul lena</td><td>₹{ind(tr)}</td></tr></table>
<div class=box><b>Net:</b> pump ko kul ₹{ind(tp - tr)} other party ko lautana hai (₹{ind(tp)} lautana − ₹{ind(tr)} lena).</div>
<h2>Sirf record (hisaab me nahi)</h2>"""+table(recs,"Party se mila (₹)","Party ko diya (₹)",cls,lab,"")+f"""<div class=note>Vivek Verma, Ravish Singh, Golu Singh, Suraj Mehta aur 10 aur chhote khate sirf record ke liye hai, upar ke jod me nahi. Moon Singh me Sandhya Devi ka khata shamil hai. Chotu Singh = Jay Prakash Singh, Gudu Singh = Basant Singh. Dooars Construction alag advance khata hai, is list me nahi. Jinka baaki 0 hai, woh list me nahi hain.
{''.join(f"<br>Dhyan: {e['name']} ka Register sheet me baaki ₹{ind(e['sheet'])} dikh raha hai, tareekh-war jod se ₹{ind(e['bal'])} aata hai (list me tareekh-war jod liya hai)." for e in mism)}</div>
<div class=ft><span>तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर) · {ASOF}</span><span>हस्ताक्षर: ____________</span></div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{body}</body></html>", OUT + "/Other_Party_Balance_List_24Dec2026.pdf")
print("OP", len(pay), tp, len(rec), tr, [e["name"] for e in mism])

# ---------- Credit Sales ----------
ws = wb["Credit Sales"]
last = max(r for r in range(3, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, datetime.datetime))
cs = [e for e in collect("Credit Sales", last) if abs(e["bal"]) >= 1]
old = [e for e in cs if e["last"].year <= 2021]
doo = [e for e in cs if "DOOARS" in e["name"].upper()]
cur = sorted([e for e in cs if e not in old and e not in doo], key=lambda e: -e["bal"])
tc = sum(e["bal"] for e in cur); to = sum(e["bal"] for e in old); td = sum(e["bal"] for e in doo)
cls2 = lambda b: "red" if b > 0 else "grn"; lab2 = lambda b: "Udhar baaki" if b > 0 else "Advance"
body = f"""<div class=hd><h1>Credit Sales (Udhar) Balance List</h1><div>वंशीधर पेट्रोलियम, HPCL पंसा · {ASOF} तक · स्रोत: Register "Credit Sales"</div></div>
<h2>Chalu udhar — {len(cur)} party</h2>{table(cur,'Udhar (₹)','Jama / wapas (₹)',cls2,lab2,'')}
<table><tr class=tot><td class=l>Kul chalu udhar</td><td>₹{ind(tc)}</td></tr></table>
<h2>Alag khata</h2>{table(doo,'Udhar (₹)','Jama / wapas (₹)',cls2,lab2,'')}
<h2>Purana udhar (Mar-2021)</h2>{table(old,'Udhar (₹)','Jama / wapas (₹)',cls2,lab2,'')}
<div class=box><b>Kul udhar lena:</b> ₹{ind(tc + td)} (chalu ₹{ind(tc)} + Dooars ₹{ind(td)}). Purana Mar-2021 ka ₹{ind(to)} alag hai; sab milakar ₹{ind(tc + td + to)}.</div>
<div class=note>Dooars Construction ka diesel advance/NEFT se settle hota hai, isliye alag dikhaya hai. Jinka baaki 0 hai, woh list me nahi hain.</div>
<div class=ft><span>तैयार: धर्मेन्द्र कुमार सिंह (मैनेजर) · {ASOF}</span><span>हस्ताक्षर: ____________</span></div>"""
render(f"<html><head><meta charset=utf-8><style>{CSS}</style></head><body>{body}</body></html>", OUT + "/Credit_Sales_Balance_List_24Dec2026.pdf")
print("CS", len(cur), tc, td, to)
