# usage: build_pump_dash.py recalced_register.xlsx out.html  — har din dobara chalao, data apne aap badhta hai
import sys,json,datetime,openpyxl
wb=openpyxl.load_workbook(sys.argv[1],data_only=True)
def _dt(v):
  if isinstance(v,(int,float)) and 40000<v<60000: return datetime.datetime(1899,12,30)+datetime.timedelta(days=int(v))
  return v
for _ws in wb:
  for _row in _ws.iter_rows(max_col=1):
    _c=_row[0]
    if isinstance(_c.value,(int,float)) and 40000<_c.value<60000: _c.value=_dt(_c.value)
days=[];mon={}
for r in wb['Daily Report'].iter_rows(min_row=4,values_only=True):
  if isinstance(r[0],datetime.datetime) and isinstance(r[7],(int,float)):
    d=r[0];days.append([d.strftime('%Y-%m-%d'),r[2] or 0,r[4] or 0,r[7] or 0,r[8] or 0])
    k=d.strftime('%Y-%m');m=mon.setdefault(k,[0,0,0,0]);m[0]+=r[2] or 0;m[1]+=r[4] or 0;m[2]+=r[7] or 0;m[3]+=r[8] or 0
fs=[r for r in wb['Fuel Stock Ledger'].iter_rows(min_row=3,values_only=True) if isinstance(r[0],datetime.datetime)][-1]
bal={}
for r in wb['Credit Sales'].iter_rows(min_row=3,values_only=True):
  if r[1] and str(r[1]).strip()!='KUL BAAKI' and r[6]!='Radd' and isinstance(r[5],(int,float)):bal[str(r[1]).strip()]=r[5]
ud=sorted([[k,round(v)] for k,v in bal.items() if v>1],key=lambda x:-x[1])
adv=sorted([[k,round(-v)] for k,v in bal.items() if v<-1],key=lambda x:-x[1])
def last(sh,col):
  v=None
  for r in wb[sh].iter_rows(min_row=3,values_only=True):
    if isinstance(r[col],(int,float)) and isinstance(r[0],(datetime.datetime,int,float)):v=r[col]
  return v
HIST=None
if len(sys.argv)>3:
  o=openpyxl.load_workbook(sys.argv[3],data_only=True)
  hm=[[r[0].strftime('%Y-%m'),r[2] or 0,r[3] or 0,r[4] or 0,r[5] or 0,(r[7] or 0)+(r[8] or 0),r[9] or 0,r[10] or 0] for r in o['Monthly Summery'].iter_rows(min_row=4,values_only=True) if isinstance(r[0],datetime.datetime)]
  dd=wb['Dashboard'];dv={}
  for rr in range(5,15):
    k=dd.cell(rr,1).value
    if k:dv[k.strip()]=dd.cell(rr,2).value or 0
  for k,m in mon.items():
    if k>='2026-08':
      row=[x for x in range(18,30) if str(dd.cell(x,1).value or '').startswith(datetime.date(int(k[:4]),int(k[5:]),1).strftime('%b-%y'))]
      if row:x=row[0];hm.append([k,m[0],m[1],dd.cell(x,2).value or 0,dd.cell(x,3).value or 0,(dd.cell(x,5).value or 0)+(dd.cell(x,6).value or 0),0,dd.cell(x,7).value or 0])
  ys=[x for x in o['Yearly Report'].iter_rows(min_row=4,max_row=11,values_only=True) if x[0]];OT=ys[-1]
  fy={}
  for m in hm:
    y,mo=int(m[0][:4]),int(m[0][5:]);k=f"{y}-{str(y+1)[2:]}" if mo>=4 else f"{y-1}-{str(y)[2:]}"
    a=fy.setdefault(k,[0]*7)
    for i in range(7):a[i]+=m[i+1]
  HIST=dict(months=hm,fy=[[k]+v for k,v in sorted(fy.items())],tot=dict(sales=OT[3]+dv['Kul bikri (Sales)'],pur=OT[4]+dv['Tel kharid (Purchase)'],exp=OT[6]+OT[7]+dv['Pump kharcha']+dv['Staff payment'],int=OT[8]+dv['Debit interest'],net=OT[9]+dv['Operating munafa / (ghata)'],ms=OT[2]+sum(m[0] for k,m in mon.items()),hsd=OT[1]+sum(m[1] for k,m in mon.items())))
D=dict(hist=HIST,days=days,mon=mon,stock=dict(date=fs[0].strftime('%d-%m-%Y'),ms=fs[4],hsd=fs[9],msv=fs[5],hsdv=fs[10]),ud=ud,adv=adv,
  hpcl=-(last('HPCL ',5) or 0),sbi=last('SBI CC Bank Ledger',5),asof=days[-1][0])
html=open(__file__.replace('build_pump_dash.py','pump_dash_template.html')).read().replace('/*DATA*/null',json.dumps(D))
open(sys.argv[2],'w').write(html);print('ok',D['asof'],len(days),D['hpcl'],D['sbi'])
