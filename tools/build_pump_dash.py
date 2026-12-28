# usage: build_pump_dash.py recalced_register.xlsx out.html  — har din dobara chalao, data apne aap badhta hai
import sys,json,datetime,openpyxl
wb=openpyxl.load_workbook(sys.argv[1],data_only=True)
days=[];mon={}
for r in wb['Daily Report'].iter_rows(min_row=4,values_only=True):
  if isinstance(r[0],datetime.datetime) and isinstance(r[7],(int,float)):
    d=r[0];days.append([d.strftime('%Y-%m-%d'),r[2] or 0,r[4] or 0,r[7] or 0,r[8] or 0])
    k=d.strftime('%Y-%m');m=mon.setdefault(k,[0,0,0,0]);m[0]+=r[2] or 0;m[1]+=r[4] or 0;m[2]+=r[7] or 0;m[3]+=r[8] or 0
fs=[r for r in wb['Fuel Stock Ledger'].iter_rows(min_row=3,values_only=True) if isinstance(r[0],datetime.datetime)][-1]
bal={}
for r in wb['Credit Sales'].iter_rows(min_row=3,values_only=True):
  if r[1] and str(r[1]).strip()!='KUL BAAKI' and isinstance(r[5],(int,float)):bal[str(r[1]).strip()]=r[5]
ud=sorted([[k,round(v)] for k,v in bal.items() if v>1],key=lambda x:-x[1])
adv=sorted([[k,round(-v)] for k,v in bal.items() if v<-1],key=lambda x:-x[1])
def last(sh,col):
  v=None
  for r in wb[sh].iter_rows(min_row=3,values_only=True):
    if isinstance(r[col],(int,float)) and isinstance(r[0],(datetime.datetime,int,float)):v=r[col]
  return v
D=dict(days=days,mon=mon,stock=dict(date=fs[0].strftime('%d-%m-%Y'),ms=fs[4],hsd=fs[9],msv=fs[5],hsdv=fs[10]),ud=ud,adv=adv,
  hpcl=-(last('HPCL ',5) or 0),sbi=last('SBI CC Bank Ledger',5),asof=days[-1][0])
html=open(__file__.replace('build_pump_dash.py','pump_dash_template.html')).read().replace('/*DATA*/null',json.dumps(D))
open(sys.argv[2],'w').write(html);print('ok',D['asof'],len(days),D['hpcl'],D['sbi'])
