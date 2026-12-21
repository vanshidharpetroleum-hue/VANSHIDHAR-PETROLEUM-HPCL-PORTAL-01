import openpyxl
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.worksheet.datavalidation import DataValidation
wb=openpyxl.Workbook()
H=PatternFill('solid',fgColor='0B4F8A');HF=Font(bold=True,color='FFFFFF');T=Font(bold=True,size=14,color='0B4F8A')
th=Side(style='thin',color='C9D3E0');B=Border(left=th,right=th,top=th,bottom=th)
IN=PatternFill('solid',fgColor='FFF8E1');TOT=PatternFill('solid',fgColor='EEF3FA')
def sheet(ws,title,heads,widths,n=400,form=None,tot=None):
    ws['A1']=title;ws['A1'].font=T;ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(heads))
    ws['A2']='पीले खाने भरें, नीले अपने-आप बनेंगे · वंशीधर पेट्रोलियम, HPCL पंसा';ws['A2'].font=Font(italic=True,color='666666')
    for i,(h,w) in enumerate(zip(heads,widths),1):
        c=ws.cell(3,i,h);c.fill=H;c.font=HF;c.alignment=Alignment(wrap_text=True,horizontal='center',vertical='center');c.border=B
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w
    ws.row_dimensions[3].height=34;ws.freeze_panes='B4'
    for r in range(4,4+n):
        for i in range(1,len(heads)+1):
            c=ws.cell(r,i);c.border=B
            L=openpyxl.utils.get_column_letter(i)
            if form and L in form:
                c.value=form[L].replace('{r}',str(r)).replace('{p}',str(r-1));c.fill=TOT
            else:c.fill=IN
            if i==1:c.number_format='DD-MM-YYYY'
            elif i>2:c.number_format='#,##0.00'
    if tot:
        r=4+n;ws.cell(r,1,'कुल').font=Font(bold=True)
        for L in tot:ws[f'{L}{r}']=f'=SUM({L}4:{L}{r-1})';ws[f'{L}{r}'].font=Font(bold=True);ws[f'{L}{r}'].number_format='#,##0.00'
    return ws
ws=wb.active;ws.title='रोज़ की बिक्री'
sheet(ws,'रोज़ की बिक्री (DSR)',['तारीख','पेट्रोल रेट','पेट्रोल बिक्री (L)','पेट्रोल ₹','डीज़ल रेट','डीज़ल बिक्री (L)','डीज़ल ₹','कुल बिक्री ₹','कैश','UPI / HP Pay','उधार','पार्टी','खर्च (कैश से)','कुल आया','कम(+)/ज़्यादा(−)','नोट'],
 [12,9,11,12,9,11,12,13,11,12,11,10,11,13,12,30],366,{'D':'=IF(C{r}="","",B{r}*C{r})','G':'=IF(F{r}="","",E{r}*F{r})','H':'=IF(AND(C{r}="",F{r}=""),"",N(D{r})+N(G{r}))','N':'=IF(H{r}="","",SUM(I{r}:M{r}))','O':'=IF(H{r}="","",H{r}-N{r})'},list('CDFGHIJKLMNO'))
sheet(wb.create_sheet('स्टॉक-डिप'),'टैंक स्टॉक (सुबह की डिप = कल की क्लोज़िंग)',['तारीख','पेट्रोल ओपनिंग डिप (L)','पेट्रोल टैंकर (L)','पेट्रोल बिक्री (L)','पेट्रोल किताब क्लोज़िंग','पेट्रोल अगली सुबह डिप','पेट्रोल कमी/बढ़त','डीज़ल ओपनिंग डिप (L)','डीज़ल टैंकर (L)','डीज़ल बिक्री (L)','डीज़ल किताब क्लोज़िंग','डीज़ल अगली सुबह डिप','डीज़ल कमी/बढ़त','डेंसिटी MS / HSD'],
 [12,12,11,11,12,12,11,12,11,11,12,12,11,16],366,{'E':'=IF(B{r}="","",B{r}+N(C{r})-N(D{r}))','F':'=IF(B{p}="","",B{p})'.replace('{p}','{r}+1') ,'G':'=IF(OR(E{r}="",F{r}=""),"",F{r}-E{r})','K':'=IF(H{r}="","",H{r}+N(I{r})-N(J{r}))','L':'=IF(H{r}="","",H{r})','M':'=IF(OR(K{r}="",L{r}=""),"",L{r}-K{r})'},list('CDGIJM'))
# fix F/L to next row's opening
ws2=wb['स्टॉक-डिप']
for r in range(4,370):
    ws2[f'F{r}']=f'=IF(B{r+1}="","",B{r+1})';ws2[f'L{r}']=f'=IF(H{r+1}="","",H{r+1})'
sheet(wb.create_sheet('कैश बुक'),'कैश बुक (गल्ला)',['तारीख','विवरण','आया ₹','गया ₹','बाकी ₹','किसको / किससे'],[12,40,13,13,14,24],500,{'E':'=IF(AND(C{r}="",D{r}=""),"",N(E{p})+N(C{r})-N(D{r}))'},list('CD'))
sheet(wb.create_sheet('उधार खाता'),'उधार खाता (ग्राहक)',['तारीख','ग्राहक का नाम','विवरण / बिल नं.','उधार दिया ₹','वापस आया ₹','इस ग्राहक का बाकी ₹','तरीका (कैश/UPI)'],[12,24,34,13,13,15,14],600,{'F':'=IF(B{r}="","",SUMIFS($D$4:D{r},$B$4:B{r},B{r})-SUMIFS($E$4:E{r},$B$4:B{r},B{r}))'},list('DE'))
sheet(wb.create_sheet('दूसरी पार्टी'),'दूसरी पार्टी (जिनसे पैसा लिया / तेल दिया)',['तारीख','पार्टी का नाम','विवरण','पंप ने लिया ₹','पंप ने दिया / तेल ₹','पंप को देना बाकी ₹'],[12,24,36,14,15,16],400,{'F':'=IF(B{r}="","",SUMIFS($D$4:D{r},$B$4:B{r},B{r})-SUMIFS($E$4:E{r},$B$4:B{r},B{r}))'},list('DE'))
sheet(wb.create_sheet('HPCL खाता'),'HPCL खाता',['तारीख','विवरण (इनवॉइस / NEFT / HP Pay)','रेफ़ / UTR','तेल खरीद (इनवॉइस) ₹','भेजा / HP Pay ₹','HPCL को देना ₹'],[12,38,18,15,15,15],300,{'F':'=IF(AND(D{r}="",E{r}=""),"",N(F{p})+N(D{r})-N(E{r}))'},list('DE'))
sheet(wb.create_sheet('बैंक (SBI CC)'),'SBI CC खाता',['तारीख','विवरण','UTR / रेफ़','जमा ₹','निकासी ₹','बाकी ₹'],[12,38,18,14,14,15],400,{'F':'=IF(AND(D{r}="",E{r}=""),"",N(F{p})+N(D{r})-N(E{r}))'},list('DE'))
sheet(wb.create_sheet('खर्च व स्टाफ़'),'पंप खर्च और स्टाफ़',['तारीख','किस्म (खर्च/स्टाफ़/ब्याज/बिजली)','विवरण','रकम ₹','कैसे दिया'],[12,22,40,13,14],400,None,['D'])
dv=DataValidation(type='list',formula1='"पंप खर्च,स्टाफ़,ब्याज,बिजली,मरम्मत,मालिक"',allow_blank=True);wb['खर्च व स्टाफ़'].add_data_validation(dv);dv.add('B4:B403')
s=wb.create_sheet('महीने का सार');s['A1']='महीने का सार (अपने-आप)';s['A1'].font=T
hd=['महीना (1 तारीख)','बिक्री ₹','पेट्रोल L','डीज़ल L','HPCL से खरीद ₹','खर्च + स्टाफ़ ₹','उधार दिया ₹','उधार वापस ₹','अनुमानित मुनाफ़ा ₹']
for i,h in enumerate(hd,1):
    c=s.cell(3,i,h);c.fill=H;c.font=HF;c.alignment=Alignment(wrap_text=True,horizontal='center');s.column_dimensions[openpyxl.utils.get_column_letter(i)].width=15
import datetime
D="'रोज़ की बिक्री'";U="'उधार खाता'";K="'खर्च व स्टाफ़'";P="'HPCL खाता'"
for k in range(12):
    r=4+k;s.cell(r,1,datetime.date(2027 if k else 2026,(12+k-1)%12+1,1)).number_format='MMM-YYYY'
    rng=lambda sh,col:f'SUMIFS({sh}!{col}:{col},{sh}!A:A,">="&A{r},{sh}!A:A,"<"&EDATE(A{r},1))'
    s[f'B{r}']='='+rng(D,'H');s[f'C{r}']='='+rng(D,'C');s[f'D{r}']='='+rng(D,'F');s[f'E{r}']='='+rng(P,'D');s[f'F{r}']='='+rng(K,'D');s[f'G{r}']='='+rng(U,'D');s[f'H{r}']='='+rng(U,'E')
    s[f'I{r}']=f'=B{r}-E{r}-F{r}'
    for c in 'BCDEFGHI':s[f'{c}{r}'].number_format='#,##0'
s['A17']='नोट: "अनुमानित मुनाफ़ा" = बिक्री − HPCL खरीद − खर्च। टैंकर वाले महीने में स्टॉक बदलने से कम-ज़्यादा दिखेगा।';s['A17'].font=Font(italic=True,color='666666')
wb.move_sheet('महीने का सार',-8)
wb.save('/home/claude/book/Vanshidhar_Petroleum_Hisab_Book.xlsx');print('ok')
