"""Build the executive dashboard. Close Excel before running.
Requires the same pandas, numpy and openpyxl environment as stage 26.
Only the two dashboard sheets are regenerated; original is backed up.
"""
from pathlib import Path
from datetime import datetime
import hashlib, shutil, gc
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.properties import CalcProperties
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

ROOT=Path(__file__).resolve().parent
PATH=ROOT/'Competitive_Customer_Engagement_Model_v1.xlsx'
D='13_Dashboard'; S='14_Dashboard_Data'
NAVY='17324D'; BLUE='27658A'; PALE='EAF2F8'; WHITE='FFFFFF'; INK='20374B'
MONEY='"S$"#,##0.00;[Red]("S$"#,##0.00)'; PCT='0.00%;[Red](0.00%)'

def require(ok,msg):
    if not ok: raise ValueError(msg)
def digest(path):
    h=hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda:f.read(1048576),b''): h.update(chunk)
    return h.hexdigest()
def read(wb,s,t):
    ref=wb[s].tables[t].ref
    rows=iter(wb[s][ref]); headers=[c.value for c in next(rows)]
    return ref,pd.DataFrame(([c.value for c in row] for row in rows),columns=headers)
def snapshot(wb):
    return {(ws.title,t):read(wb,ws.title,t) for ws in wb.worksheets if ws.title not in (D,S) for t in ws.tables}
def formulas(wb, dashboard=False):
    return {(ws.title,c.coordinate):('StandardFormula',c.value) if isinstance(c.value,str) else (type(c.value).__name__,dict(vars(c.value))) for ws in wb.worksheets if (ws.title in (D,S))==dashboard for row in ws.iter_rows() for c in row if c.data_type=='f'}
def band(ws,r,c1,c2,text,fill=NAVY,size=12):
    ws.merge_cells(start_row=r,start_column=c1,end_row=r,end_column=c2)
    c=ws.cell(r,c1,text); c.fill=PatternFill('solid',fgColor=fill); c.font=Font(name='Calibri',size=size,bold=True,color=WHITE); c.alignment=Alignment(vertical='center',indent=1)
    ws.row_dimensions[r].height=25

def main():
    require(PATH.is_file(),'Workbook not found'); original=digest(PATH)
    print('Reading source tables...')
    wb=load_workbook(PATH)
    try:
        require(D in wb.sheetnames and S in wb.sheetnames,'Dashboard sheets missing')
        upstream=snapshot(wb); before=formulas(wb)
        def data(t): return next(v[1] for k,v in upstream.items() if k[1]==t)
        a=data('tblAssumptions'); p=dict(zip(a.Parameter,a.Value))
        o=data('tblRideOpportunities'); dec=data('tblCustomerDecisions'); seg=data('tblBehaviouralSegmentation'); roi=data('tblPromotionROI')
        require(len(roi)==21 and roi.Scenario_ID.is_unique,'Expected 21 unique scenarios')
        require(len(o)==len(dec) and o.Opportunity_ID.is_unique and dec.Opportunity_ID.is_unique,'Opportunity keys invalid')
        joined=o[['Opportunity_ID','Journey_Type']].merge(dec[['Opportunity_ID','Selected_Alternative','Grab_Conversion']],on='Opportunity_ID',validate='one_to_one')
        require(len(joined)==len(o),'Decision join incomplete')
        require(len(seg)==len(data('tblCustomers')) and seg.Customer_ID.is_unique,'Segmentation keys invalid')
        require(roi.loc[roi.Strategy_ID.eq('PS01')].shape[0]==1,'Control missing')
        require(np.allclose(roi.Incremental_Gross_Booking_Value*(float(p['Platform_Revenue_Rate'])-float(p['Platform_Variable_Cost_Rate']))-roi.Total_Campaign_Cost,roi.Net_Incremental_Contribution),'Financial reconciliation failed')
        # Independent numerical checks, including default recommendation and 33% sensitivity.
        def winner(m,budget,threshold):
            x=roi.copy(); x['net']=x.Incremental_Gross_Booking_Value*m-x.Total_Campaign_Cost
            x=x[(x.Strategy_ID=='PS01')|((x.Total_Campaign_Cost<=budget+1e-9)&(x.net>0)&(x.net>=threshold*x.Total_Campaign_Cost))]
            return x.sort_values(['net','Total_Campaign_Cost','Scenario_ID'],ascending=[False,True,True]).iloc[0].Scenario_ID
        default=winner(float(p['Platform_Revenue_Rate'])-float(p['Platform_Variable_Cost_Rate']),float(p['Promotion_Budget']),float(p['Minimum_Acceptable_ROI']))
        require(roi.loc[roi.Recommended_Scenario.eq(True),'Scenario_ID'].tolist()==[default],'Default recommendation mismatch')
        print('Source reconciliation and default recommendation: PASS')
        print('33% margin, existing budget:',winner(.33,float(p['Promotion_Budget']),float(p['Minimum_Acceptable_ROI'])))
        # Regenerate dedicated sheets only. No other worksheet is removed.
        for name in (D,S):
            pos=wb.index(wb[name]); del wb[name]; wb.create_sheet(name,pos)
        d=wb[D]; s=wb[S]; d.sheet_view.showGridLines=False; s.sheet_view.showGridLines=False
        # Scenario rows are ordered by ID, so ties resolve deterministically.
        roi=roi.sort_values('Scenario_ID').reset_index(drop=True)
        headers=['Scenario ID','Strategy','Discount','Incremental bookings','Incremental GBV','Campaign cost','Original net','Original ROI','Break-even margin','Sensitivity net','Sensitivity ROI','Feasible','Rank']
        s.append(headers)
        for i,r in enumerate(roi.itertuples(),2):
            # Direct source cell references are used instead of copied financial values.
            src=int(data('tblPromotionROI').index[data('tblPromotionROI').Scenario_ID.eq(r.Scenario_ID)][0])+2
            q="'12_Promotion_ROI'!"
            for col,source in enumerate(['A','C','D','K','V','Z','AA','AB'],1):
                s.cell(i,col,f'=IF({q}{source}{src}="","",{q}{source}{src})')
            s.cell(i,9,f'=IF(E{i}>0,F{i}/E{i},"")')
            s.cell(i,10,f'=E{i}*\'{D}\'!$D$8-F{i}')
            s.cell(i,11,f'=IF(F{i}>0,J{i}/F{i},"")')
            s.cell(i,12,f'=IF(A{i}="PS01_D0",1,IF(AND(\'{D}\'!$J$8="VALID",F{i}<=\'{D}\'!$J$6,J{i}>0,IF(F{i}>0,J{i}>=F{i}*\'{D}\'!$J$7,TRUE)),1,0))')
            s.cell(i,13,f'=IF(L{i}=0,"",1+COUNTIFS($L$2:$L$22,1,$J$2:$J$22,">"&J{i})+COUNTIFS($L$2:$L$22,1,$J$2:$J$22,J{i},$F$2:$F$22,"<"&F{i})+COUNTIFS($L$2:L{i},1,$J$2:J{i},J{i},$F$2:F{i},F{i})-1)')
        # Formula-driven summaries. Urgency uses a precomputed joined aggregate,
        # since opportunity and decision tables must be joined by ID, not row order.
        s['A25']='Behavioural segment'; s['B25']='Customers'
        segments=['Mixed_Behaviour','High_Conversion','Price_Responsive','Low_Conversion','Insufficient_Evidence','Time_Responsive']
        for i,label in enumerate(segments,26):
            s.cell(i,1,label); s.cell(i,2,f'=COUNTIF(tblBehaviouralSegmentation[Behavioural_Segment],A{i})')
        s['D25']='Journey urgency (synthetic truth)'; s['E25']='Grab bookings'; s['F25']='Opportunities'; s['G25']='Conversion'
        for i,label in enumerate(['Urgent','Routine','Flexible'],26):
            g=joined[joined.Journey_Type.eq(label)]; require(len(g)>0,'Missing journey type')
            s.cell(i,4,label); s.cell(i,5,int(g.Grab_Conversion.sum())); s.cell(i,6,len(g)); s.cell(i,7,f'=E{i}/F{i}'); s.cell(i,7).number_format=PCT
        s['D30']='Urgency counts: joined by Opportunity_ID at generation; rerun after source changes.'
        s['A34']='Discount (SGD)'
        for j,label in enumerate(['Blanket','Price targeting','Expanded targeting','Contextual targeting'],2): s.cell(34,j,label)
        for i,discount in enumerate(sorted(roi.loc[roi.Strategy_ID.ne('PS01'),'Discount_Amount'].unique()),35):
            s.cell(i,1,float(discount))
            for j,strategy in enumerate(['PS02','PS03','PS04','PS05'],2):
                rr=int(roi.index[(roi.Strategy_ID==strategy)&(roi.Discount_Amount==discount)][0])+2
                s.cell(i,j,f'=K{rr}'); s.cell(i,j).number_format=PCT
        for row in [1,25,34]:
            for c in s[row]:
                if c.value is not None: c.fill=PatternFill('solid',fgColor=NAVY); c.font=Font(color=WHITE,bold=True); c.alignment=Alignment(wrap_text=True)
            s.row_dimensions[row].height=32
        for j in range(1,14): s.column_dimensions[get_column_letter(j)].width=24 if j in (1,2,4) else 19
        for row in range(2,23):
            for col in [3,5,6,7,10]: s.cell(row,col).number_format=MONEY
            for col in [8,9,11]: s.cell(row,col).number_format=PCT
        s.freeze_panes='C2'
        for j in range(1,15): d.column_dimensions[get_column_letter(j)].width=13
        band(d,1,1,14,'CUSTOMER ENGAGEMENT | PROMOTIONAL ROI',size=18); d.row_dimensions[1].height=34
        d.merge_cells('A2:N2'); d['A2']='Independent Grab case study • Sebast Fock • Synthetic simulation, Sep–Nov 2026'; d['A2'].font=Font(color=BLUE,italic=True,size=11)
        band(d,4,1,14,'01  FINANCIAL DECISION INPUTS — blue cells are editable')
        for cell,label in [('A5','Revenue rate'),('A6','Variable cost'),('A8','Contribution'),('G6','Budget (SGD)'),('G7','Minimum ROI'),('G8','Input status')]:
            c=d[cell]; d.merge_cells(start_row=c.row,start_column=c.column,end_row=c.row,end_column=c.column+2); c.value=label; c.font=Font(bold=True,color=INK)
        for cell,key,fmt in [('D5','Platform_Revenue_Rate',PCT),('D6','Platform_Variable_Cost_Rate',PCT),('J6','Promotion_Budget',MONEY),('J7','Minimum_Acceptable_ROI',PCT)]:
            c=d[cell]; c.value=float(p[key]); c.number_format=fmt; c.fill=PatternFill('solid',fgColor=PALE); c.font=Font(color='0055AA',bold=True); c.comment=Comment('Default from tblAssumptions: '+key+'. Synthetic input; editable for sensitivity only.','Model')
        d['D8']='=D5-D6'; d['D8'].number_format=PCT
        d['J8']='=IF(AND(COUNT(D5:D6,J6:J7)=4,D5>=0,D5<=1,D6>=0,D6<=D5,J6>=0,J7>=-1),"VALID","INVALID")'
        for cells,lo,hi in [('D5:D6',0,1),('J6',0,1000000000),('J7',-1,1000000)]:
            dv=DataValidation(type='decimal',operator='between',formula1=lo,formula2=hi,allow_blank=False); dv.showErrorMessage=True; dv.error='Enter a valid numeric assumption.'; d.add_data_validation(dv); dv.add(cells)
        band(d,10,1,14,'02  RECOMMENDED SCENARIO — maximum feasible net contribution')
        sr=f"'{S}'!"; match=f'MATCH(1,{sr}$M$2:$M$22,0)'
        def tile(r,c,label,formula,fmt='General',width=3):
            d.merge_cells(start_row=r,start_column=c,end_row=r,end_column=c+width-1); x=d.cell(r,c,label); x.font=Font(color=BLUE,bold=True,size=10)
            d.merge_cells(start_row=r+1,start_column=c,end_row=r+1,end_column=c+width-1); x=d.cell(r+1,c,formula); x.font=Font(color=INK,bold=True,size=17); x.fill=PatternFill('solid',fgColor=PALE); x.number_format=fmt; x.alignment=Alignment(vertical='center'); d.row_dimensions[r+1].height=30
        def pick(col): return f'=IF($J$8<>"VALID","",INDEX({sr}${col}$2:${col}$22,{match}))'
        tile(11,1,'Scenario ID',pick('A')); tile(11,4,'Net contribution',pick('J'),MONEY); tile(11,7,'Campaign cost',pick('F'),MONEY); tile(11,10,'Incremental bookings',pick('D'),'#,##0')
        tile(14,1,'Strategy',pick('B'),width=5); tile(14,7,'ROI',f'=IF(OR(J8<>"VALID",G12=0),"N/A",D12/G12)',PCT); tile(14,10,'Discount',pick('C'),MONEY)
        band(d,17,1,14,'03  BASELINE MARKETPLACE AND CUSTOMER INTELLIGENCE')
        tile(18,1,'Customers','=COUNTA(tblCustomers[Customer_ID])','#,##0'); tile(18,4,'Ride opportunities','=COUNTA(tblRideOpportunities[Opportunity_ID])','#,##0'); tile(18,7,'Grab conversion','=COUNTIF(tblCustomerDecisions[Selected_Alternative],"Grab")/D19',PCT); tile(18,10,'Share of selected rides','=COUNTIF(tblCustomerDecisions[Selected_Alternative],"Grab")/(D19-COUNTIF(tblCustomerDecisions[Selected_Alternative],"Outside_Option"))',PCT)
        def chart(cls,title,catcol,datacol,start,end,anchor,percent=False):
            ch=cls(); ch.title=title; ch.width=15.4; ch.height=8; ch.add_data(Reference(s,min_col=datacol,min_row=start,max_row=end),titles_from_data=True); ch.set_categories(Reference(s,min_col=catcol,min_row=start+1,max_row=end)); ch.legend=None
            if percent: ch.y_axis.numFmt='0%'
            d.add_chart(ch,anchor)
        chart(BarChart,'Behavioural segments',1,2,25,31,'A21'); chart(BarChart,'Conversion by simulated urgency',4,7,25,28,'H21',True)
        band(d,38,1,14,'04  PROMOTIONAL PERFORMANCE AND BREAK-EVEN')
        ch=LineChart(); ch.title='ROI by discount and targeting strategy'; ch.width=20; ch.height=9; ch.add_data(Reference(s,min_col=2,max_col=5,min_row=34,max_row=39),titles_from_data=True); ch.set_categories(Reference(s,min_col=1,min_row=35,max_row=39)); ch.y_axis.numFmt='0%'; ch.x_axis.title='Discount (SGD)'; ch.legend.position='b'; d.add_chart(ch,'A40')
        rr=int(roi.index[roi.Scenario_ID.eq('PS05_D1')][0])+2
        tile(40,11,'Contextual S$1 break-even',f'={sr}I{rr}',PCT,width=4); tile(43,11,'Original contextual ROI',f'={sr}H{rr}',PCT,width=4); tile(46,11,'Sensitivity contextual ROI',f'={sr}K{rr}',PCT,width=4)
        for r,txt in [(59,'Interpretation: synthetic counterfactuals; no actual Grab data or causal field evidence.'),(60,'Financial sensitivity holds bookings and campaign costs fixed. Rerun upstream scripts for behavioural changes.'),(61,'Urgency is simulator ground truth, not an observable customer targeting feature. Budget is realised expenditure.'),(62,'No long-term retention or lifetime value is modelled. Original results remain in 12_Promotion_ROI.')]:
            d.merge_cells(start_row=r,start_column=1,end_row=r,end_column=14); d.cell(r,1,txt).font=Font(color=BLUE,italic=True,size=10)
        d.freeze_panes='A4'; d.sheet_view.zoomScale=80; d.print_options.horizontalCentered=True; d.print_area='A1:N62'; d.sheet_properties.pageSetUpPr.fitToPage=True; d.page_setup.orientation='landscape'; d.page_setup.paperSize=d.PAPERSIZE_A3; d.page_setup.fitToWidth=1; d.page_setup.fitToHeight=1
        wb.active=wb.index(d); wb.calculation=CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
        expected=formulas(wb,True); require(len(d._charts)==3,'Chart generation failed')
        require(digest(PATH)==original,'Original changed during build')
        stamp=datetime.now().strftime('%Y%m%d_%H%M%S_%f'); backups=ROOT/'Backups'; backups.mkdir(exist_ok=True); backup=backups/f'{PATH.stem}_{stamp}.xlsx'; shutil.copy2(PATH,backup); temp=ROOT/f'{PATH.stem}_{stamp}_temp.xlsx'; wb.save(temp)
    finally: wb.close(); del wb; gc.collect()
    wb=load_workbook(temp)
    try:
        after=snapshot(wb); require(after.keys()==upstream.keys(),'Upstream table set changed')
        for key,(ref,frame) in upstream.items():
            require(after[key][0]==ref,'Table range changed: '+key[1]); pd.testing.assert_frame_equal(frame,after[key][1],check_dtype=False,rtol=1e-12,atol=1e-12); print(key[1]+' preservation: PASS')
        require(formulas(wb)==before,'Upstream formulas changed'); require(formulas(wb,True)==expected,'Dashboard formulas changed'); require(len(wb[D]._charts)==3,'Chart preservation failed')
        print(f'Upstream formulas ({len(before)}): PASS'); print(f'Dashboard formulas ({len(expected)}) and three charts: PASS')
    finally: wb.close(); del wb; gc.collect()
    require(digest(PATH)==original and digest(backup)==original,'Original or backup changed'); temp.replace(PATH)
    print('Original workbook replacement: PASS'); print('Backup retained:',backup.name); print('Open Excel to calculate formulas and perform visual UAT. Default recommendation:',default)
if __name__=='__main__': main()
