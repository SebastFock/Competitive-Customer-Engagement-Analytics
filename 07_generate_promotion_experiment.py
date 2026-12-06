"""Paired promotional scenario simulation. Close Excel before running.
Detailed records are streamed into a separate CSV to keep the workbook usable.
"""
from pathlib import Path
from datetime import datetime
import hashlib, shutil, gc
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment

ROOT=Path(__file__).resolve().parent
PATH=ROOT/'Competitive_Customer_Engagement_Model_v1.xlsx'
DETAIL='11_Promotion_Experiment'
ROI='12_Promotion_ROI'
UPSTREAM=[('01_Assumptions','tblAssumptions'),('02_Customers','tblCustomers'),('03_Ride_Opportunities','tblRideOpportunities'),('04_Locations','tblLocations'),('04_Locations','tblZones'),('04_Locations','tblLocationWeights'),('05_Customer_Travel_Profiles','tblCustomerTravelProfiles'),('06_Journey_Purpose_Rules','tblJourneyPurposes'),('06_Journey_Purpose_Rules','tblPurposeWeights'),('06_Journey_Purpose_Rules','tblUrgencyWeights'),('06_Journey_Purpose_Rules','tblPurposeTimeWeights'),('07_Marketplace_Conditions','tblMarketplaceConditions'),('08_Platform_Quotations','tblPlatformQuotations'),('09_Customer_Decisions','tblCustomerDecisions'),('10_Behavioural_Segmentation','tblBehaviouralSegmentation')]
DC='Scenario_ID Strategy_ID Discount_Amount Opportunity_ID Customer_ID Behavioural_Segment Grab_Available Relative_Fare_Index Promotion_Offered Effective_Discount Baseline_Alternative Promoted_Alternative Baseline_Grab_Conversion Promoted_Grab_Conversion Incremental_Booking Cannibalised_Booking Promotion_Redeemed Grab_Quoted_Fare Customer_Payable_Fare Baseline_Gross_Booking_Value Promoted_Gross_Booking_Value Incremental_Gross_Booking_Value Incremental_Contribution Promotion_Expenditure Campaign_Delivery_Cost Net_Incremental_Contribution'.split()
RC='Scenario_ID Strategy_ID Strategy_Name Discount_Amount Total_Opportunities Eligible_Opportunities Offers_Issued Customers_Targeted Baseline_Bookings Promoted_Bookings Incremental_Bookings Conversion_Rate Conversion_Uplift_PP Promotions_Redeemed Cannibalised_Bookings Cannibalisation_Rate Competitor_Capture Informal_Ride_Capture Outside_Option_Capture Baseline_Gross_Booking_Value Promoted_Gross_Booking_Value Incremental_Gross_Booking_Value Incremental_Contribution Promotion_Expenditure Campaign_Delivery_Cost Total_Campaign_Cost Net_Incremental_Contribution Promotion_ROI Cost_Per_Incremental_Booking Within_Budget Meets_ROI_Threshold Profit_Rank Recommended_Scenario'.split()
ALTS=np.array(['Grab','Licensed_Competitor','Informal_Ride','Outside_Option'])

def require(ok,msg):
    if not ok: raise ValueError(msg)
def digest(path):
    h=hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda:f.read(1024*1024),b''): h.update(chunk)
    return h.hexdigest()
def read(wb,s,t):
    ref=wb[s].tables[t].ref
    rows=iter(wb[s][ref]); headers=[c.value for c in next(rows)]
    return ref,pd.DataFrame(([c.value for c in row] for row in rows),columns=headers)
def formulas(wb):
    return {(ws.title,c.coordinate):('StandardFormula',c.value) if isinstance(c.value,str) else (type(c.value).__name__,dict(vars(c.value))) for ws in wb.worksheets if ws.title not in (DETAIL,ROI) for row in ws.iter_rows() for c in row if c.data_type=='f'}
def equal(a,b):
    pd.testing.assert_frame_equal(a.reset_index(drop=True),b.reset_index(drop=True),check_dtype=False,rtol=1e-12,atol=1e-12)
def main():
    require(PATH.is_file(),'Workbook not found')
    original=digest(PATH)
    print('Reading upstream tables...')
    wb=load_workbook(PATH,data_only=True)
    try: snapshots={t:read(wb,s,t) for s,t in UPSTREAM}
    finally: wb.close(); del wb; gc.collect()
    def data(t): return snapshots[t][1]
    a=data('tblAssumptions'); require(a.Parameter.is_unique,'Duplicate parameters')
    params=dict(zip(a.Parameter,a.Value))
    def p(k,lo=0,hi=np.inf):
        v=float(params[k]); require(np.isfinite(v) and lo<=v<=hi,'Invalid parameter: '+k); return v
    discounts=[p(f'Discount_Level_{i}') for i in range(1,6)]
    require(len(set(discounts))==5 and min(discounts)>0,'Discounts must be distinct and positive')
    cap=p('Maximum_Discount_Fare_Proportion',0,1); mn=p('Promotion_Response_Multiplier_Min'); mx=p('Promotion_Response_Multiplier_Max',mn)
    threshold=p('Contextual_Fare_Index_Threshold'); revenue=p('Platform_Revenue_Rate',0,1); variable=p('Platform_Variable_Cost_Rate',0,revenue)
    funding=p('Platform_Discount_Funding_Rate',0,1); delivery=p('Campaign_Cost_Per_Offer'); budget=p('Promotion_Budget'); minroi=p('Minimum_Acceptable_ROI',-1)
    o=data('tblRideOpportunities'); o=o.loc[o.Experiment_Phase.eq('Promotion'),['Opportunity_ID','Customer_ID']].copy()
    q=data('tblPlatformQuotations'); q=q.loc[q.Platform.eq('Grab'),['Opportunity_ID','Is_Available','Quoted_Fare','Base_Fare','Distance_Charge','Duration_Charge']]
    seg=data('tblBehaviouralSegmentation')[['Customer_ID','Behavioural_Segment']]
    # Construct targeting inputs before joining hidden simulator state.
    b=o.merge(q,on='Opportunity_ID',validate='one_to_one').merge(seg,on='Customer_ID',validate='many_to_one')
    require(len(b)==len(o)>0 and not b.isna().any().any(),'Incomplete targeting inputs')
    require(b.Is_Available.isin([True,False]).all(),'Invalid availability')
    available=b.Is_Available.to_numpy(bool); fare=b.Quoted_Fare.to_numpy(float)
    ref=np.maximum(p('Grab_Minimum_Fare'),b.Base_Fare+b.Distance_Charge+b.Duration_Charge)
    require(np.isfinite(fare).all() and (fare>0).all() and (ref>0).all(),'Invalid fares')
    idx=fare/ref.to_numpy(); segment=b.Behavioural_Segment
    masks={'PS01':np.zeros(len(b),bool),'PS02':available,'PS03':available & segment.eq('Price_Responsive').to_numpy(),'PS04':available & segment.isin(['Price_Responsive','Mixed_Behaviour']).to_numpy(),'PS05':available & segment.isin(['Price_Responsive','Mixed_Behaviour','Low_Conversion']).to_numpy() & (idx>=threshold)}
    names=dict(zip(masks,['Control','Blanket promotion','Price targeting','Expanded targeting','Contextual targeting']))
    d=data('tblCustomerDecisions'); c=data('tblCustomers')[['Customer_ID','Promotion_Responsiveness']]
    costcols=['Grab_Adjusted_Cost','Competitor_Adjusted_Cost','Informal_Adjusted_Cost','Outside_Adjusted_Cost']
    b=b.merge(d[['Opportunity_ID','Customer_ID','Selected_Alternative','Grab_Conversion','Price_Weight']+costcols],on=['Opportunity_ID','Customer_ID'],validate='one_to_one').merge(c,on='Customer_ID',validate='many_to_one')
    require(len(b)==len(o) and b.Opportunity_ID.tolist()==o.Opportunity_ID.tolist(),'Decision join mismatch')
    costs=b[costcols].to_numpy(float); costs=np.where(np.isnan(costs),np.inf,costs)
    require(np.isfinite(costs).any(axis=1).all(),'No eligible alternative')
    baseline=b.Selected_Alternative.to_numpy(); base=baseline=='Grab'
    require(np.array_equal(ALTS[costs.argmin(axis=1)],baseline),'Baseline choice reconstruction failed')
    require(np.array_equal(base,b.Grab_Conversion.to_numpy(bool)),'Baseline conversion mismatch')
    require(np.array_equal(np.isfinite(costs[:,0]),available),'Grab eligibility mismatch')
    response=b.Promotion_Responsiveness.to_numpy(float); weight=b.Price_Weight.to_numpy(float)
    require(np.isfinite(response).all() and ((response>=0)&(response<=1)).all() and np.isfinite(weight).all() and (weight>0).all(),'Invalid response inputs')
    multiplier=mn+(mx-mn)*response
    stamp=datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    csv=ROOT/f'Promotion_Experiment_{stamp}.csv'; csvtmp=csv.with_suffix('.tmp')
    summaries=[]; control_detail=None; n=len(b)
    for strategy,mask in masks.items():
        for discount in ([0] if strategy=='PS01' else discounts):
            sid=f'{strategy}_D{discount:g}'; offered=mask.copy()
            # Round down the cap to cents so it is never exceeded.
            effective=np.where(offered,np.minimum(round(discount,2),np.floor(fare*cap*100+1e-9)/100),0)
            adjusted=costs.copy(); adjusted[:,0]-=weight*effective*multiplier
            promoted=ALTS[adjusted.argmin(axis=1)]; converted=promoted=='Grab'
            incremental=converted & ~base; redeemed=offered & converted & (effective>0); cannibal=redeemed & base
            gb0=np.where(base,fare,0); gb1=np.where(converted,fare,0); ig=gb1-gb0; ic=ig*(revenue-variable)
            spend=np.where(redeemed,effective*funding,0); campaign=offered.astype(float)*delivery; net=ic-spend-campaign
            require(not (base & ~converted).any(),sid+': lost baseline booking')
            require(np.array_equal(promoted[~offered],baseline[~offered]),sid+': untreated choices changed')
            require(not (offered & ~available).any() and (effective<=fare*cap+1e-9).all(),sid+': eligibility or cap')
            require(np.array_equal(redeemed,cannibal | incremental) and not (cannibal & incremental).any(),sid+': redemption reconciliation')
            detail=pd.DataFrame(dict(zip(DC,[sid,strategy,discount,b.Opportunity_ID,b.Customer_ID,segment,available,idx,offered,effective,baseline,promoted,base,converted,incremental,cannibal,redeemed,fare,np.where(converted,fare-np.where(redeemed,effective,0),np.nan),gb0,gb1,ig,ic,spend,campaign,net])))
            detail.to_csv(csvtmp,mode='w' if not summaries else 'a',header=not summaries,index=False,float_format='%.15g')
            if strategy=='PS01': control_detail=detail.copy()
            ni=int(incremental.sum()); nr=int(redeemed.sum()); nc=int(cannibal.sum()); total=float(spend.sum()+campaign.sum()); profit=float(net.sum()); roi=profit/total if total else np.nan
            captures=[int((incremental & (baseline==alt)).sum()) for alt in ALTS[1:]]
            require(sum(captures)==ni and int(converted.sum())==int(base.sum())+ni,sid+': incremental reconciliation')
            require(np.isclose(profit,ic.sum()-total),sid+': financial reconciliation')
            summaries.append([sid,strategy,names[strategy],discount,n,int(available.sum()),int(offered.sum()),b.loc[offered,'Customer_ID'].nunique(),int(base.sum()),int(converted.sum()),ni,converted.mean(),100*ni/n,nr,nc,nc/nr if nr else np.nan,*captures,gb0.sum(),gb1.sum(),ig.sum(),ic.sum(),spend.sum(),campaign.sum(),total,profit,roi,total/ni if ni else np.nan,total<=budget+1e-9,bool(total>0 and roi>=minroi),0,False])
            print(f'{sid}: PASS | incremental={ni:,} | cost={total:,.2f} | net={profit:,.2f}')
    result=pd.DataFrame(summaries,columns=RC)
    result['Profit_Rank']=result.Net_Incremental_Contribution.rank(method='min',ascending=False).astype(int)
    feasible=result[(result.Strategy_ID=='PS01') | (result.Within_Budget & result.Meets_ROI_Threshold & (result.Net_Incremental_Contribution>0))]
    winner=feasible.sort_values(['Net_Incremental_Contribution','Total_Campaign_Cost','Scenario_ID'],ascending=[False,True,True]).index[0]
    result.loc[winner,'Recommended_Scenario']=True
    require(len(result)==21 and result.Scenario_ID.is_unique,'Scenario count mismatch')
    require(result.iloc[0].Net_Incremental_Contribution==0 and result.iloc[0].Incremental_Bookings==0,'Control failed')
    # Verify CSV in bounded chunks against the financial summary.
    counts={}; totals={}
    for chunk in pd.read_csv(csvtmp,chunksize=20000):
        require(list(chunk.columns)==DC,'CSV schema mismatch')
        for sid,g in chunk.groupby('Scenario_ID'):
            counts[sid]=counts.get(sid,0)+len(g)
            vals=g[['Incremental_Booking','Promotion_Redeemed','Net_Incremental_Contribution','Promotion_Expenditure','Campaign_Delivery_Cost']].sum().to_numpy(float)
            totals[sid]=totals.get(sid,np.zeros(5))+vals
    for r in result.itertuples():
        require(counts.get(r.Scenario_ID)==n,'CSV row count mismatch')
        np.testing.assert_allclose(totals[r.Scenario_ID],[r.Incremental_Bookings,r.Promotions_Redeemed,r.Net_Incremental_Contribution,r.Promotion_Expenditure,r.Campaign_Delivery_Cost],rtol=1e-10,atol=1e-8)
    print('All 21 scenarios and CSV reconciliation: PASS')
    print(result[['Scenario_ID','Offers_Issued','Incremental_Bookings','Total_Campaign_Cost','Net_Incremental_Contribution','Promotion_ROI','Within_Budget','Recommended_Scenario']].round(4).to_string(index=False))
    require(digest(PATH)==original,'Workbook changed during calculation')
    backupdir=ROOT/'Backups'; backupdir.mkdir(exist_ok=True)
    backup=backupdir/f'{PATH.stem}_{stamp}.xlsx'; shutil.copy2(PATH,backup)
    temp=ROOT/f'{PATH.stem}_{stamp}_temp.xlsx'
    wb=load_workbook(PATH)
    try:
        before=formulas(wb)
        for sheet,table,frame in [(DETAIL,'tblPromotionExperiment',control_detail),(ROI,'tblPromotionROI',result)]:
            ws=wb[sheet]
            require([ws.cell(1,i).value for i in range(1,len(frame.columns)+1)]==list(frame.columns),'Output header mismatch: '+sheet)
            for t in list(ws.tables): del ws.tables[t]
            ws.delete_rows(1,ws.max_row)
            ws.append(list(frame.columns))
            for row in frame.astype(object).where(frame.notna(),None).itertuples(index=False,name=None): ws.append(row)
            tab=Table(displayName=table,ref=f'A1:{get_column_letter(len(frame.columns))}{len(frame)+1}')
            tab.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True); ws.add_table(tab)
            ws.freeze_panes='C2'; ws.sheet_view.topLeftCell='A1'
            for i,col in enumerate(frame.columns,1):
                ws.column_dimensions[get_column_letter(i)].width=max(18,len(col)+3)
                ws.cell(1,i).alignment=Alignment(horizontal='center')
                fmt='0.00%' if col in ['Conversion_Rate','Cannibalisation_Rate','Promotion_ROI'] else '0.00' if col in ['Conversion_Uplift_PP','Relative_Fare_Index'] or any(x in col for x in ['Fare','Value','Contribution','Cost','Expenditure','Discount']) else None
                if fmt:
                    for cells in ws.iter_cols(min_col=i,max_col=i,min_row=2):
                        for cell in cells: cell.number_format=fmt
            ws.row_dimensions[1].height=25
        ws=wb[DETAIL]; ws['AB1']='Full scenario detail CSV'; ws['AB2']=csv.name; ws['AB3']='Excel table contains control scenario only; CSV contains all 21 scenarios.'
        wb.save(temp)
    finally: wb.close(); del wb; gc.collect()
    wb=load_workbook(temp,data_only=True)
    try:
        for s,t in UPSTREAM:
            ref,frame=read(wb,s,t); require(ref==snapshots[t][0],t+' range changed'); equal(frame,snapshots[t][1]); print(t+' preservation: PASS')
        for s,t,frame in [(DETAIL,'tblPromotionExperiment',control_detail),(ROI,'tblPromotionROI',result)]:
            ref,actual=read(wb,s,t); require(ref==f'A1:{get_column_letter(len(frame.columns))}{len(frame)+1}',t+' range mismatch'); equal(actual,frame); print(t+' verification: PASS')
    finally: wb.close(); del wb; gc.collect()
    wb=load_workbook(temp)
    try: require(formulas(wb)==before,'Upstream formulas changed'); print(f'Upstream formula preservation ({len(before)}): PASS')
    finally: wb.close(); del wb; gc.collect()
    require(digest(PATH)==original and digest(backup)==original,'Original or backup changed')
    csvtmp.replace(csv)
    temp.replace(PATH)
    print('Original workbook replacement: PASS')
    print('Full detail:',csv.name,'|',sum(counts.values()),'records')
    print('Excel detail: control only,',n,'records; ROI: 21 scenarios')
    print('Recommended:',result.loc[winner,'Scenario_ID'])
    print('Backup retained:',backup.name)

if __name__=='__main__': main()
