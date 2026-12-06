"""Baseline-only behavioural segmentation. Run with Excel closed."""
from pathlib import Path
from datetime import datetime
import hashlib
import shutil
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
PATH = ROOT / 'Competitive_Customer_Engagement_Model_v1.xlsx'
SHEET = '10_Behavioural_Segmentation'
TABLE = 'tblBehaviouralSegmentation'
UPSTREAM = [
    ('01_Assumptions','tblAssumptions'), ('02_Customers','tblCustomers'),
    ('03_Ride_Opportunities','tblRideOpportunities'), ('04_Locations','tblLocations'),
    ('04_Locations','tblZones'), ('04_Locations','tblLocationWeights'),
    ('05_Customer_Travel_Profiles','tblCustomerTravelProfiles'),
    ('06_Journey_Purpose_Rules','tblJourneyPurposes'),
    ('06_Journey_Purpose_Rules','tblPurposeWeights'),
    ('06_Journey_Purpose_Rules','tblUrgencyWeights'),
    ('06_Journey_Purpose_Rules','tblPurposeTimeWeights'),
    ('07_Marketplace_Conditions','tblMarketplaceConditions'),
    ('08_Platform_Quotations','tblPlatformQuotations'),
    ('09_Customer_Decisions','tblCustomerDecisions')]
COLUMNS = '''Customer_ID Baseline_Quote_Count Available_Quote_Count Grab_Booking_Count Overall_Conversion_Rate Available_Conversion_Rate Recency_Days Gross_Booking_Value Average_Booked_Fare Average_Quoted_Fare Average_Quoted_ETA Low_Fare_Quote_Count Low_Fare_Conversion High_Fare_Quote_Count High_Fare_Conversion Price_Response_Gap Short_ETA_Quote_Count Short_ETA_Conversion Long_ETA_Quote_Count Long_ETA_Conversion Time_Response_Gap Price_Response_Signal Time_Response_Signal Behavioural_Segment Classification_Reason'''.split()
SEGMENTS = ['High_Conversion','Price_Responsive','Time_Responsive','Mixed_Behaviour','Low_Conversion','Insufficient_Evidence']


def require(ok, message):
    if not ok:
        raise ValueError(message)


def digest(path):
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024*1024), b''):
            h.update(chunk)
    return h.hexdigest()


def read_table(wb, sheet, table):
    ws = wb[sheet]
    ref = ws.tables[table].ref
    rows = iter(ws[ref])
    headers = [c.value for c in next(rows)]
    return ref, pd.DataFrame(([c.value for c in row] for row in rows), columns=headers)


def formulas(wb):
    result = {}
    for ws in wb.worksheets:
        if ws.title == SHEET:
            continue
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == 'f':
                    v = c.value
                    result[ws.title,c.coordinate] = ('StandardFormula',v) if isinstance(v,str) else (type(v).__name__,dict(vars(v)))
    return result


def classify(n, rate, price, time, minimum, high, low):
    if n < minimum:
        return SEGMENTS[5], 'Available quote count below minimum'
    if rate >= high:
        return SEGMENTS[0], 'High available quote conversion'
    if price and time:
        return SEGMENTS[3], 'Both response signals present'
    if price:
        return SEGMENTS[1], 'Price response signal only'
    if time:
        return SEGMENTS[2], 'Time response signal only'
    if rate <= low:
        return SEGMENTS[4], 'Low conversion without established response signal'
    return SEGMENTS[3], 'Intermediate conversion without established response signal'


def main():
    require(PATH.is_file(),'Workbook not found')
    original_hash = digest(PATH)
    print('Reading upstream tables...')
    wb = load_workbook(PATH,data_only=True)
    try:
        snapshots = {key:read_table(wb,*key) for key in UPSTREAM}
    finally:
        wb.close()
    def data(name):
        return next(v[1] for k,v in snapshots.items() if k[1]==name)
    a = data('tblAssumptions')
    require(a.Parameter.is_unique and a.Parameter_ID.is_unique,'Duplicate assumptions')
    params = dict(zip(a.Parameter,a.Value))
    def p(name, lo=0, hi=np.inf):
        v = float(params[name])
        require(np.isfinite(v) and lo<=v<=hi,f'Invalid parameter: {name}')
        return v
    def integer(name):
        v=p(name,1)
        require(v.is_integer(),f'Expected integer: {name}')
        return int(v)
    minimum=integer('Minimum_Available_Quotes')
    condition=integer('Minimum_Condition_Observations')
    high=p('High_Conversion_Threshold',0,1)
    low=p('Low_Conversion_Threshold',0,1)
    fare_low=p('Low_Fare_Index_Threshold')
    fare_high=p('High_Fare_Index_Threshold')
    eta_short=p('Short_ETA_Threshold')
    eta_long=p('Long_ETA_Threshold')
    gap=p('Minimum_Response_Gap',0,1)
    require(low<high and 0<fare_low<fare_high and 0<eta_short<eta_long,'Overlapping thresholds')
    baseline_days=integer('Baseline_Days')
    start=pd.Timestamp(params['Simulation_Start_Date']).normalize()
    end=start+pd.Timedelta(days=baseline_days-1)
    customers=data('tblCustomers')
    # Explicit allowlists: no hidden customer traits, competitor outcomes or future activity.
    ids=customers[['Customer_ID']].copy()
    rides=data('tblRideOpportunities')[['Opportunity_ID','Customer_ID','Journey_Date','Simulation_Day','Experiment_Phase']].copy()
    q=data('tblPlatformQuotations')
    grab=q.loc[q.Platform.eq('Grab'),['Opportunity_ID','Base_Fare','Distance_Charge','Duration_Charge','Quoted_Fare','Is_Available','Pickup_ETA_Minutes']].copy()
    decisions=data('tblCustomerDecisions')[['Opportunity_ID','Customer_ID','Grab_Conversion']].copy()
    for frame,key in [(ids,'Customer_ID'),(rides,'Opportunity_ID'),(grab,'Opportunity_ID'),(decisions,'Opportunity_ID')]:
        require(len(frame)>0 and frame[key].notna().all() and frame[key].is_unique,f'Invalid key: {key}')
    require(set(rides.Customer_ID)<=set(ids.Customer_ID),'Unknown customer')
    require(set(grab.Opportunity_ID)==set(rides.Opportunity_ID)==set(decisions.Opportunity_ID),'Opportunity coverage mismatch')
    rides.Journey_Date=pd.to_datetime(rides.Journey_Date).dt.normalize()
    mask=rides.Journey_Date.between(start,end)
    require(mask.eq(rides.Experiment_Phase.eq('Baseline')).all(),'Baseline date/phase mismatch')
    require(mask.eq(rides.Simulation_Day.between(1,baseline_days)).all(),'Baseline day mismatch')
    b=rides.loc[mask].merge(grab,on='Opportunity_ID',validate='one_to_one').merge(decisions,on=['Opportunity_ID','Customer_ID'],validate='one_to_one')
    require(len(b)==mask.sum(),'Baseline integration mismatch')
    for col in ['Is_Available','Grab_Conversion']:
        require(b[col].map(lambda x:isinstance(x,(bool,np.bool_))).all(),f'Invalid Boolean: {col}')
    require((~b.Grab_Conversion | b.Is_Available).all(),'Conversion without availability')
    require(b.Pickup_ETA_Minutes.notna().eq(b.Is_Available).all(),'Invalid ETA completeness')
    for col in ['Base_Fare','Distance_Charge','Duration_Charge','Quoted_Fare']:
        require(np.isfinite(b[col].astype(float)).all() and b[col].ge(0).all(),f'Invalid {col}')
    require(b.Quoted_Fare.gt(0).all() and b.loc[b.Is_Available,'Pickup_ETA_Minutes'].gt(0).all(),'Invalid fare or ETA')
    reference=np.maximum(p('Grab_Minimum_Fare'),b.Base_Fare+b.Distance_Charge+b.Duration_Charge)
    require((reference>0).all(),'Invalid reference fare')
    b['Fare_Index']=b.Quoted_Fare/reference
    print(f'Baseline: {start.date()} to {end.date()}')
    print(f'Baseline quotes: {len(b):,}; available: {b.Is_Available.sum():,}; Grab bookings: {b.Grab_Conversion.sum():,}')
    groups={key:g for key,g in b.groupby('Customer_ID')}
    empty=b.iloc[:0]
    records=[]
    def rate(n,d):
        return n/d if d else np.nan
    def compare(left,right):
        return left.Grab_Conversion.mean()-right.Grab_Conversion.mean() if len(left)>=condition and len(right)>=condition else np.nan
    for cid in sorted(ids.Customer_ID):
        g=groups.get(cid,empty)
        av=g.loc[g.Is_Available]
        booked=g.loc[g.Grab_Conversion]
        lf=av.loc[av.Fare_Index.le(fare_low)]
        hf=av.loc[av.Fare_Index.ge(fare_high)]
        se=av.loc[av.Pickup_ETA_Minutes.le(eta_short)]
        le=av.loc[av.Pickup_ETA_Minutes.ge(eta_long)]
        pg,tg=compare(lf,hf),compare(se,le)
        ps,ts=bool(pd.notna(pg) and pg>=gap),bool(pd.notna(tg) and tg>=gap)
        conversion=rate(len(booked),len(av))
        segment,reason=classify(len(av),conversion,ps,ts,minimum,high,low)
        records.append([cid,len(g),len(av),len(booked),rate(len(booked),len(g)),conversion,
            (end-booked.Journey_Date.max()).days if len(booked) else np.nan,
            booked.Quoted_Fare.sum(),booked.Quoted_Fare.mean(),av.Quoted_Fare.mean(),av.Pickup_ETA_Minutes.mean(),
            len(lf),lf.Grab_Conversion.mean(),len(hf),hf.Grab_Conversion.mean(),pg,
            len(se),se.Grab_Conversion.mean(),len(le),le.Grab_Conversion.mean(),tg,ps,ts,segment,reason])
    out=pd.DataFrame(records,columns=COLUMNS)
    tests=[]
    def test(ok,name):
        require(ok,name)
        tests.append(name)
        print(f'{len(tests):02d} - {name}: PASS')
    test(out.columns.tolist()==COLUMNS and len(out)==len(ids) and out.Customer_ID.is_unique and set(out.Customer_ID)==set(ids.Customer_ID),'Schema and customer coverage')
    test(out.Baseline_Quote_Count.sum()==len(b),'Baseline quote reconciliation')
    test(out.Available_Quote_Count.sum()==b.Is_Available.sum(),'Available quote reconciliation')
    test(out.Grab_Booking_Count.sum()==b.Grab_Conversion.sum(),'Booking reconciliation')
    test((out.Grab_Booking_Count<=out.Available_Quote_Count).all() and (out.Available_Quote_Count<=out.Baseline_Quote_Count).all(),'Count ordering')
    test(np.isclose(out.Gross_Booking_Value.sum(),b.loc[b.Grab_Conversion,'Quoted_Fare'].sum()),'Gross booking value reconciliation')
    for count,col in [('Baseline_Quote_Count','Overall_Conversion_Rate'),('Available_Quote_Count','Available_Conversion_Rate')]:
        expected=out.Grab_Booking_Count/out[count].replace(0,np.nan)
        test(np.allclose(out[col],expected,equal_nan=True),col+' reconciliation')
    test(out.Recency_Days.notna().eq(out.Grab_Booking_Count.gt(0)).all() and out.Recency_Days.dropna().between(0,baseline_days-1).all(),'Recency completeness and bounds')
    test(out.Average_Booked_Fare.notna().eq(out.Grab_Booking_Count.gt(0)).all() and out.Average_Quoted_Fare.notna().eq(out.Available_Quote_Count.gt(0)).all() and out.Average_Quoted_ETA.notna().eq(out.Available_Quote_Count.gt(0)).all(),'Conditional average completeness')
    for l,h,response,signal in [('Low_Fare','High_Fare','Price_Response_Gap','Price_Response_Signal'),('Short_ETA','Long_ETA','Time_Response_Gap','Time_Response_Signal')]:
        lc,hc=out[l+'_Quote_Count'],out[h+'_Quote_Count']
        lr,hr=out[l+'_Conversion'],out[h+'_Conversion']
        sufficient=lc.ge(condition)&hc.ge(condition)
        test((lc+hc<=out.Available_Quote_Count).all() and lr.notna().eq(lc.gt(0)).all() and hr.notna().eq(hc.gt(0)).all() and lr.dropna().between(0,1).all() and hr.dropna().between(0,1).all(),response+' condition integrity')
        test(np.allclose(out[response],(lr-hr).where(sufficient),equal_nan=True) and out[signal].eq(out[response].ge(gap)).all(),response+' and signal reconciliation')
    test(out.Behavioural_Segment.isin(SEGMENTS).all() and out.Classification_Reason.notna().all(),'Classification completeness')
    test(out.Behavioural_Segment.eq(SEGMENTS[5]).eq(out.Available_Quote_Count.lt(minimum)).all(),'Insufficient evidence rule')
    # Independent branch fixtures, including boundary values and precedence.
    fixtures=[(minimum-1,1,True,True,5),(minimum,high,True,True,0),(minimum,low,True,True,3),(minimum,low,True,False,1),(minimum,low,False,True,2),(minimum,low,False,False,4),(minimum,(low+high)/2,False,False,3)]
    test(all(classify(n,r,ps,ts,minimum,high,low)[0]==SEGMENTS[k] for n,r,ps,ts,k in fixtures),'Classification branch fixtures')
    test(all(classify(r.Available_Quote_Count,r.Available_Conversion_Rate,r.Price_Response_Signal,r.Time_Response_Signal,minimum,high,low)==(r.Behavioural_Segment,r.Classification_Reason) for r in out.itertuples()),'Classification rule reconciliation')
    print(f'Segmentation validation: {len(tests)}/{len(tests)} PASS')
    print('\nBehavioural segment summary:')
    summary=out.groupby('Behavioural_Segment').agg(Customers=('Customer_ID','size'),Quotes=('Baseline_Quote_Count','sum'),Available=('Available_Quote_Count','sum'),Bookings=('Grab_Booking_Count','sum'),Gross_Booking_Value=('Gross_Booking_Value','sum')).reindex(SEGMENTS,fill_value=0)
    summary['Customer_Share_Pct']=100*summary.Customers/len(out)
    summary['Available_Conversion_Pct']=100*summary.Bookings/summary.Available.replace(0,np.nan)
    print(summary.round(2).to_string())
    print('\nEvidence coverage:')
    for response in ['Price','Time']:
        print(f'{response}: measurable gaps={out[response+"_Response_Gap"].notna().sum():,}; positive signals={out[response+"_Response_Signal"].sum():,}')
    print(f'No baseline quotes: {out.Baseline_Quote_Count.eq(0).sum():,}')
    print(f'No baseline bookings: {out.Grab_Booking_Count.eq(0).sum():,}')
    # Ground truth is joined only AFTER the output classifications are final.
    truth=out.merge(customers[['Customer_ID','Customer_Segment','Price_Sensitivity','Time_Sensitivity','Brand_Preference','Promotion_Responsiveness']],on='Customer_ID',validate='one_to_one')
    print('\nGround-truth comparison (diagnostic only):')
    print(pd.crosstab(truth.Behavioural_Segment,truth.Customer_Segment).reindex(SEGMENTS,fill_value=0).to_string())
    print('\nMean hidden traits by behavioural segment:')
    print(truth.groupby('Behavioural_Segment')[['Price_Sensitivity','Time_Sensitivity','Brand_Preference','Promotion_Responsiveness']].mean().reindex(SEGMENTS).round(3).to_string())
    for response in ['Price','Time']:
        measured=truth.loc[truth[response+'_Response_Gap'].notna()]
        print(f'\n{response} sensitivity among customers with measurable gaps:')
        print(measured.groupby(response+'_Response_Signal')[response+'_Sensitivity'].agg(['count','mean']).round(3).to_string())
    print('\nPreparing export...')
    require(digest(PATH)==original_hash,'Source workbook changed during generation')
    stamp=datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    backup_dir=ROOT/'Backups'
    backup_dir.mkdir(exist_ok=True)
    backup=backup_dir/f'{PATH.stem}_{stamp}.xlsx'
    temp=ROOT/f'{PATH.stem}_{stamp}_temp.xlsx'
    shutil.copy2(PATH,backup)
    require(digest(backup)==original_hash,'Backup mismatch')
    print(f'Backup: {backup.name}')
    wb=load_workbook(PATH)
    try:
        before=formulas(wb)
        ws=wb[SHEET]
        require([c.value for c in ws[1]]==COLUMNS,'Output sheet headers do not match')
        require(set(ws.tables.keys())<={TABLE},'Unexpected table in output sheet')
        for name in list(ws.tables.keys()):
            del ws.tables[name]
        ws.delete_rows(1,ws.max_row)
        ws.append(COLUMNS)
        for record in out.astype(object).where(out.notna(),None).itertuples(index=False,name=None):
            ws.append(record)
        ref=f'A1:Y{len(out)+1}'
        table=Table(displayName=TABLE,ref=ref)
        table.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True,showColumnStripes=False)
        ws.add_table(table)
        ws.freeze_panes='B2'
        ws.row_dimensions[1].height=25
        for i,col in enumerate(COLUMNS,1):
            ws.column_dimensions[get_column_letter(i)].width=max(18,len(col)+3,65 if col=='Classification_Reason' else 0)
            ws.cell(1,i).alignment=Alignment(horizontal='center',vertical='center')
        for row in ws.iter_rows(min_row=2,max_row=len(out)+1):
            for i in [4,5,12,14,15,17,19,20]:
                row[i].number_format='0.00%'
            for i in [7,8,9,10]:
                row[i].number_format='0.00'
            for i in [1,2,3,6,11,13,16,18]:
                row[i].number_format='0'
        wb.save(temp)
    finally:
        wb.close()
    print('Temporary workbook saved.')
    wb=load_workbook(temp,data_only=True)
    try:
        actual_ref,actual=read_table(wb,SHEET,TABLE)
        require(actual_ref==ref and actual.columns.tolist()==COLUMNS and len(actual)==len(out),'Export structure mismatch')
        for col in COLUMNS:
            if pd.api.types.is_numeric_dtype(out[col]) and not pd.api.types.is_bool_dtype(out[col]):
                np.testing.assert_allclose(actual[col].to_numpy(dtype=float,na_value=np.nan),out[col].to_numpy(dtype=float,na_value=np.nan),rtol=1e-12,atol=1e-12,equal_nan=True)
            else:
                pd.testing.assert_series_equal(actual[col].astype(object).where(actual[col].notna(),None),out[col].astype(object).where(out[col].notna(),None),check_dtype=False,check_exact=True)
        print('Full segmentation dataset verification: PASS')
        for key,(old_ref,old_data) in snapshots.items():
            new_ref,new_data=read_table(wb,*key)
            require(old_ref==new_ref,f'Upstream range changed: {key[1]}')
            pd.testing.assert_frame_equal(old_data,new_data,check_dtype=False,check_exact=True)
            print(f'{key[1]} preservation: PASS')
    finally:
        wb.close()
    wb=load_workbook(temp,data_only=False)
    try:
        require(formulas(wb)==before,'Upstream formula expressions changed')
    finally:
        wb.close()
    print(f'Upstream formula preservation ({len(before)}): PASS')
    require(digest(PATH)==original_hash,'Original workbook changed before replacement')
    temp.replace(PATH)
    print('Original workbook replacement: PASS')
    print(f'Behavioural segmentation export completed successfully: {len(out):,} records, {len(COLUMNS)} columns, {ref}')
    print(f'Backup retained: {backup.name}')


if __name__=='__main__':
    main()
