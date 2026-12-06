"""Synthetic customer choice engine; run with Excel closed."""
from pathlib import Path
from datetime import datetime
import shutil
import hashlib
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment

ROOT = Path(__file__).resolve().parent
PATH = ROOT / 'Competitive_Customer_Engagement_Model_v1.xlsx'
SHEET = '09_Customer_Decisions'
TABLE = 'tblCustomerDecisions'
PLATFORMS = ['Grab', 'Licensed_Competitor', 'Informal_Ride']
LABELS = ['Grab', 'Competitor', 'Informal', 'Outside']
CHOICES = PLATFORMS + ['Outside_Option']
UPSTREAM = [
    ('01_Assumptions', 'tblAssumptions'),
    ('02_Customers', 'tblCustomers'),
    ('03_Ride_Opportunities', 'tblRideOpportunities'),
    ('04_Locations', 'tblLocations'),
    ('04_Locations', 'tblZones'),
    ('04_Locations', 'tblLocationWeights'),
    ('05_Customer_Travel_Profiles', 'tblCustomerTravelProfiles'),
    ('06_Journey_Purpose_Rules', 'tblJourneyPurposes'),
    ('06_Journey_Purpose_Rules', 'tblPurposeWeights'),
    ('06_Journey_Purpose_Rules', 'tblUrgencyWeights'),
    ('06_Journey_Purpose_Rules', 'tblPurposeTimeWeights'),
    ('07_Marketplace_Conditions', 'tblMarketplaceConditions'),
    ('08_Platform_Quotations', 'tblPlatformQuotations'),
]
COLUMNS = ['Opportunity_ID', 'Customer_ID', 'Grab_Eligible',
           'Competitor_Eligible', 'Informal_Eligible', 'Price_Weight',
           'Waiting_Value', 'Urgency_Multiplier'] + [
    f'{p}_{suffix}' for suffix in ['Generalised_Cost', 'Choice_Noise', 'Adjusted_Cost']
    for p in LABELS
] + ['Selected_Alternative', 'Selected_Quotation_ID', 'Selected_Fare',
     'Selected_Pickup_ETA', 'Grab_Conversion']


def require(condition, message):
    if not condition:
        raise ValueError(message)


def digest(path):
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''):
            h.update(chunk)
    return h.hexdigest()


def read_table(wb, sheet, table):
    ws = wb[sheet]
    ref = ws.tables[table].ref
    rows = list(ws[ref])
    return ref, pd.DataFrame([[c.value for c in r] for r in rows[1:]],
                             columns=[c.value for c in rows[0]])


def formulas(wb):
    result = {}
    for ws in wb.worksheets:
        if ws.title == SHEET:
            continue
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == 'f':
                    v = cell.value
                    result[ws.title, cell.coordinate] = (
                        ('StandardFormula', v) if isinstance(v, str)
                        else (type(v).__name__, dict(vars(v))))
    return result


def main():
    require(PATH.is_file(), 'Workbook not found.')
    original_hash = digest(PATH)
    print('Reading upstream tables...')
    wb = load_workbook(PATH, data_only=True)
    try:
        snapshots = {key: read_table(wb, *key) for key in UPSTREAM}
    finally:
        wb.close()
    def data(table):
        return next(v[1] for k, v in snapshots.items() if k[1] == table)
    a = data('tblAssumptions')
    require(a.Parameter.is_unique and a.Parameter_ID.is_unique, 'Duplicate assumptions.')
    params = dict(zip(a.Parameter, a.Value))
    def param(name, lo=0, hi=np.inf):
        v = float(params[name])
        require(np.isfinite(v) and lo <= v <= hi, f'Invalid parameter: {name}')
        return v
    pmin, pmax = param('Price_Weight_Min'), param('Price_Weight_Max')
    wmin, wmax = param('Waiting_Value_Min'), param('Waiting_Value_Max')
    require(0 < pmin <= pmax and 0 <= wmin <= wmax, 'Invalid weight bounds.')
    urgency = {k: param(k + '_Time_Multiplier') for k in ['Urgent','Routine','Flexible']}
    outside = {k: param(k + '_Outside_Multiplier') for k in urgency}
    require(all(v > 0 for v in [*urgency.values(), *outside.values()]), 'Nonpositive multiplier.')
    risk_max = param('Informal_Risk_Penalty_Max')
    brand_max = param('Grab_Brand_Adjustment_Max')
    scale = param('Choice_Noise_Scale')
    enabled = param('Outside_Option_Enabled', 0, 1)
    seed = param('Decision_Random_Seed')
    require(enabled in (0,1) and seed.is_integer(), 'Invalid binary flag or seed.')
    rng = np.random.default_rng(int(seed))
    customers = data('tblCustomers')
    rides = data('tblRideOpportunities')
    q = data('tblPlatformQuotations')
    for frame, key in [(customers,'Customer_ID'), (rides,'Opportunity_ID'), (q,'Quotation_ID')]:
        require(len(frame)>0 and frame[key].notna().all() and frame[key].is_unique, f'Invalid {key}')
    require(set(rides.Customer_ID) <= set(customers.Customer_ID), 'Unknown customer.')
    require(set(q.Opportunity_ID)==set(rides.Opportunity_ID), 'Quotation coverage mismatch.')
    require(set(q.Platform)==set(PLATFORMS) and not q.duplicated(['Opportunity_ID','Platform']).any(), 'Invalid quotation alternatives.')
    require(q.groupby('Opportunity_ID').size().eq(3).all(), 'Expected three quotations per opportunity.')
    require(q.Is_Available.map(lambda x: isinstance(x,(bool,np.bool_))).all(), 'Invalid availability flag.')
    require(q.Pickup_ETA_Minutes.notna().eq(q.Is_Available).all(), 'Invalid ETA null pattern.')
    require(customers.Informal_Ride_Consideration.map(lambda x: isinstance(x,(bool,np.bool_))).all(), 'Invalid informal flag.')
    d = rides.merge(customers, on='Customer_ID', validate='many_to_one').sort_values('Opportunity_ID').reset_index(drop=True)
    n = len(d)
    require(n == len(rides), 'Ride integration count mismatch.')
    for col in ['Price_Sensitivity','Time_Sensitivity','Risk_Sensitivity','Brand_Preference']:
        require(d[col].between(0,1).all(), f'Invalid {col}')
    require(d.Customer_Segment.isin(['Grab_Only','Multi_Platform','Lapsed_Grab_Rider','Non_Rider_Grab_User']).all(), 'Unknown customer segment.')
    require(d.Journey_Type.isin(urgency).all(), 'Unknown journey type.')
    def matrix(col):
        return q.pivot(index='Opportunity_ID',columns='Platform',values=col).reindex(index=d.Opportunity_ID,columns=PLATFORMS).to_numpy()
    fares = matrix('Quoted_Fare').astype(float)
    waits = matrix('Pickup_ETA_Minutes').astype(float)
    available = matrix('Is_Available').astype(bool)
    ids = matrix('Quotation_ID')
    require(np.isfinite(fares).all() and (fares>0).all(), 'Invalid fare.')
    require(np.isfinite(waits[available]).all() and (waits[available]>0).all(), 'Invalid available ETA.')
    eligible = available.copy()
    eligible[:,1] &= d.Customer_Segment.ne('Grab_Only').to_numpy()
    eligible[:,2] &= d.Informal_Ride_Consideration.to_numpy(dtype=bool)
    price = pmin + (pmax-pmin)*d.Price_Sensitivity.to_numpy(float)
    waiting = wmin + (wmax-wmin)*d.Time_Sensitivity.to_numpy(float)
    u = d.Journey_Type.map(urgency).to_numpy(float)
    reference = (param('Grab_Base_Fare') + d.Distance_KM.to_numpy(float)*param('Grab_Distance_Rate') + d.Estimated_Duration_Minutes.to_numpy(float)*param('Grab_Duration_Rate'))
    costs = np.full((n,4),np.nan)
    costs[:,:3] = price[:,None]*fares + (waiting*u)[:,None]*waits
    costs[:,0] -= brand_max*(2*d.Brand_Preference.to_numpy(float)-1)
    costs[:,2] += risk_max*d.Risk_Sensitivity.to_numpy(float)
    costs[:,:3] = np.where(eligible,costs[:,:3],np.nan)
    # If disabled, the outside option remains a mandatory fallback when no ride is eligible.
    outside_eligible = np.full(n,bool(enabled)) | ~eligible.any(axis=1)
    costs[:,3] = np.where(outside_eligible,price*reference*d.Journey_Type.map(outside).to_numpy(float),np.nan)
    noise = rng.gumbel(0,scale,size=(n,4))
    adjusted = costs-noise
    allowed = np.column_stack([eligible,outside_eligible])
    require(np.isfinite(costs[allowed]).all(), 'Invalid eligible cost.')
    winners = np.argmin(np.where(allowed,adjusted,np.inf),axis=1)
    out = pd.DataFrame({'Opportunity_ID':d.Opportunity_ID,'Customer_ID':d.Customer_ID,
                        'Price_Weight':price,'Waiting_Value':waiting,'Urgency_Multiplier':u})
    for j,p in enumerate(LABELS):
        if j<3:
            out[p+'_Eligible'] = eligible[:,j]
        out[p+'_Generalised_Cost'] = costs[:,j]
        out[p+'_Choice_Noise'] = noise[:,j]
        out[p+'_Adjusted_Cost'] = adjusted[:,j]
    out['Selected_Alternative'] = np.array(CHOICES)[winners]
    selected_ids = np.full(n,None,dtype=object)
    selected_fares = np.full(n,np.nan)
    selected_waits = np.full(n,np.nan)
    booked = winners<3
    r = np.flatnonzero(booked)
    selected_ids[r] = ids[r,winners[r]]
    selected_fares[r] = fares[r,winners[r]]
    selected_waits[r] = waits[r,winners[r]]
    out['Selected_Quotation_ID'] = selected_ids
    out['Selected_Fare'] = selected_fares
    out['Selected_Pickup_ETA'] = pd.Series(selected_waits,dtype='Int64')
    out['Grab_Conversion'] = winners==0
    out = out[COLUMNS]
    tests = [
        (len(out)==n and out.Opportunity_ID.is_unique,'One decision per opportunity'),
        (out.columns.tolist()==COLUMNS,'Output schema'),
        (allowed[np.arange(n),winners].all(),'Selected alternatives eligible'),
        (np.allclose(adjusted[allowed],(costs-noise)[allowed]),'Adjusted cost reconciliation'),
        (np.array_equal(np.isnan(costs),~allowed),'Conditional cost blanks'),
        (np.isfinite(noise).all(),'Finite reusable random utilities'),
        (np.array_equal(winners,np.argmin(np.where(allowed,adjusted,np.inf),axis=1)),'Minimum adjusted cost selection'),
        (not eligible[d.Customer_Segment.eq('Grab_Only').to_numpy(),1].any(),'Grab-only eligibility'),
        (not eligible[~d.Informal_Ride_Consideration.to_numpy(bool),2].any(),'Informal eligibility'),
        ((winners[~eligible.any(axis=1)]==3).all(),'Outside fallback'),
        (out.Selected_Quotation_ID.notna().eq(booked).all(),'Selected quotation completeness'),
        (out.Selected_Fare.notna().eq(booked).all(),'Selected fare completeness'),
        (out.Selected_Pickup_ETA.notna().eq(booked).all(),'Selected ETA completeness'),
        (out.Grab_Conversion.eq(out.Selected_Alternative.eq('Grab')).all(),'Grab conversion reconciliation'),
    ]
    selected = out.loc[booked,['Opportunity_ID','Selected_Alternative','Selected_Quotation_ID','Selected_Fare','Selected_Pickup_ETA']].merge(q,left_on='Selected_Quotation_ID',right_on='Quotation_ID',validate='one_to_one')
    tests.append((len(selected)==booked.sum() and selected.Opportunity_ID_x.eq(selected.Opportunity_ID_y).all() and selected.Selected_Alternative.eq(selected.Platform).all() and selected.Is_Available.all() and np.allclose(selected.Selected_Fare,selected.Quoted_Fare) and np.allclose(selected.Selected_Pickup_ETA.astype(float),selected.Pickup_ETA_Minutes.astype(float)), 'Selected quotation reconciliation'))
    for i,(ok,name) in enumerate(tests,1):
        require(ok,name)
        print(f'{i:02d} - {name}: PASS')
    print(f'Decision validation: {len(tests)}/{len(tests)} PASS')
    print('\nChoice counts and opportunity shares:')
    counts = out.Selected_Alternative.value_counts().reindex(CHOICES,fill_value=0)
    print(pd.DataFrame({'Count':counts,'Share_Pct':100*counts/n}).round(2).to_string())
    print(f'Grab share of selected rides: {100*(winners==0).sum()/max(1,booked.sum()):.2f}%')
    for col in ['Customer_Segment','Journey_Type','Experiment_Phase']:
        print(f'\nChoice counts by {col}:')
        print(pd.crosstab(d[col],out.Selected_Alternative).reindex(columns=CHOICES,fill_value=0).to_string())
        print('Within-group opportunity shares (%):')
        print((100*pd.crosstab(d[col],out.Selected_Alternative,normalize='index')).reindex(columns=CHOICES,fill_value=0).round(2).to_string())
    print('\nSelected ride fare and ETA:')
    print(out.groupby('Selected_Alternative')[['Selected_Fare','Selected_Pickup_ETA']].mean().round(2).to_string())
    print(f'No eligible ride: {(~eligible.any(axis=1)).sum():,}')
    print(f'Outside chosen despite eligible ride: {((winners==3)&eligible.any(axis=1)).sum():,}')
    print('\nPreparing export...')
    require(digest(PATH)==original_hash,'Source workbook changed during generation.')
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    backup_dir = ROOT/'Backups'
    backup_dir.mkdir(exist_ok=True)
    backup = backup_dir/f'{PATH.stem}_{stamp}.xlsx'
    temp = ROOT/f'{PATH.stem}_{stamp}_temp.xlsx'
    shutil.copy2(PATH,backup)
    require(digest(backup)==original_hash,'Backup mismatch.')
    print(f'Backup: {backup.name}')
    wb = load_workbook(PATH)
    try:
        before = formulas(wb)
        ws = wb[SHEET]
        require(list(c.value for c in ws[1])==COLUMNS,'Output sheet headers do not match.')
        require(set(ws.tables.keys()) <= {TABLE},'Unexpected table in output sheet.')
        for name in list(ws.tables.keys()):
            del ws.tables[name]
        ws.delete_rows(1,ws.max_row)
        ws.append(COLUMNS)
        for record in out.astype(object).where(out.notna(),None).itertuples(index=False,name=None):
            ws.append(record)
        ref = f'A1:Y{n+1}'
        table = Table(displayName=TABLE,ref=ref)
        table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2',showRowStripes=True,showColumnStripes=False)
        ws.add_table(table)
        ws.freeze_panes='C2'
        ws.row_dimensions[1].height=25
        for i,name in enumerate(COLUMNS,1):
            ws.column_dimensions[get_column_letter(i)].width=max(18,len(name)+3)
            ws.cell(1,i).alignment=Alignment(horizontal='center',vertical='center')
        for row in ws.iter_rows(min_row=2,max_row=n+1):
            for i in range(5,20):
                row[i].number_format='0.0000'
            row[22].number_format='0.00'
            row[23].number_format='0'
        wb.save(temp)
    finally:
        wb.close()
    print('Temporary workbook saved.')
    wb = load_workbook(temp,data_only=True)
    try:
        actual_ref, actual = read_table(wb,SHEET,TABLE)
        require(actual_ref==ref and actual.columns.tolist()==COLUMNS and len(actual)==n,'Export structure mismatch.')
        for col in COLUMNS:
            if pd.api.types.is_numeric_dtype(out[col]) and not pd.api.types.is_bool_dtype(out[col]):
                np.testing.assert_allclose(actual[col].to_numpy(dtype=float,na_value=np.nan),out[col].to_numpy(dtype=float,na_value=np.nan),rtol=1e-12,atol=1e-12,equal_nan=True)
            else:
                pd.testing.assert_series_equal(actual[col].astype(object).where(actual[col].notna(),None),out[col].astype(object).where(out[col].notna(),None),check_dtype=False,check_exact=True)
        print('Full decision dataset verification: PASS')
        for key,(old_ref,old_data) in snapshots.items():
            new_ref,new_data = read_table(wb,*key)
            require(old_ref==new_ref,f'Upstream range changed: {key[1]}')
            pd.testing.assert_frame_equal(old_data,new_data,check_dtype=False,check_exact=True)
            print(f'{key[1]} preservation: PASS')
    finally:
        wb.close()
    wb = load_workbook(temp,data_only=False)
    try:
        require(formulas(wb)==before,'Upstream formula expressions changed.')
    finally:
        wb.close()
    print(f'Upstream formula preservation ({len(before)}): PASS')
    require(digest(PATH)==original_hash,'Original workbook changed before replacement.')
    temp.replace(PATH)
    print('Original workbook replacement: PASS')
    print(f'Customer decision export completed successfully: {n:,} records, {len(COLUMNS)} columns, {ref}')
    print(f'Backup retained: {backup.name}')

if __name__ == '__main__':
    main()
