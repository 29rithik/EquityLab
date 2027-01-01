"""EquityLab | DCF research workstation. Run this file with Python 3.9+.
Use --test for model checks, --html for the portable edition and --help for server options.
Configure SEC_USER_AGENT with an identifying application name and contact email for EDGAR.
The browser writes its own Excel workbook. The optional legacy Excel API uses XlsxWriter.
"""
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from dataclasses import dataclass, asdict, replace
from math import isfinite
import json, sys, os, time, re, urllib.request, urllib.parse, urllib.error, threading, io, datetime
@dataclass
class Inputs:
    revenue:float=416161
    revenue_growth:float=.065
    operating_margin:float=.30
    tax_rate:float=.21
    da_pct:float=.03
    capex_pct:float=.04
    nwc_pct:float=.02
    wacc:float=.09
    terminal_growth:float=.025
    cash:float=60000
    debt:float=100000
    other_claims:float=0
    diluted_shares:float=15000
    years:int=5

def parse(data):
    base=asdict(Inputs())
    if not isinstance(data,dict) or set(data)-set(base): raise ValueError('Unknown assumption fields')
    for k in base:
        try: base[k]=float(data.get(k,base[k]))
        except (TypeError,ValueError): raise ValueError(f'{k} must be numeric')
        if not isfinite(base[k]): raise ValueError(f'{k} must be finite')
    if not base['years'].is_integer() or not 1<=base['years']<=20: raise ValueError('Forecast years must be 1–20')
    base['years']=int(base['years']); a=Inputs(**base)
    if a.revenue<=0 or a.diluted_shares<=0 or a.revenue_growth<=-1: raise ValueError('Invalid revenue, growth, or shares')
    if a.terminal_growth<=-1: raise ValueError('Terminal growth must exceed -100%')
    if not 0<a.wacc<=1 or a.wacc<=a.terminal_growth: raise ValueError('WACC must be positive and greater than terminal growth')
    for k in ['operating_margin','tax_rate','da_pct','capex_pct','nwc_pct']:
        if not 0<=getattr(a,k)<=1: raise ValueError(f'{k} must be between 0 and 100%')
    if min(a.cash,a.debt,a.other_claims)<0: raise ValueError('Cash, debt, claims cannot be negative')
    return a

def dcf(a):
    previous=a.revenue; rows=[]; pv=0
    for year in range(1,a.years+1):
        revenue=previous*(1+a.revenue_growth); ebit=revenue*a.operating_margin
        nopat=ebit*(1-a.tax_rate); da=revenue*a.da_pct; capex=revenue*a.capex_pct
        delta_nwc=(revenue-previous)*a.nwc_pct; fcff=nopat+da-capex-delta_nwc
        pv_fcff=fcff/(1+a.wacc)**year; pv+=pv_fcff
        rows.append(dict(year=year,revenue=revenue,ebit=ebit,nopat=nopat,da=da,capex=capex,delta_nwc=delta_nwc,fcff=fcff,pv_fcff=pv_fcff));previous=revenue
    tv=fcff*(1+a.terminal_growth)/(a.wacc-a.terminal_growth); pvtv=tv/(1+a.wacc)**a.years
    ev=pv+pvtv; equity=ev+a.cash-a.debt-a.other_claims
    return dict(rows=rows,pv_explicit=pv,pv_terminal=pvtv,terminal_value=tv,enterprise_value=ev,equity_value=equity,fair_value_per_share=equity/a.diluted_shares,terminal_share_pct=100*pvtv/ev if ev else None)

def compute(data):
    a=parse(data); matrix=[]
    for g in (-.005,0,.005):
        line={'growth':a.terminal_growth+g,'values':[]}
        for w in (-.01,-.005,0,.005,.01):
            aw=a.wacc+w; ag=a.terminal_growth+g
            price=dcf(replace(a,wacc=aw,terminal_growth=ag))['fair_value_per_share'] if aw>max(0,ag) else None
            line['values'].append({'wacc':aw,'price':price})
        matrix.append(line)
    return {'inputs':asdict(a),'valuation':dcf(a),'sensitivity':matrix,'notice':'Simplified FCFF model; assumptions may be illustrative'}

# SEC integration: official EDGAR public JSON; no third-party packages required.
# Set SEC_USER_AGENT to an identifying application name and contact email.
SEC_AGENT=os.environ.get('SEC_USER_AGENT','').strip()
_CACHE={}; _LOCK=threading.Lock(); _SEC_GATE=threading.Lock(); _last_call=0.
def sec_json(url, ttl=3600):
    if not SEC_AGENT or '@' not in SEC_AGENT:
        raise ValueError('Set SEC_USER_AGENT to an identifying name and real email before using SEC data')
    now=time.time()
    with _LOCK:
        cached=_CACHE.get(url)
        if cached and now-cached[0]<ttl:return cached[1]
    global _last_call
    with _SEC_GATE:
        time.sleep(max(0., .20-(time.monotonic()-_last_call)))
        _last_call=time.monotonic()
    req=urllib.request.Request(url,headers={'User-Agent':SEC_AGENT,'Accept':'application/json','Accept-Encoding':'identity'})
    try:
        with urllib.request.urlopen(req,timeout=18) as response:
            if response.status!=200:raise ValueError(f'SEC returned HTTP {response.status}')
            raw=response.read(60_000_000)
            if len(raw)>=60_000_000:raise ValueError('SEC response too large')
            obj=json.loads(raw)
    except urllib.error.HTTPError as e:raise ValueError(f'SEC HTTP {e.code}; try again later')
    except (urllib.error.URLError,TimeoutError) as e:raise ValueError(f'SEC unavailable: {e}')
    with _LOCK:
        if len(_CACHE)>=8: _CACHE.pop(next(iter(_CACHE)))
        _CACHE[url]=(now,obj)
    return obj

def tickers():
    raw=sec_json('https://www.sec.gov/files/company_tickers.json',ttl=86400)
    return list(raw.values()) if isinstance(raw,dict) else raw

def company_match(q):
    q=q.strip().upper()
    if not q or len(q)>100:raise ValueError('Enter a ticker or company name')
    entries=tickers()
    exact=[x for x in entries if str(x.get('ticker','')).upper()==q]
    if exact:return exact[0]
    matches=[x for x in entries if q in x.get('title','').upper()]
    if not matches:raise ValueError('Company not found in SEC ticker mapping')
    if len(matches)>1:raise ValueError('Multiple matches: '+', '.join(x['ticker'] for x in matches[:8])+'. Enter a ticker.')
    return matches[0]

# XBRL tags may differ by company. Missing metrics are null, never zero.
TAGS={
    "revenue": [
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "SalesRevenueNet",
        "Revenues",
        "RevenueFromContractWithCustomerIncludingAssessedTax",
        "SalesRevenueGoodsNet"
    ],
    "operating_income": [
        "OperatingIncomeLoss"
    ],
    "net_income": [
        "NetIncomeLoss"
    ],
    "da": [
        "DepreciationDepletionAndAmortization",
        "DepreciationDepletionAndAmortizationPropertyPlantAndEquipment",
        "DepreciationAmortizationAndAccretionNet",
        "DepreciationAndAmortization"
    ],
    "capex": [
        "PaymentsToAcquirePropertyPlantAndEquipment",
        "PaymentsForAdditionsToPropertyPlantAndEquipment",
        "PaymentsToAcquireProductiveAssets"
    ],
    "cash": [
        "CashAndCashEquivalentsAtCarryingValue",
        "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents"
    ],
    "debt_current": [
        "LongTermDebtCurrent",
        "LongTermDebtAndCapitalLeaseObligationsCurrent",
        "LongTermDebtAndFinanceLeaseObligationsCurrent"
    ],
    "debt_long": [
        "LongTermDebtNoncurrent",
        "LongTermDebtAndCapitalLeaseObligationsNoncurrent",
        "LongTermDebtAndFinanceLeaseObligationsNoncurrent"
    ],
    "debt_total": [
        "LongTermDebt",
        "LongTermDebtAndCapitalLeaseObligations",
        "LongTermDebtAndFinanceLeaseObligations"
    ],
    "diluted_shares": [
        "WeightedAverageNumberOfDilutedSharesOutstanding"
    ],
    "receivables": [
        "AccountsNotesAndOtherReceivablesNetCurrent",
        "AccountsReceivableNetCurrent"
    ],
    "inventory": [
        "InventoryNet"
    ],
    "payables": [
        "AccountsPayableCurrent"
    ],
    "short_debt": [
        "ShortTermBorrowings",
        "CommercialPaper",
        "NotesPayableCurrent"
    ]
}
FLOW={'revenue','operating_income','net_income','da','capex','diluted_shares'}
def pick_annual(facts, names, unit, is_flow):
    chosen={}
    for tag in names:
        entries=facts.get('us-gaap',{}).get(tag,{}).get('units',{}).get(unit,[])
        eligible=[]
        for e in entries:
            if e.get('form') not in ('10-K','10-K/A') or e.get('fp')!='FY':continue
            end=e.get('end'); start=e.get('start'); fy=e.get('fy')
            if not end or not isinstance(fy,int):continue
            if is_flow:
                if not start:continue
                from datetime import date
                try:duration=(date.fromisoformat(end)-date.fromisoformat(start)).days
                except ValueError:continue
                if not 330<=duration<=380:continue
            else:
                # Balance-sheet facts should represent the fiscal year-end, not an older comparative.
                if abs(int(end[:4])-fy)>1:continue
            eligible.append(e)
        if eligible:
            grouped={}
            for e in eligible:
                year=int(e['end'][:4]); key=(e['end'],e.get('filed',''))
                if year not in grouped or key>grouped[year][0]:grouped[year]=(key,e)
            for year,(_,item) in grouped.items():
                chosen.setdefault(year,{'value':item['val'],'end':item['end'],'filed':item.get('filed'),'accession':item.get('accn'),'tag':tag})
    return chosen

def annual_data(company):
    cik=int(company['cik_str']); facts=sec_json(f'https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json',ttl=3600)
    metrics={}
    for metric,names in TAGS.items():metrics[metric]=pick_annual(facts.get('facts',{}),names,'shares' if metric=='diluted_shares' else 'USD',metric in FLOW)
    years=sorted(set().union(*(set(v) for v in metrics.values())),reverse=True)[:10]
    rows=[]
    for y in years:
        vals={k:v.get(y) for k,v in metrics.items()}
        row={'year':y,'metrics':vals}
        rev=vals['revenue']['value'] if vals['revenue'] else None
        ebit=vals['operating_income']['value'] if vals['operating_income'] else None
        capex=vals['capex']['value'] if vals['capex'] else None
        da=vals['da']['value'] if vals['da'] else None
        row['operating_margin']=ebit/rev if rev and ebit is not None and vals['operating_income']['end']==vals['revenue']['end'] else None
        row['capex_ratio']=abs(capex)/rev if rev and capex is not None and vals['capex']['end']==vals['revenue']['end'] else None
        row['da_ratio']=da/rev if rev and da is not None and vals['da']['end']==vals['revenue']['end'] else None
        rows.append(row)
    return {'ticker':company['ticker'],'name':company['title'],'cik':cik,'rows':rows,'source':f'https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json','retrieved_at_utc':__import__('datetime').datetime.now(__import__('datetime').timezone.utc).isoformat(),'units':'USD (raw SEC units), shares (raw SEC units)'}

def median(values):
    x=sorted(values)
    if not x:return None
    n=len(x);return x[n//2] if n%2 else (x[n//2-1]+x[n//2])/2

def recommendations(doc):
    rows=doc['rows']; usable=[r for r in rows if r['metrics']['revenue'] and r['metrics']['revenue']['value']>0]
    suggestions={}
    if len(usable)>=4:
        latest=usable[0]; past=usable[3]; span=latest['year']-past['year']
        if span>0:
            v=(latest['metrics']['revenue']['value']/past['metrics']['revenue']['value'])**(1/span)-1
            suggestions['revenue_growth']={'value':v if -.30<=v<=.40 else None,'flag':'Historical growth outside -30% to 40%; analyst review required' if not -.30<=v<=.40 else None,'method':'Revenue CAGR over '+str(span)+' fiscal-year intervals','years':[past['year'],latest['year']],'confidence':'medium'}
    for key,field in [('operating_margin','operating_margin'),('da_pct','da_ratio'),('capex_pct','capex_ratio')]:
        vals=[r[field] for r in rows[:5] if r[field] is not None]
        if len(vals)>=2:suggestions[key]={'value':median(vals) if 0<=median(vals)<=({'operating_margin':.80,'da_pct':.30,'capex_pct':.30}[key]) else None,'flag':'Historical ratio unusually large or negative; analyst review required' if not 0<=median(vals)<=({'operating_margin':.80,'da_pct':.30,'capex_pct':.30}[key]) else None,'method':'Median of '+str(len(vals))+' available annual observations','years':[r['year'] for r in rows[:5] if r[field] is not None],'confidence':'medium' if len(vals)>=3 else 'low'}
    suggestions['terminal_growth']={'value':.025,'method':'Illustrative analyst starting point; not company-derived','years':[],'confidence':'low'}
    suggestions['tax_rate']={'value':.21,'method':'Illustrative US federal statutory rate only; excludes state and foreign taxes','years':[],'confidence':'low'}
    # WACC requires market-based inputs. Do not invent it.
    suggestions['wacc']={'value':None,'method':'Not available: requires current risk-free rate, beta, equity risk premium, debt costs and capital structure','years':[],'confidence':'unavailable'}
    suggestions['nwc_pct']={'value':None,'method':'Not available: requires normalized operating current assets and liabilities','years':[],'confidence':'unavailable'}
    return suggestions

def model_prefill(doc):
    rows=doc['rows']; result={}; missing=[]
    if not rows:raise ValueError('No usable annual 10-K data found')
    latest=next((r for r in rows if r['metrics']['revenue']),None)
    if not latest:raise ValueError('No annual revenue data found')
    def get(metric):
        entry=latest['metrics'].get(metric)
        return entry['value'] if entry and entry['end']==latest['metrics']['revenue']['end'] else None
    result['revenue']=get('revenue')/1e6
    for metric in ('cash','diluted_shares'):
        value=get(metric)
        if value is None:missing.append(metric)
        else:result[metric]=value/1e6
    current=get('debt_current');long=get('debt_long');total=get('debt_total')
    if current is not None and long is not None:result['debt']=(current+long)/1e6
    elif total is not None:result['debt']=total/1e6
    else:missing.append('debt')
    if 'debt' in result:result['debt']+=(get('short_debt') or 0)/1e6
    suggestions=recommendations(doc)
    for k,item in suggestions.items():
        if item['value'] is not None and k not in ('terminal_growth','tax_rate'):
            result[k]=item['value']
    # No fallback to fabricated WACC, NWC or missing balance sheet values.
    # Diluted weighted-average shares are a historical proxy, not a current fully diluted share count.
    return {'inputs':result,'missing':missing,'suggestions':suggestions,'baseline_fiscal_year':latest['year'],'note':'These are historical reference inputs, not a complete investment recommendation. Confirm fiscal dates and debt classification.'}


def excel_export(payload):
    try: import xlsxwriter
    except ImportError: raise ValueError('Install Excel dependency: pip install XlsxWriter')
    a=parse(payload.get('inputs',{}));v=dcf(a);doc=payload.get('company') or {};provisional=payload.get('provisional_assumptions') or []
    if not isinstance(doc,dict):raise ValueError('Invalid company')
    name=str(doc.get('name') or 'Illustrative model')[:100];ticker=str(doc.get('ticker') or 'DEMO')[:16]
    buf=io.BytesIO();wb=xlsxwriter.Workbook(buf,{'in_memory':True,'strings_to_formulas':False,'strings_to_urls':False});wb.set_calc_mode('auto')
    title=wb.add_format({'bold':True,'font_size':19,'font_color':'white','bg_color':'#142640'})
    head=wb.add_format({'bold':True,'font_color':'white','bg_color':'#26527C'})
    inp=wb.add_format({'font_color':'#1655B8','num_format':'#,##0.00;[Red](#,##0.00)'})
    pct=wb.add_format({'font_color':'#1655B8','num_format':'0.00%'})
    calc=wb.add_format({'font_color':'#263449','num_format':'#,##0.00;[Red](#,##0.00)'})
    link=wb.add_format({'font_color':'#00834F','num_format':'#,##0.00;[Red](#,##0.00)'})
    pc=wb.add_format({'font_color':'#263449','num_format':'0.00%'})
    note=wb.add_format({'font_color':'#6A7890','italic':True})
    from xlsxwriter.utility import xl_col_to_name as col
    def sheet(n):
        w=wb.add_worksheet(n);w.hide_gridlines(2);w.set_column('A:A',37);w.set_column('B:V',17);w.freeze_panes(3,1);w.set_landscape();w.fit_to_pages(1,1);w.set_footer('&LEquityLab | Research model&R&P / &N');w.merge_range('A1:J1',n.upper(),title);w.set_row(0,32);return w
    summary,history,forecast,valuation,sensitivity,assumptions,sources=[sheet(n) for n in ['Investment Summary','Historical Financials','Forecast Model','DCF Valuation','Sensitivity Analysis','Assumptions','Sources & Checks']]
    fields=[('revenue','Base revenue ($M)'),('revenue_growth','Revenue growth'),('operating_margin','EBIT margin'),('tax_rate','Tax rate'),('da_pct','D&A / revenue'),('capex_pct','CapEx / revenue'),('nwc_pct','Incremental NWC / revenue'),('wacc','WACC'),('terminal_growth','Terminal growth'),('cash','Cash ($M)'),('debt','Debt ($M)'),('other_claims','Other claims ($M)'),('diluted_shares','Diluted shares (M)'),('years','Forecast years')]
    rate={'revenue_growth','operating_margin','tax_rate','da_pct','capex_pct','nwc_pct','wacc','terminal_growth'};ref={}
    assumptions.write_row('A3',['EDITABLE INPUT','VALUE'],head)
    for i,(key,label) in enumerate(fields,3):
        r=i+1;ref[key]=f"'Assumptions'!$B${r}";assumptions.write(i,0,label);assumptions.write_number(i,1,getattr(a,key),pct if key in rate else inp)
    assumptions.write('A20','Blue = hardcoded inputs; green = cross-sheet references.',note)
    assumptions.write('A21','All amounts in USD millions unless otherwise noted.',note)
    assumptions.write('A22','Change inputs in this sheet to recalculate Excel formulas.',note)
    assumptions.data_validation('B17',{'validate':'integer','criteria':'between','minimum':1,'maximum':20})
    forecast.write('B3','BASE YEAR',head)
    for i in range(20):forecast.write(2,i+2,f'Year {i+1}',head)
    labels=['Revenue','EBIT','NOPAT','D&A','CapEx','Change in NWC','FCFF','PV of FCFF']
    for i,label in enumerate(labels,4):forecast.write(i,0,label)
    forecast.write_formula('B5','='+ref['revenue'],link,a.revenue)
    for i in range(1,21):
        c=col(i+1);prev=col(i);r=v['rows'][i-1] if i<=a.years else None
        formulas={5:f'{prev}5*(1+{ref["revenue_growth"]})',6:f'{c}5*{ref["operating_margin"]}',7:f'{c}6*(1-{ref["tax_rate"]})',8:f'{c}5*{ref["da_pct"]}',9:f'{c}5*{ref["capex_pct"]}',10:f'({c}5-{prev}5)*{ref["nwc_pct"]}',11:f'{c}7+{c}8-{c}9-{c}10',12:f'{c}11/(1+{ref["wacc"]})^{i}'}
        keys={5:'revenue',6:'ebit',7:'nopat',8:'da',9:'capex',10:'delta_nwc',11:'fcff',12:'pv_fcff'}
        for row,expr in formulas.items():forecast.write_formula(f'{c}{row}',f'=IF({i}>{ref["years"]},"",{expr})',calc,r[keys[row]] if r else 0)
    metrics={4:('PV forecast FCFF',"=SUM('Forecast Model'!C12:V12)",v['pv_explicit']),5:('Final forecast FCFF',f"=INDEX('Forecast Model'!C11:V11,1,{ref['years']})",v['rows'][-1]['fcff']),6:('Terminal value',f'=IF({ref["wacc"]}<={ref["terminal_growth"]},NA(),B5*(1+{ref["terminal_growth"]})/({ref["wacc"]}-{ref["terminal_growth"]}))',v['terminal_value']),7:('PV terminal value',f'=B6/(1+{ref["wacc"]})^{ref["years"]}',v['pv_terminal']),8:('Enterprise value','=B4+B7',v['enterprise_value']),9:('Cash','='+ref['cash'],a.cash),10:('Debt','='+ref['debt'],a.debt),11:('Other claims','='+ref['other_claims'],a.other_claims),12:('Equity value','=B8+B9-B10-B11',v['equity_value']),13:('Diluted shares','='+ref['diluted_shares'],a.diluted_shares),14:('Intrinsic value / share','=IF(B13<=0,NA(),B12/B13)',v['fair_value_per_share']),15:('Terminal EV share','=IF(B8=0,NA(),B7/B8)',v['terminal_share_pct']/100 if v['terminal_share_pct'] is not None else 0)}
    for row,(label,formula,value) in metrics.items():valuation.write(row-1,0,label);valuation.write_formula(row-1,1,formula,pc if row==15 else calc,value)
    summary.write('A3','Company');summary.write('B3',name);summary.write('A4','Ticker');summary.write('B4',ticker)
    summary.write('A5','Data classification');summary.write('B5','Analyst / SEC snapshot' if doc.get('rows') else 'ILLUSTRATIVE')
    summary.write('A6','Exported UTC');summary.write('B6',datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%d %H:%M'))
    for row,txt,src in [(8,'Fair value / share',14),(9,'Enterprise value ($M)',8),(10,'Equity value ($M)',12),(11,'Terminal EV share',15)]:summary.write(row-1,0,txt);summary.write_formula(row-1,1,f"='DCF Valuation'!B{src}",pc if row==11 else link,metrics[src][2])
    summary.write('A14','No live market price supplied. Upside cannot be computed.',note)
    summary.write('A15','FCFF forecast is a simplified constant-ratio model.',note)
    summary.write('A16','PRELIMINARY / UNVERIFIED — check Sources & Checks',note)
    sensitivity.write('A3','Terminal g / WACC',head)
    for j,offset in enumerate([-.01,-.005,0,.005,.01],1):sensitivity.write_formula(2,j,f'={ref["wacc"]}+({offset})',pc,a.wacc+offset)
    for i,offset in enumerate([-.005,0,.005],3):
        sensitivity.write_formula(i,0,f'={ref["terminal_growth"]}+({offset})',pc,a.terminal_growth+offset)
        for j,woff in enumerate([-.01,-.005,0,.005,.01],1):
            c=col(j);rr=i+1;w=a.wacc+woff;g=a.terminal_growth+offset
            terms='+'.join(f"IFERROR('Forecast Model'!{col(k+2)}11/(1+{c}$3)^{k+1},0)" for k in range(20))
            formula=f"=IF(OR({c}$3<=$A{rr},{c}$3<=0),NA(),(({terms})+('DCF Valuation'!$B$5*(1+$A{rr})/({c}$3-$A{rr}))/(1+{c}$3)^({ref['years']})+{ref['cash']}-{ref['debt']}-{ref['other_claims']})/{ref['diluted_shares']})"
            cache=dcf(replace(a,wacc=w,terminal_growth=g))['fair_value_per_share'] if w>max(0,g) else '#N/A'
            sensitivity.write_formula(i,j,formula,calc,cache)
    sensitivity.conditional_format('B4:F6',{'type':'3_color_scale','min_color':'#F7A9A5','mid_color':'#FFEAB6','max_color':'#9BDBC5'})
    history.write('A3','SEC reported historical values, USD millions',note)
    if doc.get('rows'):
        rows=sorted(doc['rows'],key=lambda x:x.get('year',0),reverse=True)[:10]
        for j,r in enumerate(rows,1):history.write(3,j,r.get('year'),head)
        for i,(key,lab) in enumerate([('revenue','Revenue'),('operating_income','Operating income'),('net_income','Net income'),('da','D&A'),('capex','CapEx'),('cash','Cash'),('debt_current','Current debt'),('debt_long','Long-term debt'),('diluted_shares','Diluted shares')],4):
            history.write(i,0,lab)
            for j,r in enumerate(rows,1):
                entry=r.get('metrics',{}).get(key)
                if isinstance(entry,dict) and isinstance(entry.get('value'),(int,float)):history.write_number(i,j,entry['value']/1e6,inp)
    else:history.write('A5','No SEC historical snapshot was supplied.',note)
    sources.write('A3','Source classification');sources.write('B3','SEC snapshot from browser' if doc.get('rows') else 'Illustrative / user input')
    sources.write('A4','Company');sources.write('B4',name)
    if doc.get('source','').startswith('https://data.sec.gov/'):sources.write_url('B5',doc['source'],string='Original SEC Company Facts')
    sources.write('A7','SEC retrieval UTC');sources.write('B7',str(doc.get('retrieved_at_utc','')))
    sources.write('A9','Model check: enterprise value')
    sources.write_formula('B9',"=IF(ABS('DCF Valuation'!B8-'DCF Valuation'!B4-'DCF Valuation'!B7)<0.01,\"PASS\",\"FAIL\")",None,'PASS')
    sources.write('A10','Model check: equity bridge')
    sources.write_formula('B10',"=IF(ABS('DCF Valuation'!B12-'DCF Valuation'!B8-'DCF Valuation'!B9+'DCF Valuation'!B10+'DCF Valuation'!B11)<0.01,\"PASS\",\"FAIL\")",None,'PASS')
    sources.write('A12','The workbook preserves user-provided inputs; SEC data is not re-verified on export.',note)
    sources.write('A13','Excel formulas recalculate when opened in Excel / compatible spreadsheet software.',note)
    sources.write('A15','Provisional assumptions (NOT company verified)',note)
    sources.write('B15',', '.join(provisional) if provisional else 'None recorded')
    chart=wb.add_chart({'type':'line'});chart.add_series({'name':'Revenue','categories':"='Forecast Model'!$C$3:$V$3",'values':"='Forecast Model'!$C$5:$V$5",'line':{'color':'#4479BA','width':2.5}});chart.set_title({'name':'Forecast Revenue'});chart.set_legend({'none':True});summary.insert_chart('D4',chart,{'x_scale':1.25,'y_scale':1.2})
    wb.close();return buf.getvalue(),ticker

HTML=r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="referrer" content="no-referrer">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; font-src data:; img-src data:; script-src 'unsafe-inline'; style-src 'unsafe-inline'; connect-src 'self'; base-uri 'none'; form-action 'none'">
<title>EquityLab · DCF valuation by Rithik Myla</title>
<meta name="description" content="Build a discounted cash flow model, compare investment cases and test what a share price implies.">
<link rel="icon" href="data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA0OCA0OCI+PHJlY3Qgd2lkdGg9IjQ4IiBoZWlnaHQ9IjQ4IiBmaWxsPSIjZWVmMWVmIiByeD0iMTMiLz48cGF0aCBkPSJNMTAgMzRWMTRoNmM5IDAgOCAxMSAxIDExaC03bTYgMCA2IDltNCAwVjE0bDYgMTEgNi0xMXYyMCIgZmlsbD0ibm9uZSIgc3Ryb2tlPSIjMTIxNTFiIiBzdHJva2UtbGluZWNhcD0icm91bmQiIHN0cm9rZS1saW5lam9pbj0icm91bmQiIHN0cm9rZS13aWR0aD0iMyIvPjwvc3ZnPgo=">
<style>
@font-face {
  font-family: Manrope;
  src: url("data:font/woff2;base64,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");
  font-weight: 200 800;
  font-display: swap;
}
@font-face {
  font-family: Plex;
  src: url("data:font/woff2;base64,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");
  font-display: swap;
}
* {
  box-sizing: border-box;
}
:root {
  --bg: #0d0e10;
  --card: #15171a;
  --soft: #1d2025;
  --ink: #f1f1ee;
  --sub: #a8abb2;
  --quiet: #90949f;
  --line: #2b2e34;
  --high: #393c44;
  --accent: #b3c5ff;
  --opposite: #e1e3e8;
  --side: clamp(244px, 22vw, 345px);
  --gutter: clamp(30px, 3.8vw, 76px);
  font:
    16px/1.5 Manrope,
    system-ui,
    sans-serif;
  color: var(--ink);
  background: var(--bg);
  color-scheme: dark;
}
:root.light {
  color-scheme: light;
  --bg: #f5f6f5;
  --ink: #191b21;
  --card: white;
  --soft: #eef0f2;
  --sub: #595e65;
  --quiet: #61666f;
  --line: #d8dce1;
  --high: #bac2ce;
  --accent: #284896;
  --opposite: #474c5a;
}
.merger {
  --accent: #8cb7ff;
  --tone: 70, 125, 236;
}
.portfolio {
  --accent: #ffa766;
  --tone: 255, 138, 62;
}
.credit {
  --accent: #bf99ff;
  --tone: 159, 105, 252;
}
.operations {
  --accent: #65d6a4;
  --tone: 65, 204, 144;
}
.light .merger {
  --accent: #204f9e;
}
.light .portfolio {
  --accent: #ae4809;
}
.light .credit {
  --accent: #7140bd;
}
.light .operations {
  --accent: #147348;
}
[hidden] {
  display: none !important;
}
body,
h1,
h2,
h3,
p {
  margin: 0;
}
body {
  min-height: 100vh;
}
a {
  color: inherit;
  text-decoration: none;
}
button,
select,
input {
  color: inherit;
  font: inherit;
}
button,
select,
input[type='range'] {
  cursor: pointer;
}
button {
  background: transparent;
  border: 0;
  padding: 0;
}
a,
button {
  transition:
    color 0.15s,
    background 0.15s,
    border-color 0.15s;
}
a:focus-visible,
button:focus-visible,
input:focus-visible,
select:focus-visible,
summary:focus-visible,
div:focus-visible {
  outline: 2px solid var(--accent);
  outline-offset: 3px;
}
.ico {
  width: 19px;
  height: 19px;
  flex: none;
}
#rail {
  position: fixed;
  inset: 0 auto 0 0;
  width: var(--side);
  padding: 38px 0 46px var(--gutter);
  display: flex;
  flex-direction: column;
  justify-content: center;
  gap: 28px;
  z-index: 4;
}
.brand,
.social a,
nav > a,
.actions > *,
.smallCode,
footer a,
.btn {
  display: flex;
  align-items: center;
  gap: 10px;
}
.brand {
  position: absolute;
  top: 37px;
  font-size: 1.19rem;
  letter-spacing: -0.052em;
  font-weight: 800;
}
.light .brand img {
  filter: invert(1);
}
#mode {
  display: grid;
  place-items: center;
  position: fixed;
  right: var(--gutter);
  top: 34px;
  width: 38px;
  height: 38px;
  color: var(--sub);
  background: var(--bg);
  border-radius: 50%;
  z-index: 10;
}
#mode:hover {
  color: var(--ink);
}
#mode svg {
  width: 22px;
  height: 22px;
}
.profile {
  max-width: 229px;
  margin-top: 46px;
}
.profile b {
  font-size: 1.12rem;
  letter-spacing: -0.038em;
}
.profile p {
  color: var(--sub);
  font-size: 0.9375rem;
  line-height: 1.65;
  margin: 10px 0 18px;
  letter-spacing: -0.01em;
}
.littleArt {
  display: flex;
  gap: 11px;
  margin: 0 0 13px;
  align-items: center;
}
.littleArt svg {
  width: 22px;
  height: 22px;
}
.littleArt svg:nth-child(1) {
  color: #8cb7ff;
  transform: rotate(-10deg);
}
.littleArt svg:nth-child(2) {
  color: #ffa766;
  transform: rotate(10deg);
}
.littleArt svg:nth-child(3) {
  color: #65d6a4;
  transform: rotate(-6deg);
  width: 25px;
  height: 25px;
}
.social,
nav {
  display: grid;
  gap: 12px;
  font-size: 0.91rem;
  font-weight: 600;
}
.social {
  display: flex;
  flex-wrap: wrap;
  gap: 12px 20px;
  font-size: 0.875rem;
}
.social a {
  gap: 7px;
}
.social a:hover,
.actions > *:hover,
.btn:hover,
footer a:hover {
  color: var(--accent);
}
.social .ico {
  width: 17px;
  height: 17px;
}
nav {
  border-top: 1px solid var(--line);
  padding-top: 24px;
  color: var(--sub);
  max-width: 236px;
  gap: 14px;
}
nav > a {
  min-height: 26px;
  gap: 12px;
  letter-spacing: -0.012em;
}
nav a:hover,
nav a.active {
  color: var(--ink);
  font-weight: 750;
}
:root{--accent:#73dfb6;--pos:#81ddbb;--neg:#ffa38d;--tint:#142922;--hint:#ffc482;--side:clamp(230px,21vw,340px);--gutter:clamp(28px,3.6vw,68px);font-variant-numeric:tabular-nums}
:root.light{--accent:#087450;--pos:#06744c;--neg:#b1311d;--tint:#e4f4ed;--hint:#93520a}
body{letter-spacing:-.012em}button,input,textarea,select{font:inherit;letter-spacing:inherit;color:inherit}button,a{touch-action:manipulation}
i[data-icon]{display:inline-flex;align-items:center}#mode{border:1px solid var(--line)}
#rail{gap:27px}#rail .profile{margin-top:17px}nav button,.actions button,.tabs button,#price,.mobileactions,.eyebrow,footer{display:flex;align-items:center}nav button{gap:12px;text-align:left;font-size:.92rem;min-height:28px}
nav button:hover,.link:hover,footer>*:hover{color:var(--ink)}.littleArt i:first-child svg{color:#92b7ff}.littleArt i:nth-child(2) svg{color:#ffa766}.littleArt i:last-child svg{color:var(--accent)}
main{width:min(1030px,calc(100% - var(--side) - var(--gutter)*3.35));margin-left:calc(var(--side) + (100% - var(--side) - min(1030px, 100% - var(--side) - var(--gutter)*3.35))/2);padding:46px 0 28px}
.tabs{display:flex;align-items:end;border-bottom:1px solid var(--line);gap:clamp(17px,2vw,34px)}
.tabs button{padding-bottom:13px;color:var(--sub);position:relative;font-weight:660;font-size:.96rem;white-space:nowrap}
.tabs .active,.tabs button:hover{color:var(--ink)}
.tabs .active:after{content:'';position:absolute;height:2px;border-radius:5px;bottom:-1px;background:var(--accent);left:0;right:0}
header{display:flex;justify-content:space-between;align-items:center;gap:12px;margin:32px 0 29px}
.eyebrow{gap:14px;font-size:.83rem;color:var(--sub);font-weight:620}.live{display:inline-flex;align-items:center;gap:8px;color:var(--accent);font:500 .8rem Plex,monospace;text-transform:uppercase;letter-spacing:.065em}
.live:before{content:"";height:8px;width:8px;border-radius:50%;background:currentColor}
.eyebrow .live:after{content:"";height:12px;width:1px;background:var(--high);margin-left:5px}
h1{font-size:clamp(2.25rem,3.8vw,3.6rem);letter-spacing:-.06em;line-height:1.14;margin:10px 0 8px;font-weight:780;overflow-wrap:anywhere}
#ticker,.tag{display:inline-block;font:500 .75rem Plex,monospace;letter-spacing:.025em;border-radius:6px;background:var(--soft);color:var(--sub);padding:4px 7px;vertical-align:middle}
#ticker{background:var(--tint);color:var(--accent);font-size:.87rem;margin-bottom:6px}
p,small{color:var(--sub);line-height:1.6}p{font-size:.92rem;margin:8px 0 14px}small{font-size:.8rem;display:block}#context{font-size:1rem;margin:0 0 19px}
.welcome{min-width:0}.art{width:25%;max-width:245px;flex-shrink:0;margin-right:1%}.art svg{display:block;width:100%}
.actions,.row,.line{display:flex;align-items:center;flex-wrap:wrap;gap:9px}.row,.line{justify-content:space-between}.row h2,.row h3{margin:0}
.actions button,button.btn{padding:9px 13px;gap:7px;background:var(--card);font-weight:680;font-size:.875rem;border:1px solid var(--high);border-radius:9px;justify-content:center}
.actions button:hover,button.btn:hover{border-color:var(--accent)}.actions button.primary{background:#76dfb7;border-color:#76dfb7;color:#0e291f;font-weight:780}.actions button.primary:hover{background:#9befcf}
.actions .ico{width:16px;height:16px}button:disabled{opacity:.48;cursor:default}
.metrics{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));margin-bottom:21px;border-block:1px solid var(--line);padding:18px 0}
.metrics>div{display:grid;align-content:start;row-gap:3px;padding:0 clamp(9px,1.4vw,21px);border-left:1px solid var(--line);min-width:0}
.metrics>div:first-child{padding-left:0;border:0}.metrics>div:last-child{padding-right:0}
.metrics>div>span{font-weight:610;color:var(--sub);font-size:.87rem}
.metrics strong,#price{font-weight:770;font-size:clamp(1.35rem,2.2vw,2.05rem);letter-spacing:-.045em;overflow-wrap:anywhere;line-height:1.35}
#price{gap:9px;text-align:left}#price .ico{height:15px;width:15px;color:var(--sub)}#price:hover .ico,#fair,.link{color:var(--accent)}.pos{color:var(--pos)}.neg{color:var(--neg)}.warn{color:var(--hint)}
#alert,.inset,.takeaway{border:1px solid var(--line);background:var(--soft);border-radius:12px;padding:15px 18px;font-size:.91rem;line-height:1.62;margin:0 0 18px}
#alert{color:var(--hint)}.takeaway{display:flex;align-items:flex-start;gap:14px;background:var(--tint);border-color:color-mix(in srgb,var(--accent) 20%,transparent);padding:18px 22px}
.takeaway .ico{color:var(--accent);width:23px;height:23px}.takeaway b{font-size:1.01rem}.takeaway p{margin:3px 0;color:var(--ink)}
.split{display:grid;grid-template-columns:1.2fr 1fr;gap:16px}.split.second{grid-template-columns:1.12fr 1fr}.split.equal{grid-template-columns:1fr 1fr}
section{min-width:0;background:var(--card);border:1px solid var(--line);border-radius:16px;padding:21px 22px;margin-bottom:17px}
h2{letter-spacing:-.036em;font-size:1.2rem;line-height:1.3;margin:0;font-weight:750}h3{letter-spacing:-.023em;margin:21px 0 10px;font-size:1rem}
select,input,textarea{font-size:.9rem;background:var(--bg);border:1px solid var(--high);border-radius:8px;max-width:100%;min-width:0;padding:9px 10px}
select{padding:6px 9px;font-weight:600;cursor:pointer;font-size:.83rem}input[type=number]{appearance:textfield;-moz-appearance:textfield;font-family:Plex,monospace;font-weight:450}
input::-webkit-inner-spin-button,input::-webkit-outer-spin-button{-webkit-appearance:none}
input:focus,select:focus,textarea:focus{outline:1px solid var(--accent);outline-offset:0}
.link{font-size:.86rem;font-weight:660;text-align:left}
.chartPanel,.driverPanel{display:flex;flex-direction:column}.driverPanel>.row:first-child{min-height:34px}.driverPanel{padding-top:21px}
.under{padding-top:14px;border-top:1px solid var(--line);margin-top:auto}
#trend{margin:14px 0 0;font-size:.82rem;color:var(--sub)}#chart{display:flex;flex:1;min-height:205px;align-items:center;padding:5px 0;overflow:auto}#chart svg{width:100%;display:block;overflow:visible}
#drivers{display:grid;gap:10px;margin:13px 0 18px}
.line{font-size:.87rem;font-weight:600;gap:6px}
.suffix{position:relative;display:inline-flex;align-items:center;max-width:100%}.suffix input{width:100%;padding-right:38px}.suffix>span{position:absolute;right:10px;pointer-events:none;font-size:.78rem;font-weight:540;color:var(--sub)}
.line .suffix{width:89px}.line .suffix input{text-align:right;padding:4px 25px 4px 4px;font-size:.86rem;border-radius:6px}
input[type=range]{appearance:none;display:block;width:100%;height:14px;border:none;background:transparent;margin:4px 0 0;padding:0;cursor:pointer;accent-color:var(--accent)}
input[type=range]::-webkit-slider-runnable-track{height:4px;border-radius:5px;background:linear-gradient(to right,var(--accent) var(--stop),var(--high) var(--stop))}
input[type=range]::-webkit-slider-thumb{appearance:none;width:13px;height:13px;border:2px solid var(--card);background:var(--accent);border-radius:50%;margin-top:-4.5px;box-shadow:0 0 0 1px var(--accent)}
#grid{overflow:auto;margin:14px 0}table{border-collapse:collapse;width:100%;font-size:.85rem;white-space:nowrap;text-align:right;font-variant-numeric:tabular-nums}
th,td{border-bottom:1px solid var(--line);padding:11px 12px}th{font-size:.78rem;font-weight:650;color:var(--sub)}
th:first-child,td:first-child{text-align:left;padding-left:0}.scroller{overflow:auto;margin:12px 0 0}
.scroller :is(th,td):first-child{background:var(--card);position:sticky;left:0;max-width:180px;white-space:normal}
#grid table{border-collapse:separate;border-spacing:3px;table-layout:fixed;min-width:307px}
#grid th,#grid td{padding:0;border:0;text-align:center;font-size:.74rem}#grid th{height:25px}
#grid button{border-radius:5px;padding:10px 0;width:100%;font-family:Plex,monospace;background:color-mix(in srgb,var(--c) var(--s),transparent);letter-spacing:-.04em;font-size:clamp(.7rem,.92vw,.82rem)}
#grid button[aria-pressed=true],#grid button:hover{outline:1.5px solid var(--ink);outline-offset:-2px;color:var(--ink);font-weight:bold}
.fact{display:flex;gap:13px;justify-content:space-between;align-items:center;border-bottom:1px solid var(--line);font-size:.87rem;padding:9px 0;color:var(--sub)}
.fact b{color:var(--ink);text-align:right}.fact.total{font-weight:750;color:var(--ink)}.fact.total b{color:var(--accent)}
.fact:last-child{border:0}.fact+.fact.total{border-top:1px solid var(--high)}#reverse,#exit{margin:15px 0}
#casegrid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:13px;margin:18px 0}
.sc{border:1px solid var(--line);border-radius:12px;padding:15px;background:var(--bg)}.sc:nth-child(2){border-color:var(--accent)}
.sc h3{margin:0}.sc strong{display:block;font-size:1.65rem;letter-spacing:-.04em;margin:7px 0 0}.sc .line{margin:11px 0;font-size:.82rem}.sc .suffix input{background:var(--card)}
.sc small{min-height:24px}.sc .line:last-child{padding-top:12px;margin:10px 0 0;border-top:1px solid var(--line)}
#blend{background:var(--tint);margin-bottom:10px}#citation a,#body a,#details a{color:var(--accent);text-decoration:underline}
footer,.mobileactions{justify-content:space-between;flex-wrap:wrap;gap:12px;font-size:.83rem;color:var(--sub);padding:16px 0 0}
.mobileactions{display:none}textarea{width:100%;resize:vertical;min-height:105px;line-height:1.6;display:block;margin:5px 0 0}
#writing label{display:block;margin:18px 0;font-weight:680;font-size:.92rem}#writing textarea{font-weight:450}.printOnly{display:none}
#noteSummary{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin:18px 0}
#noteSummary>div{background:var(--soft);border-radius:10px;padding:14px}#noteSummary b{display:block;font-size:1.28rem}
dialog{padding:0;width:min(680px,calc(100% - 24px));background:var(--card);border:1px solid var(--high);color:var(--ink);border-radius:17px;max-height:91dvh;overflow:auto;scrollbar-width:thin}
dialog::backdrop{background:#000a;backdrop-filter:blur(4px)}body:has(dialog[open]){overflow:hidden}
.dialoghead,.dialogfoot{position:sticky;z-index:2;background:var(--card);padding:15px 22px}.dialoghead{top:0;border-bottom:1px solid var(--line)}.dialogfoot{bottom:0;border-top:1px solid var(--line)}
#close{font-size:1.65rem;line-height:1;color:var(--sub)}#body{padding:6px 22px 22px}#hint{max-width:54%}
.formgrid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}
.formgrid.duo{grid-template-columns:repeat(2,minmax(0,1fr))}.formgrid label,.label{display:grid;gap:5px;color:var(--sub);font-size:.82rem;font-weight:620;align-content:start}
.formgrid input{width:100%}.formgrid .suffix>span{font-size:.75rem}.formgrid small{font-size:.72rem;color:var(--hint)}
#body .inset{margin:15px 0 0}#error{color:var(--neg);margin:0 0 8px}
#toast{position:fixed;z-index:20;bottom:17px;left:50%;transform:translateX(-50%);padding:12px 18px;border-radius:10px;border:1px solid var(--high);background:var(--soft);color:var(--ink);box-shadow:0 4px 24px #0004;font-size:.88rem}
@media(min-width:901px) and (max-height:710px){#rail{justify-content:flex-start;overflow:auto;padding-top:95px}.profile p{font-size:.85rem}}
@media(max-width:1130px){section{padding:17px}.art{width:20%}.split,.split.second{gap:12px}.metrics small{font-size:.74rem}.sc .line{display:grid}.sc .suffix{width:100%}}
@media(max-width:960px){
#rail{position:static;width:100%;padding:22px 5% 0;display:block}.brand{position:static;width:max-content;font-size:1.12rem}.brand img{width:30px;height:30px}
#mode{position:absolute;top:19px;right:5%;width:34px;height:34px}.profile b,.profile p,.littleArt,nav{display:none}
#rail .profile{position:absolute;right:calc(5% + 55px);top:25px;margin:0}.social{gap:16px}
main{margin:0 auto;padding-top:25px;width:90%}.mobileactions{display:flex}
}
@media(max-width:760px){.split,.split.second,.split.equal{grid-template-columns:1fr;gap:0}.art{display:none}.metrics{grid-template-columns:1fr 1fr;gap:17px 0;padding-block:16px}.metrics>div:nth-child(odd){padding-left:0;border:none}header{margin:21px 0}.metrics strong,#price{font-size:1.6rem}#chart{max-height:300px}#chart svg{max-height:260px}.formgrid{grid-template-columns:1fr 1fr}.sc{padding:10px}.sc strong{font-size:1.13rem}.sc .line{gap:3px;font-size:.77rem}#casegrid{gap:6px}#grid button{font-size:.8rem}.actions button{padding:8px 10px;font-size:.8rem}#hint{max-width:none}}
@media(max-width:535px){#rail .profile{display:none}main{width:92%}.tabs{gap:0;justify-content:space-between}.tabs button{font-size:clamp(.69rem,3.2vw,.87rem);padding-bottom:11px}h1{font-size:2rem}#context{font-size:.87rem}#ticker{font-size:.74rem}.metrics>div>span{font-size:.8rem}
.actions{gap:6px}.welcome .actions .ico{display:none}.actions button{font-size:.76rem;padding:9px 8px}section{padding:15px 13px}h2{font-size:1.09rem}
#casegrid{grid-template-columns:1fr}.sc{padding:14px}.sc .line{display:flex;font-size:.88rem}.sc .suffix{width:92px}.sc strong{font-size:1.47rem}
#noteSummary{gap:5px}#noteSummary>div{padding:9px 6px}#noteSummary b{font-size:1rem}#noteSummary small{font-size:.71rem}.formgrid.duo,.formgrid{gap:10px}.formgrid input,input[type=number],select,textarea{font-size:16px}
#body,.dialoghead,.dialogfoot{padding-inline:15px}#grid button{font-size:.72rem}.takeaway{padding:13px;gap:9px}.dialogfoot .actions{margin-left:auto}#toast{width:90%}
}
@media print{
@page{margin:15mm}body,html:root{--card:white;--bg:white;--ink:#111;--sub:#444;--accent:#075c45;--line:#ccc;--soft:#eee;--pos:#075c45;--neg:#952011;color-scheme:light}
#rail,.tabs,header,.actions,.mobileactions,footer,.page:not(#brief),.noprint,textarea,#toast{display:none!important}main{width:100%;margin:0;padding:0}#brief,.printOnly{display:block!important}.printOnly{white-space:pre-wrap;overflow-wrap:anywhere;font-weight:400;margin-top:4px}.metrics{grid-template-columns:repeat(4,1fr)}.metrics strong,#price{font-size:1.05rem}#note{border:0;padding:0}#note label{break-inside:avoid}}
#grid thead th:first-child{font-size:.68rem;white-space:normal}
#noteFoot{font-size:.9rem;line-height:1.65;color:var(--sub);margin:15px 0}
#pnote,.fact span,.fact b{overflow-wrap:anywhere}
#details summary,#body summary{cursor:pointer;font-size:.88rem;margin-top:9px}
#details .scroller td,#audit .scroller td{white-space:normal;overflow-wrap:anywhere;text-align:left}
#details .scroller td:first-child,#audit .scroller td:first-child{min-width:93px}
#details .scroller th,#audit .scroller th{text-align:left}
#details .scroller td:nth-child(2){font:12px/1.55 Plex,monospace}
#body input[type=file]{width:100%}
#casegrid input[readonly]{color:var(--sub);background:transparent;border-color:transparent}
@media(max-width:420px){.actions button{font-size:.78rem;padding:8px 6px}.welcome>.actions{gap:5px}#chart svg{min-width:259px}.sc .line .suffix input{font-size:16px}}

/* Copyright 2018 The Manrope Project Authors (https://github.com/googlefonts/manrope)

This Font Software is licensed under the SIL Open Font License, Version 1.1.
This license is copied below, and is also available with a FAQ at:
http://scripts.sil.org/OFL


-----------------------------------------------------------
SIL OPEN FONT LICENSE Version 1.1 - 26 February 2007
-----------------------------------------------------------

PREAMBLE
The goals of the Open Font License (OFL) are to stimulate worldwide
development of collaborative font projects, to support the font creation
efforts of academic and linguistic communities, and to provide a free and
open framework in which fonts may be shared and improved in partnership
with others.

The OFL allows the licensed fonts to be used, studied, modified and
redistributed freely as long as they are not sold by themselves. The
fonts, including any derivative works, can be bundled, embedded, 
redistributed and/or sold with any software provided that any reserved
names are not used by derivative works. The fonts and derivatives,
however, cannot be released under any other type of license. The
requirement for fonts to remain under this license does not apply
to any document created using the fonts or their derivatives.

DEFINITIONS
"Font Software" refers to the set of files released by the Copyright
Holder(s) under this license and clearly marked as such. This may
include source files, build scripts and documentation.

"Reserved Font Name" refers to any names specified as such after the
copyright statement(s).

"Original Version" refers to the collection of Font Software components as
distributed by the Copyright Holder(s).

"Modified Version" refers to any derivative made by adding to, deleting,
or substituting -- in part or in whole -- any of the components of the
Original Version, by changing formats or by porting the Font Software to a
new environment.

"Author" refers to any designer, engineer, programmer, technical
writer or other person who contributed to the Font Software.

PERMISSION & CONDITIONS
Permission is hereby granted, free of charge, to any person obtaining
a copy of the Font Software, to use, study, copy, merge, embed, modify,
redistribute, and sell modified and unmodified copies of the Font
Software, subject to the following conditions:

1) Neither the Font Software nor any of its individual components,
in Original or Modified Versions, may be sold by itself.

2) Original or Modified Versions of the Font Software may be bundled,
redistributed and/or sold with any software, provided that each copy
contains the above copyright notice and this license. These can be
included either as stand-alone text files, human-readable headers or
in the appropriate machine-readable metadata fields within text or
binary files as long as those fields can be easily viewed by the user.

3) No Modified Version of the Font Software may use the Reserved Font
Name(s) unless explicit written permission is granted by the corresponding
Copyright Holder. This restriction only applies to the primary font name as
presented to the users.

4) The name(s) of the Copyright Holder(s) or the Author(s) of the Font
Software shall not be used to promote, endorse or advertise any
Modified Version, except to acknowledge the contribution(s) of the
Copyright Holder(s) and the Author(s) or with their explicit written
permission.

5) The Font Software, modified or unmodified, in part or in whole,
must be distributed entirely under this license, and must not be
distributed under any other license. The requirement for fonts to
remain under this license does not apply to any document created
using the Font Software.

TERMINATION
This license becomes null and void if any of the above conditions are
not met.

DISCLAIMER
THE FONT SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,
EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO ANY WARRANTIES OF
MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT
OF COPYRIGHT, PATENT, TRADEdata:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA0OCA0OCI+PHJlY3Qgd2lkdGg9IjQ4IiBoZWlnaHQ9IjQ4IiBmaWxsPSIjZWVmMWVmIiByeD0iMTMiLz48cGF0aCBkPSJNMTAgMzRWMTRoNmM5IDAgOCAxMSAxIDExaC03bTYgMCA2IDltNCAwVjE0bDYgMTEgNi0xMXYyMCIgZmlsbD0ibm9uZSIgc3Ryb2tlPSIjMTIxNTFiIiBzdHJva2UtbGluZWNhcD0icm91bmQiIHN0cm9rZS1saW5lam9pbj0icm91bmQiIHN0cm9rZS13aWR0aD0iMyIvPjwvc3ZnPgo=, OR OTHER RIGHT. IN NO EVENT SHALL THE
COPYRIGHT HOLDER BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY,
INCLUDING ANY GENERAL, SPECIAL, INDIRECT, INCIDENTAL, OR CONSEQUENTIAL
DAMAGES, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING
FROM, OUT OF THE USE OR INABILITY TO USE THE FONT SOFTWARE OR FROM
OTHER DEALINGS IN THE FONT SOFTWARE.
 */

/* Copyright © 2017 IBM Corp. with Reserved Font Name "Plex"

This Font Software is licensed under the SIL Open Font License, Version 1.1.

This license is copied below, and is also available with a FAQ at: http://scripts.sil.org/OFL


-----------------------------------------------------------
SIL OPEN FONT LICENSE Version 1.1 - 26 February 2007
-----------------------------------------------------------

PREAMBLE
The goals of the Open Font License (OFL) are to stimulate worldwide
development of collaborative font projects, to support the font creation
efforts of academic and linguistic communities, and to provide a free and
open framework in which fonts may be shared and improved in partnership
with others.

The OFL allows the licensed fonts to be used, studied, modified and
redistributed freely as long as they are not sold by themselves. The
fonts, including any derivative works, can be bundled, embedded, 
redistributed and/or sold with any software provided that any reserved
names are not used by derivative works. The fonts and derivatives,
however, cannot be released under any other type of license. The
requirement for fonts to remain under this license does not apply
to any document created using the fonts or their derivatives.

DEFINITIONS
"Font Software" refers to the set of files released by the Copyright
Holder(s) under this license and clearly marked as such. This may
include source files, build scripts and documentation.

"Reserved Font Name" refers to any names specified as such after the
copyright statement(s).

"Original Version" refers to the collection of Font Software components as
distributed by the Copyright Holder(s).

"Modified Version" refers to any derivative made by adding to, deleting,
or substituting -- in part or in whole -- any of the components of the
Original Version, by changing formats or by porting the Font Software to a
new environment.

"Author" refers to any designer, engineer, programmer, technical
writer or other person who contributed to the Font Software.

PERMISSION & CONDITIONS
Permission is hereby granted, free of charge, to any person obtaining
a copy of the Font Software, to use, study, copy, merge, embed, modify,
redistribute, and sell modified and unmodified copies of the Font
Software, subject to the following conditions:

1) Neither the Font Software nor any of its individual components,
in Original or Modified Versions, may be sold by itself.

2) Original or Modified Versions of the Font Software may be bundled,
redistributed and/or sold with any software, provided that each copy
contains the above copyright notice and this license. These can be
included either as stand-alone text files, human-readable headers or
in the appropriate machine-readable metadata fields within text or
binary files as long as those fields can be easily viewed by the user.

3) No Modified Version of the Font Software may use the Reserved Font
Name(s) unless explicit written permission is granted by the corresponding
Copyright Holder. This restriction only applies to the primary font name as
presented to the users.

4) The name(s) of the Copyright Holder(s) or the Author(s) of the Font
Software shall not be used to promote, endorse or advertise any
Modified Version, except to acknowledge the contribution(s) of the
Copyright Holder(s) and the Author(s) or with their explicit written
permission.

5) The Font Software, modified or unmodified, in part or in whole,
must be distributed entirely under this license, and must not be
distributed under any other license. The requirement for fonts to
remain under this license does not apply to any document created
using the Font Software.

TERMINATION
This license becomes null and void if any of the above conditions are
not met.

DISCLAIMER
THE FONT SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,
EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO ANY WARRANTIES OF
MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT
OF COPYRIGHT, PATENT, TRADEdata:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA0OCA0OCI+PHJlY3Qgd2lkdGg9IjQ4IiBoZWlnaHQ9IjQ4IiBmaWxsPSIjZWVmMWVmIiByeD0iMTMiLz48cGF0aCBkPSJNMTAgMzRWMTRoNmM5IDAgOCAxMSAxIDExaC03bTYgMCA2IDltNCAwVjE0bDYgMTEgNi0xMXYyMCIgZmlsbD0ibm9uZSIgc3Ryb2tlPSIjMTIxNTFiIiBzdHJva2UtbGluZWNhcD0icm91bmQiIHN0cm9rZS1saW5lam9pbj0icm91bmQiIHN0cm9rZS13aWR0aD0iMyIvPjwvc3ZnPgo=, OR OTHER RIGHT. IN NO EVENT SHALL THE
COPYRIGHT HOLDER BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY,
INCLUDING ANY GENERAL, SPECIAL, INDIRECT, INCIDENTAL, OR CONSEQUENTIAL
DAMAGES, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING
FROM, OUT OF THE USE OR INABILITY TO USE THE FONT SOFTWARE OR FROM
OTHER DEALINGS IN THE FONT SOFTWARE.
 */
</style>
</head>
<body>
<aside id="rail">
<a href="#" class="brand" data-view="overview"><img alt="" width="35" height="35" src="data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA0OCA0OCI+PHJlY3Qgd2lkdGg9IjQ4IiBoZWlnaHQ9IjQ4IiBmaWxsPSIjZWVmMWVmIiByeD0iMTMiLz48cGF0aCBkPSJNMTAgMzRWMTRoNmM5IDAgOCAxMSAxIDExaC03bTYgMCA2IDltNCAwVjE0bDYgMTEgNi0xMXYyMCIgZmlsbD0ibm9uZSIgc3Ryb2tlPSIjMTIxNTFiIiBzdHJva2UtbGluZWNhcD0icm91bmQiIHN0cm9rZS1saW5lam9pbj0icm91bmQiIHN0cm9rZS13aWR0aD0iMyIvPjwvc3ZnPgo=">rithik myla</a>
<div class="profile"><div class="littleArt"><i data-icon="finance"></i><i data-icon="analytics"></i><i data-icon="code"></i></div>
<b>Finance &amp; analytics</b>
<p>I'm Rithik, a math student at Georgia State. I use financial data to study investment decisions and business performance.</p>
<div class="social">
<a href="https://github.com/29rithik/EquityLab" target="_blank" rel="noopener"><i data-icon="github"></i>GitHub</a>
<a href="https://www.linkedin.com/in/rithik-myla-9140a3242/" target="_blank" rel="noopener"><i data-icon="in"></i>LinkedIn</a>
</div></div>
<nav aria-label="Tools"><button data-tool="load"><i data-icon="search"></i>Load company</button>
<button data-tool="cost"><i data-icon="calc"></i>WACC calculator</button>
<button data-tool="files"><i data-icon="folder"></i>Save &amp; import</button>
<button data-tool="help"><i data-icon="file"></i>Model guide</button></nav>
<button id="mode" aria-label="Change theme"></button>
</aside>
<main>
<div class="tabs" aria-label="Research views">
<button data-view="overview" class="active">Valuation</button><button data-view="cases">Scenarios</button><button data-view="financials">Financials</button><button data-view="brief">Research note</button>
</div>
<header>
<div class="welcome">
<div class="eyebrow"><span class="live">EquityLab</span><span>Discounted cash flow</span></div>
<h1><span id="name"></span> <span id="ticker"></span></h1>
<p id="context"></p>
<div class="actions"><button class="primary" data-tool="edit"><i data-icon="tune"></i>Assumptions</button><button data-tool="load"><i data-icon="search"></i>Load company</button><button data-export="xlsx"><i data-icon="download"></i>Export Excel</button></div>
</div>
<div class="art"><svg viewBox="0 0 300 206" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
 <g stroke="#101715" stroke-width="3" stroke-linejoin="round" stroke-linecap="round">
 <g transform="translate(65,26) rotate(12 120 76)">
 <path fill="#53756d" d="M83 17h113q8 0 8 8v135H83z"/>
 <path fill="#d8eee3" d="M78 12h115q6 0 6 6v136H78z"/>
 <path d="M143 32h39m-39 10h26" stroke="#526d65" stroke-width="4"/>
 <path d="M140 85h44" stroke-width="2"/>
 <path d="M144 84V66h8v18m6 0V56h8v28m6 0V48h8v36" fill="#44ad87" stroke-width="2"/>
 <path d="M144 104h38m-38 9h29m-29 11h35" stroke="#79948a" stroke-width="3"/>
 </g>
 <g transform="translate(8,7) rotate(-9 133 102)">
 <rect x="57" y="23" width="131" height="155" rx="18" fill="#276b55"/>
 <rect x="53" y="16" width="131" height="155" rx="17" fill="#52c799"/>
 <path d="M59 48V33q0-11 12-11h94" stroke="#aaf5cf"/>
 <rect x="65" y="30" width="107" height="36" rx="7" fill="#12342e"/>
 <rect x="68" y="35" width="101" height="29" rx="5" stroke="none" fill="#c4efd2"/>
 <text id="lcd" x="161" y="56" text-anchor="end" font-family="Plex,monospace" font-size="19" font-weight="600" fill="#194536" stroke="none">43.62</text>
 <g transform="translate(8,7) rotate(-9 133 102)">
 <rect x="57" y="23" width="131" height="155" rx="18" fill="#276b55"/>
 <rect x="53" y="16" width="131" height="155" rx="17" fill="#52c799"/>
 <path d="M59 48V33q0-11 12-11h94" stroke="#aaf5cf"/>
 <rect x="65" y="30" width="107" height="36" rx="7" fill="#12342e"/>
 <rect x="68" y="35" width="101" height="29" rx="5" stroke="none" fill="#c4efd2"/>
 <g stroke="#194536" stroke-width="3.1"><path d="M99 42v8h11m-1-8v16m8-16h10v16h-10m2-8h7m8 8h.3m7-16h9m-9 0v16h9v-8h-9m20-8v16"/></g>
 <g fill="#e6f6eb" stroke-width="2.4"><rect x="68" y="77" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="93" y="77" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="118" y="77" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="143" y="77" width="20" height="14" rx="4" fill="#ffbe70"/><rect x="68" y="98" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="93" y="98" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="118" y="98" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="143" y="98" width="20" height="14" rx="4" fill="#ffbe70"/><rect x="68" y="119" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="93" y="119" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="118" y="119" width="20" height="14" rx="4" fill="#e4f7e9"/><rect x="143" y="119" width="20" height="35" rx="4" fill="#ffbe70"/><rect x="68" y="140" width="20" height="14" rx="4" fill="#215340"/><rect x="93" y="140" width="20" height="14" rx="4" fill="#215340"/><rect x="118" y="140" width="20" height="14" rx="4" fill="#215340"/></g>
 <path d="M149 84h9m-4.5-4.5v9M149 105h9m-9 20h9m-9 8h9" stroke-width="2.2"/>
 <path d="M72 148h13m14 0h11m14 0h11" stroke="#96bcae" stroke-width="2.3"/>
 </g>
 <g fill="#ffba65">
 <ellipse cx="194" cy="176" rx="31" ry="10" fill="#834b27"/>
 <path d="M163 152v22c0 12 62 12 62 0v-22z" fill="#da873f"/>
 <path d="M163 166c0 13 62 13 62 0m-62-7c0 13 62 13 62 0" stroke-width="2"/>
 <ellipse cx="194" cy="152" rx="31" ry="10" fill="#ffd48e"/>
 <ellipse cx="194" cy="152" rx="20" ry="5" stroke="#a8682e" stroke-width="2"/>
 </g></g>
 <path fill="#7adbb4" d="M30 56q0 11 10 11-10 0-10 12 0-12-10-12 10 0 10-11M258 12q0 14 12 14-12 0-12 14 0-14-12-14 12 0 12-14"/>
</svg>
</div>
</header>
<div class="metrics">
<div><span>Fair value / share</span><strong id="fair"></strong><small id="modeltag"></small></div>
<div><span>Reference price</span><button id="price" data-tool="price" title="Edit comparison price"></button><small id="pnote"></small></div>
<div><span id="direction">Implied upside</span><strong id="up"></strong><small id="gap"></small></div>
<div><span>Enterprise value</span><strong id="ev"></strong><small id="tv"></small></div>
</div>
<div id="alert" role="status" hidden></div>
<div id="overview" class="page">
<div class="split">
<section class="chartPanel">
<div class="row"><h2>Cash flow forecast</h2><select id="series" aria-label="Choose forecast metric"><option value="fcff">FCFF</option><option value="pv_fcff">PV of FCFF</option><option value="revenue">Sales</option><option value="ebit">EBIT</option></select></div>
<div class="row" id="trend"></div>
<div id="chart" role="img"></div>
<div class="row under"><small id="unit">USD millions</small><button class="link" data-view="financials">View forecast</button></div>
</section>
<section class="driverPanel">
<div class="row"><h2>Valuation drivers</h2><button class="link" id="undo">Reset</button></div>
<div id="drivers"></div>
<div class="row under"><button class="link" data-tool="cost">Calculate WACC</button><button class="link" data-tool="edit">All inputs</button></div>
</section>
</div>
<div class="takeaway"><i data-icon="target"></i><div><b>What does the price imply?</b><p id="take"></p><button class="link" data-view="cases">Compare scenarios</button></div></div>
<div class="split second"><section><div class="row"><h2>Valuation sensitivity</h2><span class="tag">$/share</span></div>
<p>Choose a cell to apply its WACC and terminal growth rate.</p><div id="grid"></div><small>Rows show terminal growth. Columns show WACC.</small></section>
<section><h2>Equity bridge</h2><p>Enterprise value to common equity in USD millions.</p><div id="bridge"></div></section></div>
</div>
<div id="cases" class="page" hidden>
<section><div class="row"><h2>Scenario comparison</h2><button id="resetCases" class="link">Reset spreads</button></div>
<p>Compare sales growth and operating margins. All other inputs come from the same model. Edit the probabilities to weight your cases.</p>
<div id="casegrid"></div><div id="blend" class="inset"></div><small>Bear and bull inputs stay fixed until you edit them or reset the spreads. Change the base case under Assumptions.</small>
</section>
<div class="split equal"><section><div class="row"><h2>Reverse DCF</h2><button class="link" data-tool="price">Edit price</button></div>
<p id="reverseText"></p><div id="reverse"></div><small>Each calculation changes one input and holds the others fixed. Solutions are scenarios, not predictions.</small></section>
<section><div class="row"><h2>Exit multiple check</h2><span class="tag">EV / EBITDA</span></div>
<p>Compare perpetual growth with an exit multiple applied to the final forecast year's EBITDA.</p>
<label class="line">Assumed multiple <span class="suffix"><input aria-label="Exit EBITDA multiple" type="number" id="multiple" min=".1" max="100" step=".5"><span>×</span></span></label>
<div id="exit"></div><small>Use a multiple supported by comparable companies. The starting value is illustrative.</small></section></div>
</div>
<div id="financials" class="page" hidden>
<section><div class="row"><h2>Forecast schedule</h2><button class="link" data-export="csv">Download CSV</button></div><p>USD millions. CapEx and incremental working capital are subtracted from operating cash flow.</p><div id="schedule"></div></section>
<section><div class="row"><h2>Historical financials</h2><button data-tool="load" class="link">Change company</button></div><p id="histText"></p><div id="history"></div><p id="citation"></p><div id="details"></div></section>
<section><h2>Inputs and sources</h2><p>Check each input against the filings and your investment thesis.</p><div id="audit"></div></section>
</div>
<div id="brief" class="page" hidden>
<section id="note"><div class="row"><h2>Investment research note</h2><div class="actions"><button data-export="md">Download note</button><button id="print">Print / PDF</button></div></div>
<p id="notetag"></p><div id="noteSummary"></div>
<div id="writing"></div>
<div id="noteFoot"></div><p class="noprint">Save a model file to keep your notes and assumptions together.</p>
</section>
</div>
<div class="mobileactions"><button class="link" data-tool="cost">WACC calculator</button><button class="link" data-tool="files">Save &amp; import</button><button class="link" data-tool="help">Model guide</button></div>
<footer><button data-tool="help">How it works</button><button data-tool="files">Save &amp; import</button><a href="https://github.com/29rithik/EquityLab" target="_blank" rel="noopener">View code</a></footer>
</main>
<dialog id="modal" aria-labelledby="dialogTitle">
<div class="row dialoghead"><h2 id="dialogTitle"></h2><button id="close" aria-label="Close">×</button></div>
<div id="body"></div><div class="dialogfoot"><p id="error" role="alert" hidden></p>
<div class="row"><small id="hint"></small><div class="actions"><button id="cancel">Cancel</button><button id="apply" class="primary">Apply</button></div></div></div>
</dialog>
<div id="toast" role="status" hidden></div>
<script>
const q = (id) => document.getElementById(id);
const icons = {
  all: '<rect x="3" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="3" width="7" height="7" rx="1.5"/><rect x="3" y="14" width="7" height="7" rx="1.5"/><rect x="14" y="14" width="7" height="7" rx="1.5"/>',
  finance: '<path d="M3 20h18M5 16v-4m5 4V8m5 8v-5m5 5V4"/>',
  analytics: '<path d="M10 3a9 9 0 1 0 11 11H10Z M14 2v8h8a9 9 0 0 0-8-8Z"/>',
  code: '<path d="m7 7-5 5 5 5m10-10 5 5-5 5M14 4l-4 16"/>',
  github:
    '<path d="M8 21v-3c-3 1-4-1-5-3m13 6v-4q0-1-1-2c4-.4 6-2 6-6 0-1-.4-2-1.5-3q.6-1.5-.2-4-2 0-4 1.5Q12 2.5 8 3.5 6 2 4 2q-.6 2 0 4C1 9 2 15 9 15q-1 1-1 2"/>',
  in: '<rect width="18" height="18" x="3" y="3" rx="3"/><path d="M7.5 11v6m0-10v.5M12 17v-6m0 2c1-3 5-3 5 0v4"/>',
  sun: '<circle cx="12" cy="12" r="4.6"/><path d="M12 2V0m10 12h2M12 22v2M2 12H0m5-7L3 3m16 16 2 2M5 19l-2 2M19 5l2-2"/>',
  moon: '<path d="M21 14a9.3 9.3 0 0 1-11-11 9.3 9.3 0 1 0 11 11Z"/>',
  download: '<path d="M12 3v12m-5-5 5 5 5-5M4 16v5h16v-5"/>',
  reset: '<path d="M3 10a9 9 0 1 1 1 7M3 4v6h6"/>',
  copy: '<rect x="8" y="8" width="12" height="13" rx="2"/><path d="M16 5q0-2-2-2H5q-2 0-2 2v9q0 2 2 2"/>',
  file: '<path d="M5 2h9l5 5v15H5ZM14 2v6h5M9 13h6M9 17h4"/>',
};
const glyph = (k) =>
  '<svg class="ico" viewBox="0 0 24 24" stroke-width="1.75" stroke="currentColor" stroke-linejoin="round" stroke-linecap="round" fill="none" aria-hidden="true">' +
  icons[k] +
  '</svg>';
const root = document.documentElement;
let night = true;
try {
  night = localStorage.getItem('rmMode') !== 'light';
} catch {}
function applyMode() {
  root.classList.toggle('light', !night);
  q('mode').innerHTML = glyph(night ? 'sun' : 'moon');
  q('mode').setAttribute('aria-label', night ? 'Use light theme' : 'Use dark theme');
  try {
    localStorage.setItem('rmMode', night ? 'dark' : 'light');
  } catch {}
}

/* FCFF in USD millions. Percentages are decimal fractions inside the model. */
const Model=(()=>{
  'use strict';
  const fields={
    revenue:['Base revenue','$M',0,1e10],revenue_growth:['Revenue growth','%',-99,200],operating_margin:['EBIT margin','%',0,100],
    tax_rate:['Tax rate','%',0,100],da_pct:['D&A / sales','%',0,100],capex_pct:['CapEx / sales','%',0,100],nwc_pct:['NWC / change in sales','%',0,100],
    wacc:['WACC','%',0,100],terminal_growth:['Terminal growth','%',-99,50],years:['Forecast years','years',1,20],
    cash:['Cash','$M',0,1e10],debt:['Debt','$M',0,1e10],other_claims:['Other claims','$M',0,1e10],diluted_shares:['Diluted shares','M',0,1e10]
  };
  const keys=Object.keys(fields), rate=k=>fields[k]?.[1]==='%';
  const fail=m=>{throw new Error(m)};
  function check(a){
    for(const k of keys){
      const [label,u,lo,hi]=fields[k],x=a[k];
      if(!Number.isFinite(x))fail('Enter '+label.toLowerCase()+'.');
      const n=x*(rate(k)?100:1);
      if(n<lo-1e-8||n>hi+1e-8)fail(label+' must be between '+lo+' and '+hi+' '+u+'.');
    }
    if(!Number.isInteger(a.years))fail('Enter a whole number of years.');
    if(!(a.revenue>0&&a.diluted_shares>0))fail('Revenue and diluted shares must be positive.');
    if(a.wacc<=0||a.wacc-a.terminal_growth<.0000001)fail('WACC must be positive and higher than terminal growth.');
  }
  function dcf(a){
    check(a);
    let prev=a.revenue,pv=0,rows=[];
    for(let year=1;year<=a.years;year++){
      const revenue=prev*(1+a.revenue_growth),ebit=revenue*a.operating_margin,nopat=ebit*(1-a.tax_rate),
        da=revenue*a.da_pct,capex=revenue*a.capex_pct,delta_nwc=(revenue-prev)*a.nwc_pct,
        fcff=nopat+da-capex-delta_nwc,pv_fcff=fcff/((1+a.wacc)**year);
      rows.push({year,revenue,ebit,nopat,da,capex,delta_nwc,fcff,pv_fcff});
      pv+=pv_fcff;prev=revenue;
    }
    const last=rows[rows.length-1],tv=last.fcff*(1+a.terminal_growth)/(a.wacc-a.terminal_growth),
      pvtv=tv/(1+a.wacc)**a.years,ev=pv+pvtv,equity=ev+a.cash-a.debt-a.other_claims;
    if(!isFinite(equity/a.diluted_shares))fail('These assumptions produce an invalid valuation.');
    return {rows,pv,tv,pvtv,ev,equity,fair:equity/a.diluted_shares,share:ev>0?pvtv/ev:null,ebitda:last.ebit+last.da,valid:last.fcff>0&&ev>0};
  }
  function reverse(a,price,key='revenue_growth'){
    if(!(price>0))return null;
    // Scan for multiple crossings before solving. Do not report ambiguous roots.
    const lo=key==='operating_margin'?0:-.5,hi=key==='operating_margin'?1:.5;
    const diff=x=>dcf({...a,[key]:x}).fair-price;
    let start=lo,da=diff(lo),matches=[];
    for(let i=1;i<=100;i++){
      const end=lo+(hi-lo)*i/100,db=diff(end);
      if(da===0)matches.push(start);
      if(da*db<0){
        let l=start,r=end;
        for(let n=0;n<60;n++){const m=(l+r)/2;if(diff(m)*da>0)l=m;else r=m}
        matches.push((l+r)/2);
      }
      start=end;da=db;
    }
    if(da===0)matches.push(hi);
    const x=matches[0];
    return matches.length===1&&dcf({...a,[key]:x}).valid?x:null;
  }
  function cost(v,tax){
    const [rf,beta,erp,kd,d]=v;
    if(v.length!==5||v.some(x=>!Number.isFinite(x))||rf<0||rf>50||beta<0||beta>6||erp<0||erp>50||kd<0||kd>100||d<0||d>100)fail('Check the rates, beta and debt weight.');
    const ke=(rf+beta*erp)/100,after=kd*(1-tax)/100;
    return {ke,after,w:ke*(1-d/100)+after*d/100};
  }
  function cases(a,scenario){
    return ['Bear','Base','Bull'].map((name,i)=>{
      const op=i===1?{}:scenario[i===0?'bear':'bull'];
      const x={...a,...op};
      try{const v=dcf(x);return {name,x,v,error:v.valid?'':'Nonpositive terminal cash flow or enterprise value.'}}
      catch(e){return {name,x,error:e.message}}
    });
  }
  const original={revenue:416161,revenue_growth:.065,operating_margin:.30,tax_rate:.21,da_pct:.03,capex_pct:.04,nwc_pct:.02,wacc:.09,terminal_growth:.025,cash:60000,debt:100000,other_claims:0,diluted_shares:15000,years:5};
  const gis={revenue:19486.6,revenue_growth:.015,operating_margin:.165,tax_rate:.21,da_pct:.0277,capex_pct:.0321,nwc_pct:.03,wacc:.075,terminal_growth:.01,cash:363.9,debt:14878.6,other_claims:12,diluted_shares:557.5,years:5};
  function spreads(a){
    return {bear:{revenue_growth:Math.max(-.99,a.revenue_growth-.03),operating_margin:Math.max(0,a.operating_margin-.02)},
      bull:{revenue_growth:Math.min(2,a.revenue_growth+.03),operating_margin:Math.min(1,a.operating_margin+.02)},weights:[25,50,25]};
  }
  const source='https://investors.generalmills.com/press-releases/press-release-details/2025/General-Mills-Reports-Fiscal-2025-Fourth-quarter-and-Full-year-Results-and-Provides-Fiscal-2026-Outlook/default.aspx';
  const example=()=>({
    name:'General Mills',ticker:'GIS',year:2025,type:'case',a:{...gis},price:45,priceNote:'Hypothetical',sc:spreads(gis),exit:10,
    notes:['','',''],cap:[4,0.8,5,5,35],origins:{revenue:'FY 2025 sales',cash:'FY 2025 cash',debt:'Notes + current and long-term debt',other_claims:'Noncontrolling interests',diluted_shares:'FY weighted average',da_pct:'FY ratio, rounded',capex_pct:'FY ratio, rounded'},
    history:[[2025,19486.6,3304.8,2295.2,539,625.3,363.9,14878.6,557.5],[2024,19857.2,3431.7,2496.6,552.7,774.1,418,12930.1,579.5],[2023,20094.2,3433.8,2593.9,null,null,null,null,601.2]]
  });
  return {dcf,check,cost,cases,fields,rate,keys,fail,example,reverse,spreads,source,original};
})();

'use strict';
const SERVER=true;
Object.assign(icons,{
 search:'<circle cx="10" cy="10" r="7"/><path d="m15 15 6 6"/>',
 calc:'<rect x="4" y="2" width="16" height="20" rx="3"/><path d="M8 6h8m-8 5h1m3 0h1m3 0h.2M8 15h1m3 0h1m3 0v3m-8 1h1m3 0h1"/>',
 tune:'<path d="M4 6h7m4 0h5M4 12h2m4 0h10M4 18h9m4 0h3"/><circle cx="13" cy="6" r="2"/><circle cx="8" cy="12" r="2"/><circle cx="15" cy="18" r="2"/>',
 target:'<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><path d="m12 12 9-9"/>',
 folder:'<path d="M3 18V5q0-2 2-2h5l2 3h7q2 0 2 2v10q0 2-2 2H5q-2 0-2-2ZM3 10h18"/>',
 pencil:'<path d="m4 16 12-12q2-2 4 0t0 4L8 20l-5 1Zm11-11 4 4"/>'
});
const all=s=>[...document.querySelectorAll(s)],put=(k,t)=>q(k).textContent=t,html=(k,s)=>q(k).innerHTML=s;
const esc=s=>String(s??'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;').replaceAll("'",'&#39;');
all('[data-icon]').forEach(el=>el.innerHTML=glyph(el.dataset.icon));
applyMode();q('mode').onclick=()=>{night=!night;applyMode()};
const {dcf,check,cost,cases,fields,rate,keys,fail,example,reverse,spreads,source,original}=Model;
const f=(v,n=2)=>Number(v).toLocaleString('en-US',{minimumFractionDigits:n,maximumFractionDigits:n});
const pct=(v,n=2)=>v==null?'—':f(100*v,n)+'%', diff=v=>(v>0?'+':'')+pct(v);
const dollar=(v,n=2)=>Number.isFinite(v)?(v<0?'−':'')+'$'+f(Math.abs(v),n):'—';
const million=(v,n=1)=>Math.abs(v)>=1e6?dollar(v/1e6,2)+'T':Math.abs(v)>=1000?dollar(v/1000,2)+'B':dollar(v,n)+'M';
const clean=v=>Number.isFinite(v)?+v.toFixed(6):'',input=(k,v)=>clean(v*(rate(k)?100:1)),sign=v=>v<0?'neg':v>0?'pos':'';
const textNum=(id,label)=>{const str=q(id).value.trim(),v=Number(str);if(!str||!isFinite(v))fail('Enter '+label+'.');return v};
const sf=(label,num,unit,n='',attr='')=>'<label class="line">'+label+'<span class="suffix"><input type="number" step="any" inputmode="decimal" value="'+num+'" id="'+n+'" '+attr+'><span>'+unit+'</span></span></label>';
const fact=(l,r,b=false)=>'<div class="fact'+(b?' total':'')+'"><span>'+l+'</span><b>'+r+'</b></div>';
const link=(url,name)=>'<a href="'+esc(url)+'" target="_blank" rel="noreferrer">'+esc(name)+' ↗</a>';
const tab=(heads,rows)=>'<div class="scroller" tabindex="0"><table><thead><tr>'+heads.map(x=>'<th>'+esc(x)+'</th>').join('')+'</tr></thead><tbody>'+rows.map(r=>'<tr>'+r.map(x=>'<td>'+esc(x)+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>';
const clone=x=>JSON.parse(JSON.stringify(x));
const driverKeys=['revenue_growth','operating_margin','wacc','terminal_growth'],ranges=[[-5,10],[5,30],[4,14],[-1,5]];
const series=['year','revenue','ebit','nopat','da','capex','delta_nwc','fcff','pv_fcff'];
const headers=['Year','Revenue','EBIT','NOPAT','D&A','CapEx','ΔNWC','FCFF','PV of FCFF'];
const histCols=['FY','Sales','EBIT','Net income','D&A','CapEx','Cash','Debt','Shares (M)'];
const noteTitles=['Investment thesis','Catalysts to watch','Risks and disconfirming evidence'];
const notePrompts=['Where does your view differ from the growth or margin implied by the price?','Which earnings release, pricing decision or cost change could resolve that gap?','What result would make you revise the model?'];
let s=example(),baseline=clone(s),v,rev,margin,scenario,weighted=null,view='overview',dirty=false,toastTimer,tool='',generation=0;
function toast(t){put('toast',t);q('toast').hidden=false;clearTimeout(toastTimer);toastTimer=setTimeout(()=>q('toast').hidden=true,3800)}
function go(name,scroll=true){
  view=name;
  all('.page').forEach(e=>e.hidden=e.id!==view);
  all('.tabs button').forEach(b=>{b.classList.toggle('active',b.dataset.view===view);b.setAttribute('aria-pressed',b.dataset.view===view)});
  if(scroll)window.scrollTo(0,0);
}
function resetState(next){
  check(next.a);s=next;baseline=clone(s);dirty=false;
  q('series').value='fcff';buildCases();buildNotes();go('overview');draw();
}
function setBase(patch){
  const a={...s.a,...patch};
  check(a);
  for(const k of Object.keys(patch))if(a[k]!==s.a[k])s.origins[k]='Analyst edit';
  s.a=a;dirty=true;draw();
}
function buildDrivers(){
 html('drivers',driverKeys.map((k,i)=>'<div>'+sf(fields[k][0],0,'%','n'+k,'aria-label="'+fields[k][0]+' percent"')+'<input type="range" step=".05" aria-label="'+fields[k][0]+' slider" id="r'+k+'"></div>').join(''));
 driverKeys.forEach(k=>{
   const slider=q('r'+k),num=q('n'+k);
   slider.oninput=()=>{try{setBase({[k]:+slider.value/100})}catch(e){syncDrivers();toast(e.message)}};
   num.onchange=()=>{try{setBase({[k]:textNum('n'+k,fields[k][0])/100})}catch(e){syncDrivers();toast(e.message)}};
   num.onkeydown=e=>{if(e.key==='Enter')num.blur()};
 });
}
function syncDrivers(){
  driverKeys.forEach((k,i)=>{
    const el=q('r'+k),x=input(k,s.a[k]);let [l,h]=ranges[i];
    if(k==='terminal_growth')h=Math.min(h,Math.floor(input('wacc',s.a.wacc)*20-.000001)/20);
    if(k==='wacc')l=Math.max(l,Math.ceil(input('terminal_growth',s.a.terminal_growth)*20+.000001)/20);
    l=Math.min(x,l);h=Math.max(h,x);
    if(k==='wacc'&&x>=h&&l===h)h=Math.min(100,x+5);
    if(k==='terminal_growth'&&x<=l&&l===h)l=Math.max(-99,x-5);
    el.min=l;el.max=h;el.value=x;el.style.setProperty('--stop',100*(x-l)/(h-l||1)+'%');
    q('n'+k).value=x;
  });
}
q('undo').onclick=()=>{
  for(const k of driverKeys){s.a[k]=baseline.a[k];s.origins[k]=baseline.origins[k]||'Model assumption'}
  draw();toast('Four drivers reset to the loaded model.');
};
function chart(){
  const key=q('series').value,vals=v.rows.map(r=>r[key]),n=vals.length;
  const W=Math.max(436,n*43+52),H=220,L=58,T=23,B=188,step=(W-L-5)/n,bw=Math.min(54,step*.61);
  const lo=Math.min(0,...vals),hi=Math.max(0,...vals),span=hi-lo||1;
  const y=x=>T+(hi-x)*(B-T)/span,fmt=v=>Math.abs(v)>=1e6?f(v/1e6,1)+'T':Math.abs(v)>=10000?f(v/1000,1)+'B':f(v,Math.abs(v)<10&&v!==0?1:0);
  const label=(x,z,t,anchor='middle',color='var(--sub)',size=12)=>'<text x="'+x+'" y="'+z+'" text-anchor="'+anchor+'" font-family="Plex,monospace" font-size="'+size+'" fill="'+color+'">'+t+'</text>';
  let g='';
  for(let i=0;i<5;i++){
    const yy=T+(B-T)*i/4;
    g+='<path stroke="var(--line)" stroke-dasharray="4 4" d="M'+L+' '+yy+'H'+W+'"/>'+label(L-9,yy+4,fmt(hi-span*i/4),'end');
  }
  g+='<path stroke="var(--high)" d="M'+L+' '+y(0)+'H'+W+'"/>';
  vals.forEach((value,i)=>{
    const x=L+step*(i+.5),yr=yearLabel(i);
    g+='<g><title>'+yr+' · '+dollar(value,2)+'M</title><rect x="'+(x-bw/2)+'" y="'+Math.min(y(0),y(value))+'" width="'+bw+'" height="'+Math.abs(y(value)-y(0))+'" rx="4" fill="'+(value>=0?'var(--accent)':'var(--neg)')+'" opacity="'+(.48+.52*(i+1)/n)+'"/></g>';
    if(n<=7)g+=label(x,Math.min(y(value),y(0))-8,fmt(value),'middle','var(--ink)',12);
    g+=label(x,211,yr,'middle','var(--sub)',n>7?10:12);
  });
  html('chart','<svg viewBox="0 0 '+W+' '+H+'" style="min-width:'+Math.max(255,W-190)+'px" aria-hidden="true">'+g+'</svg>');
  q('chart').setAttribute('aria-label',headers[series.indexOf(key)]+' in millions. '+vals.map((n,i)=>yearLabel(i)+' '+f(n)).join(', '));
  const end=vals[n-1],cagr=n>1&&end>0&&vals[0]>0?Math.pow(end/vals[0],1/(n-1))-1:null;
  html('trend','<span>'+million(vals[0])+' → '+million(end)+'</span><span class="'+sign(cagr)+'">'+(cagr==null?n+'Y forecast':diff(cagr)+' CAGR')+'</span>');
}
function yearLabel(i){return s.year?(s.year+i+1)+'E':'Y'+(i+1)}
q('series').onchange=chart;
function matrix(a){
 const d=[-2,-1,0,1,2];return d.map(i=>d.map(j=>{
  const w=a.wacc+j*.005,g=a.terminal_growth+i*.005;
  try{const r=dcf({...a,wacc:w,terminal_growth:g});return {g,w,p:r.valid?r.fair:null}}catch{return {g,w,p:null}}
 }));
}
function sensitivity(){
 const grid=matrix(s.a),val=grid.flat().map(x=>x.p).filter(Number.isFinite),center=v.fair;
 const scale=Math.max(1,...val.map(p=>Math.abs(p-center)));
 html('grid','<table><thead><tr><th>g / WACC</th>'+grid[0].map(x=>'<th>'+pct(x.w,2)+'</th>').join('')+'</tr></thead><tbody>'+grid.map((r,i)=>'<tr><th>'+pct(r[0].g,2)+'</th>'+r.map(({g,w,p},j)=>'<td>'+(p==null?'—':'<button aria-label="WACC '+pct(w)+' and growth '+pct(g)+', '+dollar(p)+' per share" data-w="'+w+'" data-g="'+g+'" aria-pressed="'+(i===2&&j===2)+'" style="--c:var('+(p<center?'--neg':'--pos')+');--s:'+(8+28*Math.abs(p-center)/scale)+'%">'+f(p,Math.abs(p)>999?0:2)+'</button>')+'</td>').join('')+'</tr>').join('')+'</tbody></table>');
}
q('grid').onclick=e=>{const b=e.target.closest('[data-w]');if(b){setBase({wacc:+b.dataset.w,terminal_growth:+b.dataset.g});toast('Applied '+pct(s.a.wacc)+' WACC and '+pct(s.a.terminal_growth)+' terminal growth.')}};
function buildCases(){
 html('casegrid',['Bear','Base','Bull'].map((name,i)=>'<div class="sc"><h3>'+name+'</h3><strong id="case'+i+'"></strong><small id="return'+i+'"></small>'+['revenue_growth','operating_margin'].map((k,j)=>{
    const x=i===1?s.a:s.sc[i?'bull':'bear'];
    return sf(['Sales growth','EBIT margin'][j],input(k,x[k]),'%','case'+i+k,'aria-label="'+name+' '+fields[k][0]+'" '+(i===1?'readonly':''));
  }).join('')+sf('Probability',s.sc.weights[i],'%','wt'+i,'aria-label="'+name+' probability"')+'</div>').join(''));
 q('multiple').value=s.exit;
}
q('casegrid').onchange=()=>{
  try{
    const next={weights:[0,1,2].map(i=>textNum('wt'+i,'a probability'))};
    if(next.weights.some(n=>n<0||n>100))fail('Each probability must be between 0 and 100%.');
    for(const i of [0,2]){
      const p={revenue_growth:textNum('case'+i+'revenue_growth','sales growth')/100,operating_margin:textNum('case'+i+'operating_margin','EBIT margin')/100};
      check({...s.a,...p});next[i?'bull':'bear']=p;
    }
    s.sc=next;dirty=true;draw();
  }catch(e){toast(e.message);buildCases();draw()}
};
q('resetCases').onclick=()=>{s.sc=spreads(s.a);buildCases();dirty=true;draw()};
function renderCases(){
  scenario=cases(s.a,s.sc);
  for(const k of ['revenue_growth','operating_margin'])q('case1'+k).value=input(k,s.a[k]);
  scenario.forEach((c,i)=>{
    put('case'+i,c.error?'Review':dollar(c.v.fair));
    put('return'+i,c.error||(s.price?diff(c.v.fair/s.price-1)+' vs. price':'No price set'));
    q('return'+i).className=c.error?'warn':s.price?sign(c.v.fair-s.price):'';
  });
  const total=s.sc.weights.reduce((a,b)=>a+b,0);
  weighted=null;
  if(Math.abs(total-100)>1e-6)put('blend','Probabilities total '+f(total,1)+'%. Set them to 100% to calculate a weighted value.');
  else if(scenario.some(x=>x.error))put('blend','Review the highlighted cases before weighting them.');
  else{
    weighted=scenario.reduce((p,c,i)=>p+c.v.fair*s.sc.weights[i]/100,0);
    const odd=scenario[0].v.fair>v.fair||scenario[2].v.fair<v.fair;
    html('blend','Probability-weighted fair value &nbsp; <b>'+dollar(weighted)+'</b>'+(s.price?' &nbsp; · &nbsp; '+diff(weighted/s.price-1)+' vs. price':'')+(odd?'<br>Check the order of your cases. The base valuation is outside the expected range.':''));
  }
  put('reverseText',s.price?'What would justify '+dollar(s.price)+' per share over '+s.a.years+' years?':'Enter a reference price to solve for the growth or margin it implies.');
  html('reverse',fact('Modeled growth',pct(s.a.revenue_growth))+fact('Implied sales growth',rev==null?'—':pct(rev),true)+fact('Modeled margin',pct(s.a.operating_margin))+fact('Implied EBIT margin',margin==null?'—':pct(margin),true)+(s.price&&(rev==null||margin==null)?'<small>No unique solution found in the search interval for the blank result.</small>':''));
  exitCheck();
}
function exitCheck(){
 const a=s.a,t=v.ebitda*s.exit/(1+a.wacc)**a.years,e=(v.pv+t+a.cash-a.debt-a.other_claims)/a.diluted_shares;
 html('exit',v.ebitda>0?fact('Final EBITDA',million(v.ebitda))+fact('Implied by perpetual growth',v.valid?f(v.tv/v.ebitda)+'×':'—')+fact('Multiple-based value',dollar(e),true)+fact('Difference per share',v.valid?dollar(e-v.fair):'—'):'EBITDA must be positive.');
}
q('multiple').onchange=()=>{const x=+q('multiple').value;if(x>=.1&&x<=100){s.exit=x;dirty=true;exitCheck()}else{toast('Enter a multiple between 0.1 and 100.');q('multiple').value=s.exit}};
function financials(){
 html('schedule',tab(headers,v.rows.map((r,i)=>series.map(k=>k==='year'?yearLabel(i):f(r[k],1)))));
 put('histText',s.history.length?'USD and share counts in millions. A dash indicates a value outside the selected data.':'This model has no historical snapshot.');
 html('history',s.history.length?tab(histCols,s.history.map(line=>line.map((val,i)=>val==null?'—':i?f(val,1):val))):'');
 html('citation',s.type==='case'?link(source,'General Mills annual results')+' · May 25, 2025. Debt includes $677.0M notes payable, $1,528.4M current maturities and $12,673.2M long-term debt. Shares are a weighted-average proxy.':s.cik?link('https://data.sec.gov/api/xbrl/companyfacts/CIK'+s.cik.padStart(10,'0')+'.json','SEC Company Facts')+' · Check reported amounts, debt coverage and share count against the 10-K.':'User-entered or illustrative inputs.');
 html('details',s.sources?.length?'<details><summary>Filing details and historical estimates</summary>'+tab(['Item','Source or method'],s.sources)+'</details>':'');
 html('audit',tab(['Assumption','Model input','Basis'],keys.map(k=>[fields[k][0],rate(k)?pct(s.a[k]):k==='years'?s.a[k]:f(s.a[k])+' '+fields[k][1],s.origins[k]||'Illustrative assumption'])));
}
function buildNotes(){
 html('writing',noteTitles.map((title,i)=>'<label>'+title+'<textarea maxlength="2500" id="note'+i+'" placeholder="'+esc(notePrompts[i])+'"></textarea><span class="printOnly" id="printed'+i+'"></span></label>').join(''));
 s.notes.forEach((t,i)=>{const el=q('note'+i);el.value=t;put('printed'+i,t);el.oninput=()=>{s.notes[i]=el.value;put('printed'+i,el.value);dirty=true}});
}
function note(){
 put('notetag',s.name+' ('+s.ticker+') · '+q('context').textContent+' · '+q('pnote').textContent);
 html('noteSummary',scenario.map(c=>'<div><small>'+c.name+'</small><b>'+(c.error?'Review':dollar(c.v.fair))+'</b></div>').join(''));
 put('noteFoot','Assumptions include '+pct(s.a.revenue_growth)+' sales growth, '+pct(s.a.operating_margin)+' EBIT margin, '+pct(s.a.wacc)+' WACC and '+pct(s.a.terminal_growth)+' terminal growth. '+q('take').textContent+' '+(s.type==='case'?'Financials from General Mills FY2025 annual results. ':'')+'Review assumptions before using this analysis.');
}
function draw(){
 const a=s.a;v=dcf(a);
 rev=reverse(a,s.price);margin=reverse(a,s.price,'operating_margin');
 put('name',s.name);put('ticker',s.ticker);
 put('context',({case:'FY 2025 case study',sec:'SEC annual data · FY '+s.year,manual:s.year?'Analyst inputs · FY '+s.year:'Analyst inputs',demo:'Illustrative model'}[s.type]||'Saved model')+'  ·  '+a.years+'-year FCFF model  ·  USD');
 put('lcd',v.valid&&Math.abs(v.fair)<10000?f(v.fair).replaceAll(',',''):'DCF');
 put('fair',v.valid?dollar(v.fair):'Review');put('modeltag','Base case · '+pct(a.wacc,2)+' WACC');
 html('price',(s.price?dollar(s.price):'Add price')+glyph('pencil'));put('pnote',s.price?s.priceNote:'Optional input');
 const u=s.price&&v.valid?v.fair/s.price-1:null;
 put('direction',u<0?'Implied downside':'Implied upside');
 put('up',u==null?'—':diff(u));q('up').className=sign(u);
 put('gap',u==null?'Price comparison':dollar(Math.abs(v.fair-s.price))+(u<0?' below price':u>0?' above price':' difference'));
 put('ev',v.valid?million(v.ev):'—');put('tv',v.valid?pct(v.share,1)+' terminal value':'Review cash flow');
 const warnings=[];
 if(!v.valid)warnings.push('Terminal cash flow and enterprise value must be positive. Revisit the margin and reinvestment inputs.');
 else if(v.equity<=0)warnings.push('Net claims absorb enterprise value. A negative residual is not a tradable share price.');
 if(v.valid&&v.share>.8)warnings.push('Over 80% of enterprise value comes from the terminal period. Check the sensitivity table.');
 if(a.wacc-a.terminal_growth<.015)warnings.push('The small WACC and growth spread makes this estimate especially sensitive.');
 if(s.type==='sec')warnings.push('SEC figures are historical. Review debt, diluted shares and the assumptions under Financials.');
 q('alert').hidden=!warnings.length;put('alert',warnings.join(' '));
 let msg='Enter a comparison price to solve for the annual sales growth or EBIT margin it would require.';
 if(s.price)msg=rev==null?'No unique growth solution found between −50% and 50%. Check the reference price and operating assumptions.':'At '+dollar(s.price)+' a share, the model implies '+pct(rev)+' annual sales growth versus '+pct(a.revenue_growth)+' in the base case, holding the other assumptions fixed.';
 put('take',msg);syncDrivers();chart();sensitivity();
 html('bridge',[['PV of forecast FCFF',v.pv],['PV of terminal value',v.valid?v.pvtv:null],['Enterprise value',v.valid?v.ev:null],['Add cash',a.cash],['Subtract debt',-a.debt],['Subtract other claims',-a.other_claims],['Common equity',v.valid?v.equity:null]].map(([l,r],i)=>fact(l,r==null?'—':dollar(r,1),i===2||i===6)).join('')+fact('Diluted shares (M)',f(a.diluted_shares,1)));
 renderCases();financials();note();
}

const dlg=q('modal');
function error(m=''){put('error',m);q('error').hidden=!m}
function openDialog(id,title,content,action='',hint=''){
  generation++;tool=id;error();put('dialogTitle',title);html('body',content);q('apply').hidden=!action;
  put('apply',action);put('cancel',action?'Cancel':'Done');put('hint',hint);
  if(!dlg.open)dlg.showModal();dlg.scrollTop=0;
}
function closeDialog(){generation++;dlg.close();tool='';html('body','')}
q('close').onclick=q('cancel').onclick=closeDialog;dlg.oncancel=e=>{e.preventDefault();closeDialog()};
function baseModel(type){
 const m=example();
 Object.assign(m,{name:type==='demo'?'Illustrative model':'',ticker:type==='demo'?'DEMO':'',year:null,type,price:null,priceNote:'User input',origins:{},history:[]});
 m.a=type==='demo'?{...original}:{revenue:null,revenue_growth:.03,operating_margin:.15,tax_rate:.21,da_pct:.03,capex_pct:.04,nwc_pct:.02,wacc:.09,terminal_growth:.025,cash:null,debt:null,other_claims:0,diluted_shares:null,years:5};
 m.sc=spreads(m.a);
 if(type==='demo'){
   m.sc.bear={revenue_growth:.02,operating_margin:.25};
   m.sc.bull={revenue_growth:.10,operating_margin:.34};
 }
 return m;
}
function replaceModel(next){
 check(next.a);
 if(dirty&&!window.confirm('Replace this model and its notes? Save a JSON copy first if you want to keep your changes.'))return;
 closeDialog();resetState(next);toast('Loaded '+next.name);
}
const label=(id,title,value='',attr='')=>'<label>'+title+'<input id="'+id+'" value="'+esc(value??'')+'" '+attr+' autocomplete="off"></label>';
const groups=[['Operating assumptions',['revenue','revenue_growth','operating_margin','tax_rate','da_pct','capex_pct','nwc_pct']],['Discounting',['wacc','terminal_growth','years']],['Equity bridge',['cash','debt','other_claims','diluted_shares']]];
let staged;
function edit(next=null){
 staged=next?clone(next):null;
 const m=staged||s,custom=m.type==='manual';
 let head=custom?'<h3>Company</h3><div class="formgrid">'+label('co','Company',m.name,'maxlength="70"')+label('sym','Ticker',m.ticker,'maxlength="16"')+label('year','Base year',m.year,'type="number" placeholder="Optional"')+'</div>':'<p>'+esc(m.name)+' · '+esc(m.ticker)+' · USD millions and millions of shares.</p>';
 if(m.type==='sec')head+='<p>Check debt and diluted shares against the filing. Blank inputs need your figures. Historical ratios are starting points. Review every assumption before applying.</p>';
 if(custom)head+='<p>Amounts and shares in millions. Enter 9 for 9%. The initial ratios are placeholders.</p>';
 const controls=groups.map(([name,ks])=>'<h3>'+name+'</h3><div class="formgrid">'+ks.map(k=>{
   const [lbl,u]=fields[k];return '<label>'+lbl+'<span class="suffix"><input type="number" step="any" aria-label="'+lbl+'" id="a_'+k+'" value="'+(m.a[k]==null?'':input(k,m.a[k]))+'"><span>'+u+'</span></span>'+(m.type==='sec'||m.a[k]==null?'<small>'+esc(m.a[k]==null?'Required':m.origins[k]||'Review assumption')+'</small>':'')+'</label>';
 }).join('')+'</div>').join('');
 openDialog('edit',next?'Review company inputs':'Model assumptions',head+controls+'<h3>Share price</h3><div class="formgrid duo">'+label('ref','Reference price ($)',m.price,'type="number" step="any" placeholder="Optional"')+label('pdate','Source or date',m.priceNote,'maxlength="48"')+'</div>','Apply model','Percentages use 9 for 9%. Years range from 1 to 20.');
}
function priceChanges(m){
 const price=q('ref').value.trim()===''?null:textNum('ref','a price');
 if(price!==null&&(price<=0||price>1e9))fail('Enter a positive price or clear the field.');
 let tag=q('pdate').value.trim().slice(0,48);
 if(price!==m.price&&tag===m.priceNote&&tag!=='Hypothetical')tag='User input';
 return {price,priceNote:tag||'User input'};
}
function commitEdit(){
 const m=clone(staged||s);
 if(m.type==='manual'){
   m.ticker=q('sym').value.trim().toUpperCase();m.name=q('co').value.trim();m.year=q('year').value?+q('year').value:null;
   if(!m.name||!/^[A-Z0-9.-]{1,16}$/.test(m.ticker))fail('Enter a company name and ticker.');
   if(m.year!=null&&(!Number.isInteger(m.year)||m.year<1900||m.year>2200))fail('Check your fiscal year.');
 }
 for(const k of keys){
   const n=textNum('a_'+k,fields[k][0]);
   if(m.a[k]===null||input(k,m.a[k])!==n){m.a[k]=n/(rate(k)?100:1);m.origins[k]='Analyst edit'}
 }
 if(!staged&&m.a.tax_rate!==s.a.tax_rate&&m.origins.wacc==='WACC calculator')m.a.wacc=cost(m.cap,m.a.tax_rate).w;
 check(m.a);Object.assign(m,priceChanges(m));
 if(staged){m.sc=spreads(m.a);replaceModel(m)}
 else{s=m;dirty=true;closeDialog();draw();toast('Model updated.')}
}
function priceDialog(){
 openDialog('price','Reference price','<p>Use a price consistent with the valuation date. The app does not retrieve market quotes.</p><div class="formgrid duo">'+label('ref','Price per share ($)',s.price,'type="number" step="any"')+label('pdate','Source or date',s.priceNote,'maxlength="48"')+'</div>','Update price','Clear the price to remove the comparison.');
}
const costNames=['Risk-free rate (%)','Equity beta','Equity risk premium (%)','Pre-tax cost of debt (%)','Debt / total capital (%)'];
function capValues(){return s.cap.map((_,i)=>textNum('c'+i,costNames[i]))}
function previewCost(){
 try{const cap=capValues(),r=cost(cap,s.a.tax_rate);
 html('capOut',fact('Cost of equity',pct(r.ke))+fact('After-tax debt cost',pct(r.after))+fact('Equity weight',pct(1-cap[4]/100))+fact('Calculated WACC',pct(r.w),true));error()
 }catch(e){html('capOut','');error(e.message)}
}
function calculator(){
 openDialog('cost','WACC calculator','<p>Use market-value capital weights and a debt cost appropriate for the company. The starting inputs are examples. The model tax rate is '+pct(s.a.tax_rate)+'.</p><div class="formgrid duo">'+s.cap.map((x,i)=>label('c'+i,costNames[i],x,'type="number" step="any"')).join('')+'</div><div class="inset" id="capOut"></div><p>Cost of equity = risk-free rate + beta × equity risk premium. WACC weights this rate and the after-tax cost of debt by their shares of total capital.</p>','Use WACC','Updates the discount rate for all three cases.');
 for(let i=0;i<5;i++)q('c'+i).oninput=previewCost;previewCost();
}
function fileInput(){return '<label class="label">Open model JSON<input type="file" id="modelFile" accept="application/json,.json"></label>'}
function load(){
 openDialog('load','Load company',(SERVER?'<h3>SEC financials</h3><p>Look up a U.S. operating company with annual US GAAP filings.</p><div class="row"><input style="flex:1" id="query" aria-label="Ticker or company" placeholder="Ticker or company name" maxlength="100"><button id="lookup" class="btn">Find company</button></div><p id="status" role="status"></p>':'<p>This edition runs in your browser. For a new ticker, enter financials or import a saved model. The Python edition also supports automatic SEC lookup.</p>')+
  '<h3>Start a valuation</h3><div class="actions"><button data-tool="new" class="primary">Enter a company</button><button id="gis">General Mills case</button><button id="demo">Original demo</button></div><h3>Import</h3>'+fileInput()+'<p>Accepts saved EquityLab cases, original DCF model JSON and SEC Company Facts JSON files.</p><details><summary>Get a company’s SEC financials</summary><p>Find the company’s CIK in '+link('https://www.sec.gov/edgar/search/','EDGAR')+'. Enter the number here, open the data file and save it as JSON. Use the file picker above.</p><div class="row"><input id="cik" aria-label="SEC CIK" maxlength="10" inputmode="numeric" placeholder="CIK, e.g. 40704"><a hidden id="secFile" target="_blank" rel="noopener">Open SEC JSON</a></div></details>');
 q('gis').onclick=()=>replaceModel(example());q('demo').onclick=()=>replaceModel(baseModel('demo'));
 q('modelFile').onchange=openFile;
 q('cik').oninput=()=>{const t=q('cik').value.trim();q('secFile').hidden=!/^[0-9]{1,10}$/.test(t);if(!q('secFile').hidden)q('secFile').href='https://data.sec.gov/api/xbrl/companyfacts/CIK'+t.padStart(10,'0')+'.json'};
 if(SERVER){q('lookup').onclick=lookup;q('query').onkeydown=e=>{if(e.key==='Enter')lookup()}}
}
function files(){
 openDialog('files','Save & import','<p>Use JSON to reopen a complete valuation with your research notes, cases and assumptions. Save a copy before refreshing. Your company inputs stay in this session.</p><div class="actions"><button class="primary" data-export="json">Save model JSON</button><button data-export="xlsx">Excel model</button><button data-export="csv">Forecast CSV</button><button data-export="md">Research note</button></div><h3>Restore a case</h3>'+fileInput()+'<p>Keep private models and research notes off public repositories.</p>');q('modelFile').onchange=openFile;
}
function help(){
 openDialog('help','Model guide','<h3>Start with the business</h3><p>Open Financials to check the base year. Set your forecast assumptions and a reference price. Change the four sliders to see which assumptions matter. Reset restores those drivers to their values when you loaded the company.</p><h3>Cash flow to shareholders’ equity</h3><p>Revenue grows at a constant annual rate. EBIT equals revenue × operating margin. NOPAT equals EBIT × (1 − tax rate). FCFF equals NOPAT + D&A − CapEx − change in working capital. Incremental working capital equals the change in sales × the NWC ratio.</p><p>Each year’s cash flow is discounted at year-end using WACC. Terminal value equals final FCFF × (1 + g) ÷ (WACC − g). Add the discounted forecast and terminal values to find enterprise value. Add cash, subtract debt and other claims, then divide by diluted shares.</p><h3>Pressure-test a view</h3><p>The sensitivity table changes WACC and terminal growth in steps of 0.5 percentage points. A dash marks an invalid combination. Scenario probabilities must sum to 100%. Reverse DCF searches for annual growth between −50% and 50% or margin between 0% and 100%. Each solve holds the remaining assumptions constant.</p><h3>Limitations</h3><p>For operating companies with sustainable positive cash flow. Banks, insurers, REITs, cyclical losses and large divestitures generally require a different approach or normalized inputs. Review debt, pensions, investments, minority interests and share dilution. The case does not adjust for later events. Reference prices are manual. This is an educational model.</p><p>'+link(source,'FY2025 case source')+' · '+link('https://www.sec.gov/search-filings/edgar-application-programming-interfaces','SEC data')+' · '+link('https://pages.stern.nyu.edu/~adamodar/New_Home_Page/lectures/fcff.html','Valuation background')+'</p>');
}
const tools={edit:()=>edit(),new:()=>edit(baseModel('manual')),load,cost:calculator,files,price:priceDialog,help};
q('apply').onclick=()=>{
 try{
   if(tool==='edit')return commitEdit();
   if(tool==='price'){Object.assign(s,priceChanges(s));dirty=true}
   if(tool==='cost'){const cap=capValues(),r=cost(cap,s.a.tax_rate);check({...s.a,wacc:r.w});s.cap=cap;s.a.wacc=r.w;s.origins.wacc='WACC calculator';dirty=true}
   closeDialog();draw();
 }catch(e){error(e.message)}
};
document.addEventListener('click',e=>{
 const b=e.target.closest('[data-view],[data-tool],[data-export]');if(!b)return;
 e.preventDefault();
 try{if(b.dataset.view)go(b.dataset.view);else if(b.dataset.tool)tools[b.dataset.tool]();else exportFile(b.dataset.export)}
 catch(err){dlg.open?error(err.message):toast(err.message)}
});
q('print').onclick=()=>window.print();
function download(text,type,ext){
 const url=URL.createObjectURL(new Blob([text],{type})),a=document.createElement('a');
 a.href=url;a.download=s.ticker.replace(/[^a-zA-Z0-9_.-]/g,'_')+'-EquityLab.'+ext;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2500);
}
function exportFile(format){
 if(format==='json')return download(JSON.stringify({equitylab:3,state:s},null,2),'application/json','json');
 if(format==='csv')return download([headers.join(','),...v.rows.map(r=>series.map(k=>r[k]).join(','))].join('\r\n'),'text/csv','csv');
 if(format==='md')return download(['# '+s.name+' ('+s.ticker+')',q('context').textContent,'Base value per share '+q('fair').textContent+' | Reference price '+dollar(s.price)+' ('+s.priceNote+') | Implied change '+q('up').textContent,...scenario.map((c,i)=>'- '+c.name+' ('+s.sc.weights[i]+'%)  '+(c.error?'Review assumptions':dollar(c.v.fair))),'Weighted value '+dollar(weighted),q('noteFoot').textContent,...s.notes.map((n,i)=>'## '+noteTitles[i]+'\n\n'+(n||'Open question')),q('alert').textContent,s.type==='case'?source:q('citation').querySelector('a')?.href||'Analyst inputs'].join('\n\n'),'text/markdown','md');
 if(!v.valid)fail('Resolve terminal cash flow before exporting Excel.');
 return download(workbook(s,v,scenario,weighted,rev,margin),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','xlsx');
}

const tags={"revenue": ["RevenueFromContractWithCustomerExcludingAssessedTax", "SalesRevenueNet", "Revenues", "RevenueFromContractWithCustomerIncludingAssessedTax", "SalesRevenueGoodsNet"], "operating_income": ["OperatingIncomeLoss"], "net_income": ["NetIncomeLoss"], "da": ["DepreciationDepletionAndAmortization", "DepreciationDepletionAndAmortizationPropertyPlantAndEquipment", "DepreciationAmortizationAndAccretionNet", "DepreciationAndAmortization"], "capex": ["PaymentsToAcquirePropertyPlantAndEquipment", "PaymentsForAdditionsToPropertyPlantAndEquipment", "PaymentsToAcquireProductiveAssets"], "cash": ["CashAndCashEquivalentsAtCarryingValue", "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents"], "debt_current": ["LongTermDebtCurrent", "LongTermDebtAndCapitalLeaseObligationsCurrent", "LongTermDebtAndFinanceLeaseObligationsCurrent"], "debt_long": ["LongTermDebtNoncurrent", "LongTermDebtAndCapitalLeaseObligationsNoncurrent", "LongTermDebtAndFinanceLeaseObligationsNoncurrent"], "debt_total": ["LongTermDebt", "LongTermDebtAndCapitalLeaseObligations", "LongTermDebtAndFinanceLeaseObligations"], "diluted_shares": ["WeightedAverageNumberOfDilutedSharesOutstanding"], "receivables": ["AccountsNotesAndOtherReceivablesNetCurrent", "AccountsReceivableNetCurrent"], "inventory": ["InventoryNet"], "payables": ["AccountsPayableCurrent"], "short_debt": ["ShortTermBorrowings", "CommercialPaper", "NotesPayableCurrent"]};
function rawFacts(doc){
 const flow=['revenue','operating_income','da','capex','net_income','diluted_shares'];
 const byDate=new Map(),facts=doc.facts?.['us-gaap'];if(!facts)fail('Annual US GAAP facts are missing.');
 for(const [key,names] of Object.entries(tags)){
   const unit=key==='diluted_shares'?'shares':'USD';
   for(const tag of names)for(const x of facts[tag]?.units?.[unit]||[]){
     if(!['10-K','10-K/A'].includes(x.form)||x.fp!=='FY'||!Number.isFinite(x.val)||!/^\d{4}-\d\d-\d\d$/.test(x.end))continue;
     if(flow.includes(key)){
      const d=(Date.parse(x.end)-Date.parse(x.start))/86400000;if(!(d>=330&&d<=380))continue;
     }
     if(!byDate.has(x.end))byDate.set(x.end,{});
     const m=byDate.get(x.end);
     if(!m[key]||m[key].tag===tag&&x.filed>m[key].filed)m[key]={tag,value:x.val,end:x.end,filed:x.filed};
   }
 }
 const rows=[];
 for(const day of [...byDate.keys()].sort().reverse()){
   const metrics=byDate.get(day);if(!metrics.revenue||metrics.revenue.value<=0)continue;
   if(rows.length&&Date.parse(rows.at(-1).metrics.revenue.end)-Date.parse(day)<300*86400000)continue;
   rows.push({metrics,year:+day.slice(0,4)});if(rows.length>=10)break;
 }
 return {name:doc.entityName,cik:doc.cik,ticker:'SEC',rows};
}
const metric=(m,k)=>Number.isFinite(m[k]?.value)&&m[k].end===m.revenue?.end?m[k].value/1e6:null;
function fromSEC(doc){
 const m=baseModel('sec');
 const rows=doc.rows.filter(r=>r.metrics?.revenue?.value>0).slice(0,10);if(!rows.length)fail('No annual revenue found. Enter company inputs manually.');
 m.cik=String(doc.cik);if(!/^\d{1,10}$/.test(m.cik))fail('Invalid SEC identifier.');
 m.name=String(doc.name||'SEC company').slice(0,85);
 m.ticker=String(doc.ticker||'SEC').replace(/[^a-z0-9.-]/gi,'').slice(0,16)||'SEC';
 m.year=rows[0].year;
 m.history=rows.map(r=>{
  const g=k=>metric(r.metrics,k),cur=g('debt_current'),lt=g('debt_long'),notes=g('short_debt');
  const total=cur!=null&&lt!=null?cur+lt:g('debt_total');
  const debt=total==null?null:total+(notes??0);
  return [r.year,g('revenue'),g('operating_income'),g('net_income'),g('da'),g('capex')==null?null:Math.abs(g('capex')),g('cash'),debt,g('diluted_shares')];
 });
 const first=m.history[0],a=m.a;
 for(const [k,i] of Object.entries({revenue:1,cash:6,debt:7,diluted_shares:8})){
  a[k]=first[i];if(first[i]!=null)m.origins[k]=k==='debt'?'SEC debt proxy · verify coverage':k==='diluted_shares'?'Weighted average · verify':'SEC fiscal year-end';
 }
 if(m.history.length>3){
   const r=m.history[3],span=first[0]-r[0],v=(first[1]/r[1])**(1/span)-1;
   if(span>0&&v>=-.3&&v<=.4){a.revenue_growth=v;m.origins.revenue_growth='Sales CAGR · '+span+' years'}
 }
 for(const [k,i] of Object.entries({operating_margin:2,da_pct:4,capex_pct:5})){
  const vals=m.history.slice(0,5).filter(r=>r[i]!=null).map(r=>r[i]/r[1]).sort((x,y)=>x-y);
  const n=vals.length,med=(vals[Math.floor(n/2)]+vals[Math.floor((n-1)/2)])/2;
  if(n>=2&&med>=0&&med<=(i===2 ? .8 : .3)){a[k]=med;m.origins[k]='Median of '+n+' annual ratios'}
 }
 m.sources=Object.entries(rows[0].metrics).filter(([k,t])=>t?.tag&&t.end===rows[0].metrics.revenue.end).map(([k,t])=>[k.replaceAll('_',' '),t.tag+' · '+t.end]);
 return m;
}
async function lookup(){
 const t=q('query').value.trim();if(!t)return error('Enter a ticker or company name.');
 const id=++generation;error();put('status','Reading SEC financials…');
 try{
    const r=await fetch('/api/company?q='+encodeURIComponent(t),{cache:'no-store'}),doc=await r.json();
    if(id!==generation)return;
    if(!r.ok)fail(doc.error||'The SEC request failed.');
    edit(fromSEC(doc));
 }catch(e){if(id===generation){put('status','');error(e.message+' Your current valuation is unchanged.')}}
}
function readCase(x){
 const p=x?.state;if(x?.equitylab!==3||!p)fail('Choose an EquityLab JSON model, a legacy export or an SEC Company Facts file.');
 const out=baseModel('manual');
 const str=(v,n)=>typeof v==='string'?v.slice(0,n):'';
 if(!['case','sec','demo','manual'].includes(p.type)||!str(p.name,85)||!/^[A-Z0-9.-]{1,16}$/i.test(p.ticker||''))fail('Invalid model identity.');
 out.name=str(p.name,85);out.ticker=p.ticker;out.type=p.type;
 out.year=Number.isInteger(p.year)&&p.year>=1900&&p.year<=2200?p.year:null;
 if(/^\d{1,10}$/.test(p.cik||''))out.cik=String(p.cik);
 check(p.a);
 for(const k of keys){out.a[k]=p.a[k];out.origins[k]=str(p.origins?.[k],90)||'Model assumption'}
 if(p.price!=null&&(!Number.isFinite(p.price)||p.price<=0||p.price>1e9))fail('Invalid comparison price.');
 out.price=p.price??null;out.priceNote=str(p.priceNote,48)||'User input';
 if(!Number.isFinite(p.exit)||p.exit<.1||p.exit>100)fail('Invalid multiple.');out.exit=p.exit;
 if(!Array.isArray(p.cap))fail('Missing WACC inputs.');cost(p.cap,p.a.tax_rate);out.cap=p.cap;
 out.notes=noteTitles.map((_,i)=>str(p.notes?.[i],2500));
 const weights=p.sc?.weights;
 if(!Array.isArray(weights)||weights.length!==3||weights.some(x=>!Number.isFinite(x)||x<0||x>100))fail('Invalid probabilities.');
 out.sc={weights};
 for(const k of ['bear','bull']){
   const {revenue_growth,operating_margin}=p.sc[k];out.sc[k]={revenue_growth,operating_margin};check({...p.a,...out.sc[k]});
 }
 out.history=(p.history||[]).slice(0,10).map(r=>histCols.map((_,i)=>Number.isFinite(r[i])?r[i]:null));
 out.sources=(p.sources||[]).slice(0,25).map(r=>[str(r[0],80),str(r[1],170)]);
 return out;
}
async function openFile(){
 const file=q('modelFile').files?.[0];if(!file)return;
 const id=++generation;error();
 try{
   if(file.size>60000000)fail('Choose a JSON file below 60 MB.');
   const x=JSON.parse(await file.text());if(id!==generation)return;
   if(x?.facts)return edit(fromSEC(rawFacts(x)));
   if(x?.model?.inputs){
     const m=baseModel('manual');check(x.model.inputs);m.a=Object.fromEntries(keys.map(k=>[k,x.model.inputs[k]]));m.sc=spreads(m.a);
     m.name='Imported DCF';m.ticker=String(x.company||'DCF').toUpperCase().replace(/[^A-Z0-9.-]/g,'').slice(0,16)||'DCF';
     m.origins=Object.fromEntries(keys.map(k=>[k,'Legacy import · review']));return replaceModel(m);
   }
   replaceModel(readCase(x));
 }catch(e){if(id===generation)error(e instanceof SyntaxError?'Could not read JSON. Select a model file.':e.message)}
 finally{if(q('modelFile')&&id===generation)q('modelFile').value=''}
}

// Self-contained Office Open XML writer. Only developer-supplied expressions become formulas.
function workbook(s,v,sc,weighted,rev,margin){
 const encoder=new TextEncoder(),a=s.a;
  const col=i=>i>25?col(Math.floor(i/26)-1)+String.fromCharCode(65+i%26):String.fromCharCode(65+i);
  const crcTable=Array.from({length:256},(_,i)=>{for(let j=0;j<8;j++)i=i&1?0xedb88320^(i>>>1):i>>>1;return i>>>0});
  const crc=u=>{let c=-1;for(const b of u)c=(c>>>8)^crcTable[(c^b)&255];return (c^-1)>>>0};
  function zip(parts){
    let blocks=[],central=[],offset=0,count=0;
    const block=(n,fields)=>{
      const buf=new Uint8Array(n),v=new DataView(buf.buffer);
      for(const [k,x,b=2] of fields)if(b===4)v.setUint32(k,x,true);else v.setUint16(k,x,true);
      return buf;
    };
    for(const [name,text] of Object.entries(parts)){
      const path=encoder.encode(name),data=encoder.encode(text),len=data.length,h=crc(data);
      const local=block(30,[[0,0x04034b50,4],[4,20],[12,0x21],[14,h,4],[18,len,4],[22,len,4],[26,path.length]]);
      const cd=block(46,[[0,0x02014b50,4],[4,20],[6,20],[14,0x21],[16,h,4],[20,len,4],[24,len,4],[28,path.length],[42,offset,4]]);
      blocks.push(local,path,data);central.push(cd,path);offset+=30+path.length+len;count++;
    }
    const end=block(22,[[0,0x06054b50,4],[8,count],[10,count],[12,central.reduce((n,b)=>n+b.length,0),4],[16,offset,4]]);
    const buf=new Uint8Array(offset+central.reduce((n,b)=>n+b.length,0)+22);
    let cur=0;for(const b of [...blocks,...central,end]){buf.set(b,cur);cur+=b.length}
    return buf;
  }
  const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main',relations='http://schemas.openxmlformats.org/officeDocument/2006/relationships',packageRel='http://schemas.openxmlformats.org/package/2006/relationships';
  const pre='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  function exportBook(sheets){
    const entries=Object.entries(sheets),parts={},type='application/vnd.openxmlformats-officedocument.spreadsheetml.';
    parts['[Content_Types].xml']=pre+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="'+type+'sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="'+type+'styles+xml"/>'+entries.map((_,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="'+type+'worksheet+xml"/>').join('')+'</Types>';
    parts['_rels/.rels']=pre+'<Relationships xmlns="'+packageRel+'"><Relationship Id="rId1" Type="'+relations+'/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    parts['xl/workbook.xml']=pre+'<workbook xmlns="'+main+'" xmlns:r="'+relations+'"><sheets>'+entries.map(([name],i)=>'<sheet name="'+esc(name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>';
    parts['xl/_rels/workbook.xml.rels']=pre+'<Relationships xmlns="'+packageRel+'">'+entries.map((_,i)=>'<Relationship Id="rId'+(i+1)+'" Type="'+relations+'/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+'<Relationship Id="rId'+(entries.length+1)+'" Type="'+relations+'/styles" Target="styles.xml"/></Relationships>';
    const formats=[[0,0,0],[1,2,0],[0,0,164],[0,0,10],[2,3,164],[2,3,10],[0,0,0],[1,2,0],[0,0,165],[2,3,165]];
    parts['xl/styles.xml']=pre+'<styleSheet xmlns="'+main+'"><numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0.00;[Red](#,##0.00);0.00"/><numFmt numFmtId="165" formatCode="$#,##0.00;[Red]($#,##0.00);$0.00"/></numFmts><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FF85E2C0"/><name val="Calibri"/></font><font><sz val="11"/><color rgb="FF1C50A4"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF162923"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEDF4FF"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="'+formats.length+'">'+formats.map(([font,fill,fmt],i)=>'<xf numFmtId="'+fmt+'" fontId="'+font+'" fillId="'+fill+'" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1" applyFont="1" applyAlignment="1"><alignment vertical="center" wrapText="'+(i===6?'1':'0')+'"/></xf>').join('')+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    entries.forEach(([name,rows],i)=>{
      const width=Math.max(2,...rows.map(r=>r.length)),wide=['Research note','Sources & Checks'].includes(name);
      const widths=Array.from({length:width},(_,j)=>j===0?33:wide&&j===1?95:name==='Assumptions'&&j===2?50:name==='Investment Summary'&&j===1?48:18);
      const cols=widths.map((w,j)=>'<col min="'+(j+1)+'" max="'+(j+1)+'" width="'+w+'" customWidth="1"/>').join('');
      const xml=rows.map((r,k)=>{
        const height=k===0?32:k===2?26:wide&&r[1]?Math.min(400,Math.max(26,17*Math.ceil(String(r[1]?.v??r[1]).length/80)+7)):23;
        const data=r.map((item,j)=>{
          const o=typeof item==='object'&&item!==null?item:{v:item},x=o.v;
          const ref=col(j)+(k+1),style=o.s??(k===0||k===2?1:typeof x==='number'?2:wide&&j===1?6:0);
          const start='<c r="'+ref+'" s="'+style+'"';
          if(o.expr){
             const isText=typeof x==='string'||x==null;
             return start+(isText?' t="str"':'')+'><f>'+esc(o.expr)+'</f><v>'+esc(x??'')+'</v></c>';
          }
          if(x==null||x==='')return '';
          return typeof x==='number'?start+'><v>'+x+'</v></c>':start+' t="inlineStr"><is><t xml:space="preserve">'+esc(String(x).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,''))+'</t></is></c>';
        }).join('');
        return '<row r="'+(k+1)+'" ht="'+height+'" customHeight="1">'+data+'</row>';
      }).join('');
      const conditional=name==='Sensitivity Analysis'?'<conditionalFormatting sqref="B4:F8"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8C6BC"/><color rgb="FFF5F5F5"/><color rgb="FF8ADCBF"/></colorScale></cfRule></conditionalFormatting>':'';
      parts['xl/worksheets/sheet'+(i+1)+'.xml']=pre+'<worksheet xmlns="'+main+'"><sheetPr><tabColor rgb="FF168568"/><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="3" xSplit="1" topLeftCell="B4" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><cols>'+cols+'</cols><sheetData>'+xml+'</sheetData><mergeCells count="1"><mergeCell ref="A1:'+col(width-1)+'1"/></mergeCells>'+conditional+'<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1"/></worksheet>';
    });
    return zip(parts);
  }
 const fx=(expr,v,s=2)=>({expr,v,s}),num=(v,s=2)=>({v,s}),head=(n,t)=>[['EquityLab    /    '+s.ticker+'    /    '+n],[],t];
 const fieldsOrder=keys.filter(k=>k!=='years').concat('years'),R={};
 const ass=head('Assumptions',['Input','Blue = editable','Basis at export']);
 fieldsOrder.forEach((k,i)=>{R[k]='Assumptions!$B$'+(i+4);ass.push([fields[k][0]+' ('+fields[k][1]+')',num(a[k],rate(k)?5:4),s.origins[k]||'Illustrative assumption'])});
 ass.push(['Reference share price',num(s.price,9),s.priceNote],['Exit EV / EBITDA',num(s.exit,4),'Analyst assumption']);
 const {revenue:r,revenue_growth:g,operating_margin:m,tax_rate:t,da_pct:d,capex_pct:c,nwc_pct:n,wacc:w,terminal_growth:h,cash,debt,other_claims:other,diluted_shares:shares,years:y}=R;
 const sched=head('Forecast in USD millions',['Forecast year',...headers.slice(1)]);
 for(let i=1;i<=20;i++){
    const k=i+3,prev=i===1?r:'B'+(k-1),row=v.rows[i-1];
    const expr=[prev+'*(1+'+g+')','B'+k+'*'+m,'C'+k+'*(1-'+t+')','B'+k+'*'+d,'B'+k+'*'+c,'(B'+k+'-'+prev+')*'+n,'D'+k+'+E'+k+'-F'+k+'-G'+k,'H'+k+'/(1+'+w+')^A'+k];
    sched.push([num(i,0),...expr.map((x,j)=>fx('IF(A'+k+'<='+y+','+x+',"")',row?.[series[j+1]]??''))]);
 }
 const val=head('DCF valuation',['Metric','USD millions']);
 const last=k=>"INDEX('Forecast Model'!"+k+"4:"+k+"23,"+y+")";
 const V=k=>"'DCF Valuation'!B"+k;
 for(const [title,formula,x,fmt] of [
   ['PV of forecast FCFF',"SUM('Forecast Model'!I4:I23)",v.pv],
   ['Final FCFF',last('H'),v.rows.at(-1).fcff],
   ['Terminal value','IF(OR('+w+'<='+h+','+w+'<=0,B5<=0),NA(),B5*(1+'+h+')/('+w+'-'+h+'))',v.tv],
   ['PV of terminal value','B6/(1+'+w+')^'+y,v.pvtv],
   ['Enterprise value','B4+B7',v.ev],['Cash',cash,a.cash],['Debt',debt,a.debt],['Other claims',other,a.other_claims],
   ['Common equity','B8+B9-B10-B11',v.equity],['Diluted shares (M)',shares,a.diluted_shares],
   ['Fair value per share','B12/B13',v.fair,8],['Terminal share of EV','B7/B8',v.share,3],
   ['Final EBITDA',last('C')+'+'+last('E'),v.ebitda],['Implied exit multiple','IFERROR(B6/B16,NA())',v.ebitda?v.tv/v.ebitda:''],
   ['Exit value per share','(B4+B16*Assumptions!B19/(1+'+w+')^'+y+'+B9-B10-B11)/B13',(v.pv+v.ebitda*s.exit/(1+a.wacc)**a.years+a.cash-a.debt-a.other_claims)/a.diluted_shares,8]
 ])val.push([title,fx(formula,x,fmt)]);
 const summary=head('Investment summary',['Metric','Model result']);
 summary.push(['Company',s.name],['Data basis',s.type==='case'?'Historical FY2025 case · hypothetical assumptions':s.type==='sec'?'SEC snapshot · review estimates':s.type==='manual'?'Analyst inputs':'Illustrative model'],['Price source',s.priceNote],['Forecast years',fx(y,a.years,0)],['Fair value per share',fx(V(14),v.fair,8)],['Enterprise value ($M)',fx(V(8),v.ev)],['Equity value ($M)',fx(V(12),v.equity)],['Terminal share of EV',fx(V(15),v.share,3)],['Reference price',fx('IF(Assumptions!B18>0,Assumptions!B18,"")',s.price,8)],['Upside / downside',fx('IFERROR(B8/B12-1,"")',s.price?v.fair/s.price-1:null,3)],['Weighted case price',fx('Scenarios!B8',weighted,8)],[],['Edit the blue cells','Assumptions and Scenarios · rates use % formatting'],['Check','WACC above terminal growth and positive final FCFF'],['Reverse DCF','Snapshot in Research note. Re-run in the app.']);
 const mat=matrix(a),sens=head('Sensitivity    /    price per share',['Terminal growth / WACC',...mat[0].map((x,i)=>fx(w+'+('+((i-2)*.005)+')',x.w,3))]);
 mat.forEach((line,i)=>sens.push([fx(h+'+('+((i-2)*.005)+')',line[0].g,3),...line.map(({p},j)=>{
    const k=col(j+1)+'$3',t='$A'+(i+4);
    return fx('IF(OR('+k+'<='+t+','+k+'<=0),"",(NPV('+k+',\'Forecast Model\'!$H$4:INDEX(\'Forecast Model\'!$H$4:$H$23,'+y+'))+'+V(5)+'*(1+'+t+')/('+k+'-'+t+')/(1+'+k+')^'+y+'+'+cash+'-'+debt+'-'+other+')/'+shares+')',p,8)
 })]));
 const cs=head('Operating cases',['Scenario','Sales growth','EBIT margin','Probability','Fair value ($)','Upside']);
 sc.forEach((row,i)=>{
    const k=i+4;
    // Constant-ratio FCFF grows at the same annual rate as sales. Discount each year explicitly.
    const annual=r+'*((1+B'+k+')*(C'+k+'*(1-'+t+')+'+d+'-'+c+')-B'+k+'*'+n+')';
    const pv=Array.from({length:20},(_,j)=>'IF('+y+'>'+j+',((1+B'+k+')/(1+'+w+'))^'+j+',0)').join('+');
    const term='((1+B'+k+')/(1+'+w+'))^('+y+'-1)*(1+'+h+')/('+w+'-'+h+')';
    const formula='IF(OR('+w+'<='+h+','+annual+'<=0),"",('+annual+'/(1+'+w+')*('+pv+'+'+term+')+'+cash+'-'+debt+'-'+other+')/'+shares+')';
    cs.push([row.name,i===1?fx(g,a.revenue_growth,3):num(row.x.revenue_growth,5),i===1?fx(m,a.operating_margin,3):num(row.x.operating_margin,5),num(s.sc.weights[i]/100,5),fx(i===1?V(14):formula,row.error?null:row.v.fair,8),fx('IFERROR(E'+k+'/Assumptions!B18-1,"")',s.price&&!row.error?row.v.fair/s.price-1:null,3)]);
 });
 cs.push(['Total probability',fx('SUM(D4:D6)',s.sc.weights.reduce((p,q)=>p+q,0)/100,3)],['Weighted fair value',fx('IF(AND(ABS(B7-1)<0.00000001,MIN(D4:D6)>=0,COUNT(E4:E6)=3),SUMPRODUCT(D4:D6,E4:E6),"")',weighted,8)]);
 const hist=head('Historical financials    /    USD millions',histCols);hist.push(...s.history.map(r=>[String(r[0]),...r.slice(1)]));if(!s.history.length)hist.push(['No historical snapshot']);
 const checks=head('Sources & checks',['Check','Result']);
 checks.push(['Enterprise value',fx('IF(ABS('+V(8)+'-'+V(4)+'-'+V(7)+')<0.01,"PASS","CHECK")','PASS',0)],['Equity bridge',fx('IF(ABS('+V(12)+'-'+V(8)+'-'+cash+'+'+debt+'+'+other+')<0.01,"PASS","CHECK")','PASS',0)],['Forecast horizon',fx('IF(AND('+y+'>=1,'+y+'<=20,INT('+y+')='+y+'),"PASS","CHECK")','PASS',0)],['Source',s.type==='case'?source:s.cik?'https://data.sec.gov/api/xbrl/companyfacts/CIK'+s.cik.padStart(10,'0')+'.json':'Illustrative or analyst inputs'],['Scope','Year-end FCFF. Verify cash, financial debt, dilution and any nonoperating assets. Assumptions are estimates.'],...(s.sources||[]));
 const note=head('Research note    /    snapshot at export',['Question','Notes']);
 note.push(...noteTitles.map((t,i)=>[t,s.notes[i]||'—']),['Implied annual growth',num(rev,3)],['Implied operating margin',num(margin,3)],['Method','Each implied rate changes one input while holding the rest fixed. Snapshot values do not recalculate in Excel.'],...costNames.map((n,i)=>['Calculator · '+n,num(s.cap[i])]),['Calculator WACC at export',num(cost(s.cap,a.tax_rate).w,3)],['Model WACC','See Assumptions. The calculator rate applies only when selected.']);
 return exportBook({'Investment Summary':summary,'Historical Financials':hist,'Forecast Model':sched,'DCF Valuation':val,'Sensitivity Analysis':sens,Assumptions:ass,'Sources & Checks':checks,Scenarios:cs,'Research note':note});
}

buildDrivers();resetState(example());

</script>
</body>
</html>
"""
class Handler(BaseHTTPRequestHandler):
    def respond(self,status,data,mime):
        raw=data.encode('utf-8') if isinstance(data,str) else data
        self.send_response(status);self.send_header('Content-Type',mime);self.send_header('Content-Length',str(len(raw)));self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.send_header('X-Frame-Options','DENY');self.end_headers();self.wfile.write(raw)
    def do_GET(self):
        if urllib.parse.urlsplit(self.path).path in ('/','/index.html'): return self.respond(200,HTML,'text/html; charset=utf-8')
        if self.path.startswith('/api/company?'):
            try:
                q=urllib.parse.parse_qs(urllib.parse.urlsplit(self.path).query).get('q',[''])[0]
                doc=annual_data(company_match(q));doc['prefill']=model_prefill(doc)
                return self.respond(200,json.dumps(doc,allow_nan=False),'application/json')
            except (ValueError,OverflowError) as e:return self.respond(422,json.dumps({'error':str(e)}),'application/json')
            except Exception as e:return self.respond(502,json.dumps({'error':'Unable to retrieve SEC data: '+str(e)}),'application/json')
        if self.path=='/api/health': return self.respond(200,'{"status":"ok","version":"equitylab-3"}','application/json')
        self.respond(404,'Not found','text/plain')
    def do_POST(self):
        if self.path=='/api/export/xlsx':
            try:
                length=int(self.headers.get('Content-Length','0'))
                if not 0<length<2000000:raise ValueError('Invalid export request size')
                payload=json.loads(self.rfile.read(length))
                content,ticker=excel_export(payload)
                ticker=re.sub(r'[^a-zA-Z0-9._-]','_',ticker)
                self.send_response(200)
                self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition',f'attachment; filename="EquityLab_{ticker}.xlsx"')
                self.send_header('Content-Length',str(len(content)))
                self.end_headers();self.wfile.write(content)
            except (ValueError,TypeError,OverflowError) as e:self.respond(422,json.dumps({'error':str(e)}),'application/json')
            except Exception as e:self.respond(500,json.dumps({'error':'Excel export failed: '+str(e)}),'application/json')
            return
        if self.path!='/api/dcf': return self.respond(404,'Not found','text/plain')
        try:
            length=int(self.headers.get('Content-Length','0'))
            if not 0<length<100000: raise ValueError('Invalid request length')
            data=json.loads(self.rfile.read(length)); output=compute(data)
            self.respond(200,json.dumps(output,allow_nan=False),'application/json')
        except (ValueError,TypeError,OverflowError,ZeroDivisionError) as e:
            self.respond(422,json.dumps({'error':str(e)}),'application/json')
    def log_message(self,format,*args): pass

def tests():
    a=parse({});v=dcf(a)
    assert abs(v['enterprise_value']-v['pv_explicit']-v['pv_terminal'])<.0001
    assert abs(v['equity_value']-(v['enterprise_value']+a.cash-a.debt-a.other_claims))<.0001
    assert dcf(replace(a,wacc=.10))['fair_value_per_share']<v['fair_value_per_share']
    assert dcf(replace(a,revenue_growth=.08))['fair_value_per_share']>v['fair_value_per_share']
    assert len(compute({})['sensitivity'])==3
    for bad in ({'wacc':.01,'terminal_growth':.02},{'years':2.5},{'revenue':-10}):
        try: parse(bad);raise AssertionError('Expected rejection')
        except ValueError: pass
    print('PASS: 8 calculation and validation checks')
if __name__=='__main__':
    if '--html' in sys.argv:
        from pathlib import Path
        Path('EquityLab-offline.html').write_text(HTML.replace('const SERVER=true;', 'const SERVER=false;'),encoding='utf-8')
        print('Saved EquityLab-offline.html')
    elif '--test' in sys.argv: tests()
    else:
        import argparse
        parser=argparse.ArgumentParser(description='EquityLab with SEC EDGAR lookup')
        parser.add_argument('port',nargs='?',type=int,default=int(os.environ.get("PORT","8000")))
        parser.add_argument('--user-agent',default=None,help='Identifying SEC user agent: application name and real contact email')
        args=parser.parse_args()
        if args.user_agent:
            SEC_AGENT=args.user_agent.strip()
        port=args.port
        host=os.environ.get('HOST','0.0.0.0' if os.environ.get('PORT') else '127.0.0.1')
        if not SEC_AGENT or '@' not in SEC_AGENT:
            print('SEC lookup is not configured. Start with --user-agent "EquityLab you@example.com" (use your real email), or set SEC_USER_AGENT.')
        print(f'EquityLab running at http://localhost:{port}  (Ctrl+C to stop)')
        ThreadingHTTPServer((host,port),Handler).serve_forever()
