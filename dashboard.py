"""Run with a logged-in Bloomberg Desktop to chart the reviewed snapshot.
The workbook fixes the security, stage and cutoff for each reviewed series.
Keep the local data folder private. The 75-series collector runs independently.
"""
from collections import Counter, defaultdict
from datetime import date
import gzip
import json
import math
from pathlib import Path

from openpyxl import load_workbook
import pandas as pd
from plotly.offline import get_plotlyjs
from pull_data import Desktop

ROOT = Path(__file__).resolve().parent
BOOK = ROOT / 'Economic_Indicator_Review.xlsx'
OUTPUT = ROOT / 'data'
if not BOOK.exists():
    BOOK = OUTPUT / BOOK.name
CUTOFF = '20261214'
CACHE = OUTPUT / '.cache' / ('explorer_' + CUTOFF)
# These pairs of reference months share official release days, see workbook [6–7].
JOINT = {'2026-01-23': {'2025-10', '2025-11'}, '2026-04-30': {'2026-02', '2026-03'}}


def load_catalog():
    if not BOOK.is_file():
        raise FileNotFoundError('Place Economic_Indicator_Review.xlsx beside dashboard.py or in its data folder.')
    wb = load_workbook(BOOK, read_only=True, data_only=True)
    main, coverage, evidence = wb.worksheets
    rows = list(main.values)[1:]
    bounds = list(coverage.values)[5:5+len(rows)]
    checks = list(evidence.values)[3:3+len(rows)]
    catalog = {}
    for r, h, e in zip(rows, bounds, checks, strict=True):
        if r[0]:
            group = r[0]
        key = e[24]
        if not key.replace('_', '').isalnum():
            raise ValueError('Unexpected series ID in the workbook.')
        if not (r[1] == h[0] == e[0] and r[2] == h[1] == e[1] and key not in catalog):
            raise ValueError('Restore the workbook row order before rebuilding the dashboard.')
        def iso(cell):
            return cell.date().isoformat() if isinstance(cell, date) else None
        basis = e[4]
        category = basis
        if basis == 'Period' or key == 'TSAT':
            category = 'Calendar' if r[5] == 'Calendar only' else 'Unverified'
        hist = dict(field=h[2].split()[0], first=iso(h[3]), last=iso(h[4]), nraw=h[5],
                    kind=basis, firstpub=iso(h[8]), lastpub=iso(h[9]), npair=h[10],
                    gap=h[11])
        # Older downloads included an extra reference-period column.
        if len(r) == 15:
            initial, survey = r[6:8]
        elif len(r) == 16:
            initial, survey = 'See release checks', r[8]
        else:
            raise ValueError('Use the original review workbook column layout.')
        lei, surprise, other, timing, decision, note = r[-6:]
        catalog[key] = dict(id=key, hist=hist, caution=h[14], group=group,
                            name=r[1], symbol=r[2], freq=r[3], initial=initial, survey=survey,
                            lei=lei, sur=surprise, other=other, timing=timing,
                            decision=decision, note=(note or '').removeprefix('New • '),
                            field=e[3], basis=basis, cat=category, origin=e[2],
                            proof=e[23], test=e[22], unit=units.get(key, 'index'),
                            rate=key in rates)
    wb.close()
    return catalog


def download(api, tickers, fields, overrides):
    req = api.service.createRequest('HistoricalDataRequest')
    for t in tickers:
        req.append('securities', t)
    for field in fields:
        req.append('fields', field)
    req.set('startDate', '19000101')
    req.set('endDate', CUTOFF)
    req.set('periodicitySelection', 'DAILY')
    req.set('nonTradingDayFillOption', 'ACTIVE_DAYS_ONLY')
    api.apply_overrides(req, overrides)
    data = defaultdict(dict)
    for msg in api.responses(req):
        row = msg['securityData']
        t = row['security']
        if row.get('securityError') or row.get('fieldExceptions'):
            raise RuntimeError(f'Check Bloomberg access to {t} and {fields}.')
        for entry in row.get('fieldData', []):
            value = entry.get(fields[0])
            if value is not None and math.isfinite(value):
                stamp = entry['date'].isoformat()
                if stamp in data[t] and entry != data[t][stamp]:
                    raise ValueError(f'Conflicting responses for {t} on {stamp}')
                data[t][stamp] = entry
    return data


def releases(key, periods, events):
    linked = {}
    for ref, entry in periods.items():
        raw = entry.get('ECO_RELEASE_DT')
        if not raw:
            continue
        pub = str(int(raw))
        if len(pub) == 8 and pub <= CUTOFF:
            linked[ref] = date(int(pub[:4]), int(pub[4:6]), int(pub[6:])).isoformat()
    counts = Counter(linked.values())
    result = []
    for ref, pub in sorted(linked.items()):
        value = periods[ref]['ACTUAL_RELEASE']
        other = events.get(pub, {}).get('ACTUAL_RELEASE')
        dual = counts[pub] == 1 and other is not None and math.isclose(
            value, other, rel_tol=1e-8, abs_tol=1e-9)
        joint = key == 'LEImom' and counts[pub] == 2 and ref[:7] in JOINT.get(pub, set())
        if dual or joint:
            result.append([ref, pub, value])
    return result


def history(catalog):
    CACHE.mkdir(parents=True, exist_ok=True)
    work = defaultdict(list)
    values = {}
    for key, meta in catalog.items():
        label = meta['field']
        stage = label.split()[-1] if '•' in label else ''
        field = label.split()[0]
        signature = [meta['symbol'], label, CUTOFF]
        file = CACHE / (key + '.json.gz')
        if file.exists():
            with gzip.open(file, 'rt', encoding='utf8') as stream:
                cached = json.load(stream)
            if cached['signature'] == signature:
                values[key] = cached['records']
                continue
        work[field, stage].append(key)
    if not work:
        return values
    with Desktop() as api:
        for (field, stage), keys in work.items():
            opts = {}
            if stage == '1BF':
                opts['BEST_FPERIOD_OVERRIDE'] = stage
            elif stage in ('P', 'A'):
                opts['RELEASE_STAGE_OVERRIDE'] = stage
            event = field == 'ACTUAL_RELEASE'
            fields = [field, 'ECO_RELEASE_DT'] if event else [field]
            for offset in range(0, len(keys), 10):
                chunk = keys[offset:offset+10]
                tickers = [catalog[k]['symbol'] for k in chunk]
                periods = download(api, tickers, fields, opts)
                if event:
                    check = download(api, tickers, [field], dict(opts, RELEASE_DATE_OVERRIDE='1'))
                for key, t in zip(chunk, tickers):
                    if event:
                        points = releases(key, periods[t], check[t])
                    else:
                        points = [[dt, None, entry[field]] for dt, entry in sorted(periods[t].items())]
                    if not points:
                        raise RuntimeError(f'No usable observations for {t}. Check Bloomberg access.')
                    values[key] = points
                    file = CACHE / (key + '.json.gz')
                    temp = file.with_suffix('.tmp')
                    with gzip.open(temp, 'wt', encoding='utf8') as stream:
                        json.dump(dict(signature=[t, catalog[key]['field'], CUTOFF], records=points), stream)
                    temp.replace(file)
                print(f'Loaded {len(values)} of {len(catalog)} series.')
    return values


def build_data():
    catalog = load_catalog()
    catalog['SPXeps'] = dict(symbol='SPX Index', field='BEST_EPS • 1BF')
    values = history(catalog)
    del catalog['SPXeps']
    for key, item in catalog.items():
        rows = values[key]
        item['values'] = rows
        hist = item['hist']
        event = item['basis'] == 'Release'
        axis = [r[1 if event else 0] for r in rows]
        actual = (min(axis), max(axis), len(axis))
        expected = (hist['firstpub'], hist['lastpub'], hist['npair']) if event else (
            hist['first'], hist['last'], hist['nraw'])
        if actual != expected:
            print(f'{key} differs from the reviewed coverage. Check the new Bloomberg response.')
            item['caution'] = 'Retrieved dates or count differ from the archived coverage shown here.'
    eps = pd.Series({pd.Timestamp(dt): v for dt, _, v in values['SPXeps']}).sort_index()
    def points(a):
        return [[t.date().isoformat(), None, float(v)] for t, v in a.dropna().items()]
    lag = eps.index - pd.DateOffset(months=3)
    base = eps.reindex(lag, method='ffill', tolerance='7D').to_numpy()
    return dict(items=list(catalog.values()), eps=points(eps), eps3=points(100 * (eps / base - 1)))




units={}
for unit,keys in {
'%':'5y_5y_US_inflation_expectations us_10_yr us_real_yield Y2 IG HY pce_yoy core_pce_yoy cpi_yoy core_cpi_yoy cpi_mom core_cpi_mom core_pce_mom ip_mom durable_mom orders_mom capex_mom construction_mom TCU gdp_advance real_pce_mom retail_mom UNRATE JTSQUR JTSJOR CIVPART U6RATE pce_mom PPI RetailEx PersIncome HourlyMoM LEImom FactoryProd CorePPI ImportPx NominalPCE Saving PayYoY CEI RetailNoAuto',
'bp':'commercial_paper_spread baa_spread_daily','price':'fed_fund_futures','USD mn':'WALCL WRESBAL DC FactoryBuild Buildings',
'USD bn':'Trade TIC Nonres InfoEquip Software WageBill','real USD bn':'ExTransfer RealDisp Durables Nondurables Services',
'thousand':'ICSA CCSA payroll_change ADP PvtJobs PrivateLevel PAYEMS TEMPHELPS',
'thousand SAAR':'PERMIT HOUST HSN1F','million SAAR':'TOTALSA','hours':'AWHAETP MfgHours','weeks':'Duration',
'USD / hour':'AHETPI','travelers':'TSAT','ratio':'ISMratio','estimate':'world_eps_ntm world_sales_ntm world_ebitda_ntm'
}.items():
    units.update(dict.fromkeys(keys.split(),unit))
# For a growth rate or reported flow change, acceleration is the change in that rate.
rates=set('pce_yoy core_pce_yoy cpi_yoy core_cpi_yoy cpi_mom core_cpi_mom core_pce_mom ip_mom durable_mom orders_mom capex_mom construction_mom gdp_advance real_pce_mom retail_mom payroll_change pce_mom PPI RetailEx PersIncome HourlyMoM PvtJobs LEImom FactoryProd CorePPI ImportPx NominalPCE PayYoY ADP CEI RetailNoAuto'.split())

HTML=r"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Economic Indicator Explorer</title>
<style>
*{box-sizing:border-box}body{margin:0;font:14px/1.46 "Segoe UI",Arial,sans-serif;color:#152f42;background:#f2f5f7;--navy:#122f43;--teal:#006e68;--muted:#536d80;--edge:#dae4e9;--gold:#ac5922}
button,input,select{font:inherit;color:inherit;border:1px solid #cddbe2;border-radius:7px;background:#fff;padding:7px 10px;max-width:100%}button,select,summary{cursor:pointer}button:hover,select:hover,a:hover{border-color:#12867e;color:#006b68}
button:focus-visible,input:focus-visible,select:focus-visible{outline:3px solid #80c9bf}button:disabled{opacity:.42;cursor:default}
header{height:63px;display:flex;align-items:center;gap:16px;background:var(--navy);padding:0 25px;color:white}header svg{width:34px}
header b{font-size:18px;letter-spacing:-.4px}header span{font-size:12px;color:#bfdae4;margin-left:auto}header a{color:#e0fbf6;text-decoration:none;border:1px solid #5c7989;border-radius:7px;padding:7px 12px;font-size:13px}header a:hover{color:white}
main{display:grid;grid-template-columns:295px minmax(0,1fr);max-width:1900px;margin:auto}
aside{background:white;border-right:1px solid var(--edge);height:calc(100vh - 63px);display:flex;flex-direction:column;position:sticky;top:0}
.filters{display:grid;gap:8px;padding:19px 16px 10px}.filters input{width:100%;background:#f5f8fa}.filters select{width:100%;font-size:13px}
.row{display:flex;gap:9px;align-items:center;flex-wrap:wrap}.spread{justify-content:space-between}.caps,.eyebrow{font-size:11px;font-weight:700;letter-spacing:1.25px;text-transform:uppercase;color:var(--muted)}.eyebrow{color:var(--teal)}
#clear{font-size:12px;border:0;color:var(--teal);padding:2px 4px}#list{overflow-y:auto;flex:1;padding:0 9px 12px;scrollbar-width:thin}
#list h4{position:sticky;top:0;background:white;padding:12px 8px 7px;margin:0;color:#597487;text-transform:uppercase;letter-spacing:.9px;font-size:11px}
.item{border:1px solid transparent;border-radius:7px;display:block;width:100%;text-align:left;padding:9px 10px;font-weight:600;font-size:13px;line-height:1.32}
.item:hover{background:#f1f7f7;border-color:#e3efee}.item.on{color:#00605d;background:#e2f4ef;border-color:#b1dfd5}
.item small{display:flex;align-items:center;color:#577080;font:11px/1.5 Consolas,monospace;margin-top:5px}.dot{display:inline-block;border-radius:50%;height:7px;width:7px;margin-right:6px;background:#09837b}.Daily{background:#567aa0}.Calendar{background:#a47c36}.Unverified{background:#d57945}
section{padding:23px clamp(16px,2.6vw,45px) 42px;min-width:0}h1{font-size:clamp(22px,2vw,32px);line-height:1.2;margin:7px 0 9px;letter-spacing:-.7px}
.tag{font-weight:600;font-size:12px;background:#deefec;color:#116962;padding:4px 9px;border-radius:5px}
.muted,small{color:var(--muted);font-size:12px}#info{color:#486174;font-size:14px;max-width:920px;margin:9px 0 15px}
.nav button{font-size:17px;padding:4px 12px}.nav{margin-left:auto}.card,details{background:white;border-radius:12px;border:1px solid var(--edge);min-width:0}
.plot{padding:16px 19px 13px;box-shadow:0 3px 6px #143f5504}.tools{display:flex;align-items:end;justify-content:space-between;gap:12px;flex-wrap:wrap}
label{display:grid;gap:5px}.tabs{display:flex;gap:2px;background:#edf3f4;border-radius:7px;padding:3px}.tabs button{border:0;background:transparent;font-size:13px;padding:6px 11px}.tabs button.on{background:white;color:var(--teal);font-weight:650;box-shadow:0 1px 3px #102e4920}.tools select{font-size:13px;height:37px}
.notice{padding:8px 12px;background:#edf8f6;border-radius:6px;color:#19675f;margin:14px 0;font-size:12.5px}.warn{color:#834615;background:#fff2de}
#legend{display:flex;gap:12px;justify-content:space-between;flex-wrap:wrap;font-weight:600;font-size:13px}#legend strong{font-size:21px;letter-spacing:-.4px}#legend span{display:block;font-weight:400;font-size:11px;opacity:.9}
#chart{height:clamp(280px,34vh,425px);width:100%}#method{font-size:12px;color:#536c7c;padding-top:9px;border-top:1px solid #e2ebee}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin:14px 0}.grid .card{padding:16px 18px}.card h3{font-size:15px;margin:0 0 9px}
dl{display:grid;grid-template-columns:minmax(100px,34%) 1fr;gap:8px 12px;margin:0;font-size:13px}dt{color:var(--muted)}dd{margin:0;font-weight:550;overflow-wrap:anywhere}
#relation{font-size:13px;line-height:1.55;margin:0 0 9px}details{padding:13px 18px;margin-top:12px}summary{font-weight:600}.scroll{overflow:auto;max-height:320px;margin-top:10px}
table{border-collapse:collapse;width:100%;font-size:13px;text-align:right;font-variant-numeric:tabular-nums}th,td{padding:7px 10px;border-bottom:1px solid var(--edge)}th{position:sticky;top:0;background:#edf3f5;color:#304f64}th:first-child,td:first-child{text-align:left}
@media(max-width:1050px){main{grid-template-columns:250px minmax(0,1fr)}section{padding:17px}.grid{grid-template-columns:1fr}.plot{padding:14px}}
@media(max-width:760px){header{height:auto;min-height:55px;padding:10px 13px;gap:9px}header b{font-size:15px}header span{display:none}header a{margin-left:auto;font-size:11px}main{display:block}aside{position:static;height:auto;border-bottom:1px solid #ccdce3}.filters{padding:12px;grid-template-columns:1fr 1fr}.filters>*{min-width:0}.filters input,.filters .row{grid-column:1/-1}.filters select{font-size:12px}#list{max-height:142px;flex:auto}#list h4{display:none}.item{padding:6px 8px}.item small{margin-top:2px}.tools{gap:9px}section{padding:12px}.tabs button{padding:6px 8px}#chart{height:290px}.nav button{padding:3px 9px}#legend strong{font-size:16px}.grid{gap:10px}header svg{width:25px}}
</style><script>__PLOTLY__</script></head>
<body><header><svg viewBox="0 0 34 32" aria-hidden="true"><path fill="none" stroke="#79d8c8" stroke-width="3" d="M1 23L11 12L19 18L32 3"/><path fill="none" stroke="white" stroke-width="3" d="M2 30H32"/></svg><b>Economic Indicator Explorer</b><span>Bloomberg snapshot &nbsp; / &nbsp; History through 14 Dec 2026</span><a href="../Economic_Indicator_Review.xlsx">Open workbook ↗</a></header>
<main><aside><div class="filters">
<div class="row spread"><b id="count"></b><button id="clear">Reset filters</button></div>
<input type="search" id="search" placeholder="Search name, ticker or index" aria-label="Search indicators">
<select id="group" aria-label="Economic group"><option value="">All groups</option></select>
<select id="quality" aria-label="Release evidence"><option value="">All date types</option><option value="Release">Verified prints</option><option value="Daily">Daily market / index</option><option value="Unverified">Unverified dates</option><option value="Calendar">Calendar links only</option><option value="missing">No verified first print</option></select>
<select id="cycle" aria-label="Cycle timing"><option value="">All cycle timings</option><option>Leading</option><option>Coincident</option><option>Lagging</option><option>Variable</option></select>
<select id="origin" aria-label="Origin"><option value="">All sources</option><option value="Existing">Original 75</option><option value="New">Additional candidates</option></select>
</div><div id="list"></div></aside>
<section><div id="empty" hidden>No indicators match these filters. Try a broader search.</div>
<div id="panel">
<div class="row"><div class="eyebrow" id="crumb"></div><div class="row nav"><small id="position"></small><button id="prev" aria-label="Previous indicator">←</button><button id="next" aria-label="Next indicator">→</button></div></div>
<h1 id="title"></h1><div class="row" id="meta"></div><p id="info"></p>
<div class="card plot">
<div class="tools"><label><span class="caps">Indicator view</span><div class="tabs" id="views"><button data-mode="level" class="on">Level</button><button data-mode="trend">Trend</button><button data-mode="acc">Acceleration</button></div></label>
<label><span class="caps">Compare with</span><select id="target"><option value="eps">S&amp;P 500 forward EPS</option><option value="eps3">Forward EPS · 3M change</option><option value="gdp">US real GDP · advance</option><option value="lei">US LEI · MoM</option><option value="none">Indicator only</option></select></label>
<label><span class="caps">Time axis</span><select id="basis"></select></label>
<label><span class="caps">Window</span><select id="window"><option value="">Full history</option><option value="2006-12-15">20 years</option><option value="2016-12-15">10 years</option><option value="2021-12-15">5 years</option><option value="2024-12-15" selected>2 years</option><option value="2025-12-15">12 months</option><option value="2026-06-15">6 months</option></select></label></div>
<div id="notice" class="notice"></div><div id="legend"></div>
<div id="chart"></div><div id="method"></div>
</div>
<div class="card" style="margin-top:14px;padding:14px 18px"><h3>Reviewed Bloomberg history <span class="muted"> &nbsp; / &nbsp; first and last returned dates</span></h3><div id="dates" class="row spread"></div><div class="muted" id="caution" style="margin-top:8px"></div></div><div class="grid"><div class="card"><h3>How the series move together</h3><div id="relation"></div><div class="muted" id="detail"></div></div>
<div class="card"><h3>Use in published research</h3><dl id="membership"></dl></div></div>
<details><summary>Ten-year release checks &amp; latest 100 observations</summary>
<p id="proof"></p><div class="row spread"><small id="check"></small><button id="csv">Download full history CSV ↓</button></div>
<div class="scroll"><table><thead><tr><th id="period">Reference</th><th>Release or linked date</th><th>Raw value</th><th>Trend</th><th>Acceleration</th></tr></thead><tbody id="obs"></tbody></table></div></details>
<details><summary>Reading the charts</summary>
<p>US cycle timing is an economic hypothesis relative to real activity. It is independent of publication lag and does not measure predictive power. A dash means no verified membership. The Citi list is historical. The workbook contains source links.</p>
<p>Direct prints use matched Bloomberg actuals at the stated release stage, including four LEI records checked against joint bulletins. Reference dates label the period covered. A calendar link can establish report timing while the historical value may have been revised. Daily market and index histories are observations. Intraday publication times are outside this study.</p>
<p>Full history uses matched reported events where possible. The raw history shown in the coverage card can be longer. Other series use observations or reference periods. Calendar-only links were checked in the two-year sample. The benchmark starts no earlier than the first plotted indicator date.</p><p>EPS uses SPX Index BEST_EPS with the 1BF blended forward horizon in USD. The three-month change compares the daily estimate with the last available estimate on or before the date three months earlier, within seven days. GDP shows the advance quarter-on-quarter annualized rate. There is no verified Q3 2025 advance print in this extract. No missing GDP value is filled.</p>
<p>Trend uses a trailing average. Acceleration measures a change in a growth rate or a second difference of a level in native units. These are descriptive chart views. Dual axes scale separately. Zoom by dragging and double-click to reset.</p></details>
</div></section></main><script>
const db=__DATA__;

const $=id=>document.getElementById(id),items=db.items,byId=Object.fromEntries(items.map(a=>[a.id,a])),
esc=s=>String(s??'—').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;'),
fmt=x=>x==null?'—':x.toLocaleString('en-US',{maximumFractionDigits:5}),
month=s=>+s.slice(0,4)*12+Number(s.slice(5,7))-1,
days=(a,b)=>(Date.parse(b)-Date.parse(a))/86400000,
tier={Release:'Dated print',Calendar:'Calendar only',Unverified:'Date unverified',Daily:'Daily observation'};
let selected=byId.ism_orders,filtered=items,view='level',axis='release',full=[];
for(const g of new Set(items.map(a=>a.group)))$('group').add(new Option(g,g));
function filter(reset=false){
 const q=$('search').value.toLowerCase().trim().split(/\s+/),f=$('quality').value;
 filtered=items.filter(a=>(!f||f===a.cat||(f==='missing'&&['Calendar','Unverified'].includes(a.cat)))&&
 ['group','origin'].every(k=>!$(k).value||$(k).value===a[k])&&(!$('cycle').value||$('cycle').value===a.timing)&&
 q.every(w=>[a.name,a.id,a.symbol,a.lei,a.sur,a.other,a.group].join(' ').toLowerCase().includes(w)));
 $('count').textContent=filtered.length+' of '+items.length+' indicators';
 $('panel').hidden=!filtered.length;$('empty').hidden=!!filtered.length;
 let last=null;
 $('list').innerHTML=filtered.map(a=>{
 const head=a.group===last?'':'<h4>'+esc(a.group)+'</h4>';last=a.group;
 return head+'<button class="item" data-id="'+a.id+'">'+esc(a.name)+'<small><i class="dot '+a.cat+'"></i>'+esc(a.symbol)+' · '+tier[a.cat]+'</small></button>'}).join('');
 if(filtered.length)choose(filtered.includes(selected)?selected:filtered[0],reset);
}
function choose(a,scroll=true){
 selected=a;
 for(const b of $('list').querySelectorAll('button')){
 let on=b.dataset.id===a.id;b.classList.toggle('on',on);b.setAttribute('aria-pressed',on);
 if(on&&scroll){const p=$('list');p.scrollTop+=b.getBoundingClientRect().top-p.getBoundingClientRect().top-p.clientHeight*.32}}
 const i=filtered.indexOf(a);$('position').textContent=(i+1)+' / '+filtered.length;
 $('prev').disabled=i===0;$('next').disabled=i===filtered.length-1;
 $('crumb').textContent=a.group+'   /   '+(a.origin==='New'?'Additional candidate':'Original coverage');
 $('title').textContent=a.name;$('info').textContent=a.note;
 $('meta').innerHTML='<span class="tag">'+a.timing+'</span><span class="muted">'+esc([a.symbol,a.freq+(a.freq==='Intraday'?' · sampled daily':''),a.field,a.decision].join('   /   '))+'</span>';
 $('membership').innerHTML=[['LEI / CEI',a.lei],['Surprise indices',a.sur],['Other indicators',a.other],['Evidence',a.proof]].map(([t,v])=>'<dt>'+t+'</dt><dd>'+esc(v)+'</dd>').join('');
 const options=a.basis==='Daily'?[['observation','Observation date']]:a.basis==='Period'?[['period','Reference period']]:[['release','Actual release'],['period','Reference period']];
 $('basis').replaceChildren(...options.map(([v,l])=>new Option(l,v)));
 $('basis').disabled=options.length<2;
 if(a.basis==='Release')$('basis').value=axis;
 const h=a.hist;
 const box=(tag,value)=>'<div><span class="caps">'+tag+'</span><br><b>'+esc(value)+'</b></div>';
 $('dates').innerHTML=box(h.field+' · '+(h.kind==='Daily'?'observations':'reference dates'),h.first+' – '+h.last)+box('Raw records',fmt(h.nraw))+
 box('Matched releases',h.firstpub?h.firstpub+' – '+h.lastpub:h.kind==='Daily'?'Observation dates only':'Unverified')+
 (h.firstpub?box('Initial values · 10Y',a.initial)+box('Prints / gaps',fmt(h.npair)+' / '+fmt(h.gap)):'');
 $('caution').textContent=(a.caution==='—'?'':a.caution+' ')+'History can be backfilled. The start date is not a launch date.';
 $('proof').textContent='Release checks, 15 Dec 2016 – 14 Dec 2026. '+a.test;
 $('check').textContent='Initial values per Bloomberg record · '+a.initial+'    |    Survey medians per verified release · '+a.survey;
 $('period').textContent=a.basis==='Daily'?'Observation':'Reference period';
 full=transform(a);
 $('obs').innerHTML=full.slice(-100).reverse().map(p=>'<tr><td>'+p.ref+'</td><td>'+(p.pub||'—')+'</td><td>'+fmt(p.level)+'</td><td>'+fmt(p.trend)+'</td><td>'+fmt(p.acc)+'</td></tr>').join('');
 draw();
}
function contiguous(a,u,v){
 const gap=days(u,v);
 if(a.freq==='Monthly')return month(v)-month(u)===1;
 if(a.freq==='Quarterly')return month(v)-month(u)===3;
 if(a.freq==='Weekly')return gap>=5&&gap<=9;
 return gap>0&&gap<=(a.id==='TSAT'?1:5)
}
function span(a){return a.freq==='Weekly'?4:a.freq==='Quarterly'?2:a.freq==='Monthly'?3:a.id==='TSAT'?7:20}
function transform(a){
 let tail=[],n=span(a);
 return a.values.map(([ref,pub,level],i)=>{
 const broken=i>0&&!contiguous(a,a.values[i-1][0],ref);
 if(broken)tail=[];
 tail.push(level);if(tail.length>Math.max(3,n))tail.shift();
 return {ref,pub,level,broken,trend:tail.length>=n?tail.slice(-n).reduce((m,v)=>m+v,0)/n:null,
 acc:a.rate?(tail.length>1?level-tail.at(-2):null):(tail.length>2?level-2*tail.at(-2)+tail.at(-3):null)}
 })
}
function visible(arr,mode,usePub){
 const start=$('window').value;
 return arr.map(r=>({...r,x:usePub?r.pub:r.ref,y:r[mode]})).filter(r=>r.x&&r.x>=start).sort((a,b)=>a.x.localeCompare(b.x)||a.ref.localeCompare(b.ref))
}
function trace(rows,label,color,axis,compact,obs){
 let x=[],y=[],text=[];
 for(const p of rows){
 if(p.broken){x.push(p.x);y.push(null);text.push('')}
 x.push(p.x);y.push(p.y);
 text.push([obs?'Observed '+p.ref:'Period '+p.ref,p.pub&&p.x===p.pub?'Published '+p.pub:p.pub&&p.pub!==p.ref?'Release / link '+p.pub:''].filter(Boolean).join('<br>'))
 }
 return {type:'scatter',x,y,text,yaxis:axis,name:label,mode:compact?'lines':'lines+markers',connectgaps:false,line:{color,width:compact?1.7:2.25},marker:{size:6,color},hovertemplate:'<b>'+esc(label)+'</b><br>%{text}<br>%{y:,.5~f}<extra></extra>'}
}
function compare(x,y,quarterly,same){
 const step=quarterly?3:1,period=quarterly?'quarter':'month';
 const series=rows=>{
 let z=new Map();
 for(let p of rows){
 const m=month(p.x),i=Math.floor(m/step);
 if(i>=Math.floor(month('2026-12-14')/step))continue;
 z.set(i,p.y)}
 return z};
 const A=series(x),B=series(y);
 let pairs=[];
 for(let [i,v] of A)if([v,A.get(i-1),B.get(i),B.get(i-1)].every(Number.isFinite))pairs.push([v-A.get(i-1),B.get(i)-B.get(i-1)]);
 const n=pairs.length;
 if(!y.length||same){$('relation').textContent=same?'The comparison uses the same underlying series. Select a different benchmark.':'Choose a benchmark to compare changes.';$('detail').textContent='';return}
 const avg=j=>pairs.reduce((s,p)=>s+p[j],0)/n;
 const a=avg(0),b=avg(1),sum=fn=>pairs.reduce((s,[x,y])=>s+fn(x-a,y-b),0);
 const corr=sum((x,y)=>x*y)/Math.sqrt(sum(x=>x*x)*sum((x,y)=>y*y));
 $('relation').innerHTML=n>=12&&Number.isFinite(corr)?'<b style="font-size:22px;color:#006e68">'+corr.toFixed(2)+'</b> &nbsp; Pearson correlation across '+n+' paired '+period+'ly changes.':
 '<b>'+n+' paired '+period+'ly changes.</b> '+(n<12?'Correlation hidden below 12 pairs.':'A constant series has no correlation.');
 $('detail').textContent='Uses changes in the last plotted value of adjacent completed '+period+'s on each axis. Missing periods are skipped, with no filling. Descriptive only.';
}
function draw(){
 const a=selected,t=$('target').value,usePub=$('basis').value==='release',period=$('basis').value==='period';
 const x=visible(full,view,usePub);
 const b=t==='gdp'?byId.gdp_advance:t==='lei'?byId.LEImom:null;
 let y=t==='none'?[]:b?visible(transform(b),'level',!period):visible(transform({freq:'Daily',values:db[t]}),'level',false);
 if(x.length)y=y.filter(v=>v.x>=x[0].x);
 const xx=x.filter(p=>p.y!=null),yy=y.filter(p=>p.y!=null);
 const warning=period||a.id==='TSAT';
 $('notice').className='notice'+(warning?' warn':'');
 let info=a.basis==='Period'?'Reference periods only. Historical PX_LAST can include revisions. '+(a.cat==='Calendar'?'See the workbook for sample calendar links.':'No verified publication dates.'):
 a.id==='TSAT'?'Traveler counts use screening dates. Historical posting dates are unverified.':
 period?'First prints shown by reference period. Releases may have arrived later.':
 usePub?'Verified releases only. '+(a.hist.gap>0?'Unmatched records are omitted. ':''):'Daily observations. No discrete macro release is required. ';
 if(b)info+=' '+(t==='gdp'?'GDP':'LEI')+' uses '+(period?'reference periods.':'publication dates.');
 if(b?.id==='LEImom'||a.id==='LEImom')info+=' Joint LEI announcements retain both months.';
 $('notice').textContent=info;
 const u=view==='acc'&&a.unit==='%'?'pp':a.unit,blue='#00756e',gold='#b15a23';
 const name=({level:'Reported series',trend:'Trailing average',acc:'Acceleration'})[view];
 const bench={eps:'S&P 500 forward EPS · USD',eps3:'Forward EPS · 3M %',gdp:'Advance GDP · QoQ annualized %',lei:'US LEI · MoM %'}[t];
 function key(label,rows,col,side){
 const r=rows.at(-1);return '<div style="color:'+col+';text-align:'+side+'">'+esc(label)+' &nbsp; <strong>'+fmt(r?.y)+'</strong><span>'+side.toUpperCase()+' AXIS &nbsp; / &nbsp; '+rows.length+' observations'+(r?' &nbsp; / &nbsp; '+r.x:'')+'</span></div>'}
 $('legend').innerHTML=key(name+' · '+u,xx,blue,'left')+(bench?key(bench,yy,gold,'right'):'');
 const lines=[trace(x,a.name,blue,'y',x.length>125&&x.filter(p=>p.broken).length<x.length*.1,a.basis==='Daily')];
 if(bench)lines.push(trace(y,bench,gold,'y2',y.length>125,!b));
 const longSpan=x.length>1&&days(x[0].x,x.at(-1).x)>365*5;
 const ax={zeroline:false,showline:false,automargin:true,nticks:6,tickformat:',.5~g'};
 const small=$('chart').clientWidth<550;
 const layout={margin:{l:12,r:12,t:15,b:35},paper_bgcolor:'white',plot_bgcolor:'white',hovermode:'closest',showlegend:false,
 font:{family:'Segoe UI, Arial',color:'#536c7b',size:small?10:12},
 xaxis:{type:'date',tickformat:longSpan?"%Y":"%b '%y",nticks:small?4:8,showgrid:false,automargin:true},
 yaxis:{...ax,tickfont:{color:blue},gridcolor:'#e3ecef',rangemode:'normal'},
 yaxis2:{...ax,tickfont:{color:gold},overlaying:'y',side:'right',showgrid:false},
 annotations:xx.length?[]:[{xref:'paper',yref:'paper',x:.5,y:.88,showarrow:false,text:'No eligible observations in this view',bgcolor:'white'}]};
 Plotly.react('chart',lines,layout,{responsive:true,displayModeBar:false,scrollZoom:false});
 $('method').textContent=(view==='level'?'Native Bloomberg values.':view==='trend'?'Trailing mean of '+span(a)+' observations at the original frequency.':a.rate?'Acceleration = current reported change or growth rate minus the previous reading.':'Acceleration = this period’s change minus the prior period’s change, in native units.')+' Missing periods break the calculation. '+(b&&t==='gdp'?'No advance print for Q3 2025 in the sample.':'');
 compare(x,y,t==='gdp'||a.freq==='Quarterly',a===b);
}
$('list').onclick=e=>{const b=e.target.closest('button');if(b)choose(byId[b.dataset.id],false)};
$('prev').onclick=()=>choose(filtered[filtered.indexOf(selected)-1]);$('next').onclick=()=>choose(filtered[filtered.indexOf(selected)+1]);
for(const id of ['search','group','quality','cycle','origin'])$(id).oninput=()=>filter(true);
$('clear').onclick=()=>{for(const id of ['search','group','quality','cycle','origin'])$(id).value='';filter(true)};
$('target').onchange=$('window').onchange=draw;
$('basis').onchange=()=>{axis=$('basis').value;draw()};
$('views').onclick=e=>{if(!e.target.dataset.mode)return;view=e.target.dataset.mode;for(const b of $('views').children)b.classList.toggle('on',b.dataset.mode===view);draw()};
$('csv').onclick=()=>{
 let rows=[['id','date_basis','observation_or_reference','release_or_calendar_link','field','unit','value','trend','acceleration'],
 ...full.map(r=>[selected.id,selected.cat,r.ref,r.pub,selected.field,selected.unit,r.level,r.trend,r.acc])];
 const url=URL.createObjectURL(new Blob([rows.map(r=>r.join(',')).join('\r\n')],{type:'text/csv;charset=utf-8'}));
 const a=document.createElement('a');a.href=url;a.download=selected.id+'.csv';a.click();setTimeout(()=>URL.revokeObjectURL(url),2000)};
filter(true);
</script></body></html>"""

if __name__ == '__main__':
    data = build_data()
    payload = json.dumps(data, ensure_ascii=False, allow_nan=False, separators=(',', ':')).replace('</', '<\\/')
    dest = OUTPUT / 'Indicator_Explorer.html'
    page = HTML.replace('../Economic_Indicator_Review.xlsx', BOOK.name) if BOOK.parent == OUTPUT else HTML
    dest.write_text(page.replace('__DATA__', payload).replace('__PLOTLY__', get_plotlyjs()), encoding='utf8')
    print(dest.resolve())
