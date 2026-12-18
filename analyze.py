"""Build monthly measures of present conditions. No forecast target enters selection."""
import json
import math
import hashlib

if __name__ == '__main__':
    from dashboard_assets.runtime import ensure_packages
    ensure_packages(offline=True)

import numpy as np
import pandas as pd
from pull_data import read_run, BOOK
from openpyxl import load_workbook

# Shortlists are economic proposals. Workbook overrides are read separately.
# Each group can have different constituents on a release or a reference clock.
GROUPS = {
    'AI Activity': (
        '', 'RAMPOVER BTOS0700 ANERATDI',
        'Early evidence only. Paid adoption, reported use and token demand differ. Census history restarts after the November 2025 question change.'),
    'Ex-AI Investment': (
        'capex_mom FactoryProd orders_mom', 'ExTech Buildings BusEq',
        'A broad investment proxy. Orders, factory output and construction can include AI. This is not a national accounts subtraction.'),
    'Inflation': (
        'core_cpi_mom core_pce_mom ISMPrices', 'core_cpi_mom core_pce_mom ISMPrices',
        'Core consumer inflation plus manufacturing cost pressure. Higher scores mean hotter inflation, not stronger activity.'),
    'Consumption': (
        'real_pce_mom RetailEx TOTALSA', 'real_pce_mom RetailEx Services',
        'Real spending, retail demand and a complementary measure of service or vehicle demand. Retail sales are nominal.'),
    'Income': (
        'PersIncome HourlyMoM', 'RealDisp ExTransfer WageBill',
        'Dated prints track nominal household income and wages. Reference data add real purchasing power and income excluding transfers.'),
    'Employment': (
        'payroll_change UNRATE ICSA AWHAETP', 'payroll_change UNRATE ICSA AWHAETP',
        'Hiring, labor utilization and layoffs. Rising jobless claims and unemployment count against labor strength.'),
    'AI Infrastructure': (
        '', 'DC Computers',
        'Data center construction and computer production. A historical hardware proxy with substantial non-AI demand.'),
    'Semiconductors': (
        '', 'Chips SemiCap',
        'Physical output and production capacity. Capacity measures supply potential. SOX is a market comparison only.')
}
CHIPS = {'SOX', 'SemiCap', 'Chips', 'ISPPDR48'}
INFRA = set('DC Computers InfoEquip Software Elec ComputerCap SDA100RT SDH100RT SDB200RT'.split())
NEGATIVE = set('UNRATE ICSA CCSA U6RATE Duration WARNSUM HY IG implied_vol_tsy vix global_financial_stress commercial_paper_spread baa_spread_daily'.split())
DIRECT = set('RAMPOVER BTOS0700 RAMPOPEN RAMPANTH ANERATDI ANERACOI SDLLMTK'.split())
LEVELS = set('DC Computers Chips SemiCap ComputerCap InfoEquip Software Elec Buildings ExTech BusEq Nonres FactoryBuild CASSSHIP CPILFESL MUVINDEX ZRIOACUR TSAT TOTALSA Durables Nondurables Services FL24CFMA RealDisp ExTransfer WageBill AHETPI TEMPHELPS PAYEMS PrivateLevel INDDUOIS LEIlevel PERMIT HOUST HSN1F WALCL WRESBAL world_ebitda_ntm world_eps_ntm world_sales_ntm IPlevel LagLevel ETSLTOTL EPUSTOT SOX ANERATDI ANERACOI SDLLMTK SDA100RT SDH100RT SDB200RT ISPPDR48'.split())
MAX_AGE = {'Daily': 7, 'Intraday': 7, 'Weekly': 14, 'Biweekly': 24, 'Monthly': 50, 'Quarterly': 115}
NOTES = {
    'RAMPOVER': 'Paid subscriptions signal adoption. Avoid adding both vendor shares to the same basket.',
    'BTOS0700': 'Broader business use complements paid adoption. Check questionnaire changes.',
    'ANERATDI': 'Direct usage is valuable but the history is still short.',
    'DC': 'Direct construction spending includes non-AI facilities and price effects.',
    'Computers': 'Physical output adds a separate hardware channel.',
    'Chips': 'Factory output covers AI, consumer electronics and inventory cycles.',
    'SemiCap': 'Capacity tracks supply investment. It can grow while utilization falls.',
    'SOX': 'Equity valuation can move independently of physical output. Comparison only.',
    'ExTech': 'Excludes technology and vehicles. It is narrower than total non-AI capital spending.',
    'Buildings': 'Includes data centers. Inspect the overlap before combining groups.',
    'orders_mom': 'Broad factory pipeline. Some overlap with core capital goods is unavoidable.',
    'capex_mom': 'Core orders proxy equipment demand. Technology remains in scope.',
    'core_pce_mom': 'Broader consumption mix than CPI. Monitor overlap with core CPI.',
    'ISMPrices': 'Diffusion measure of price breadth, not the size of price increases.',
    'TOTALSA': 'Vehicle demand is sensitive to financing and inventories.',
    'UNRATE': 'Falling unemployment generally signals stronger labor demand.',
    'ICSA': 'Four weeks smooth weekly layoffs. Higher claims weaken the employment score.'
}


def plan(k, a):
    group = 'Semiconductors' if k in CHIPS else 'AI Infrastructure' if k in INFRA else a['group']
    release, ref, _ = GROUPS.get(group, ('', '', ''))
    freq = a['freq']
    if k in LEVELS:
        method = 'Symmetric growth'
    elif k in DIRECT or k == 'UNRATE':
        method = 'Change'
    elif k in ('ICSA', 'CCSA'):
        method = 'Average'
    elif k in ('AWHAETP', 'MfgHours'):
        method = 'Change'
    else:
        method = 'Average'
    n = {'Daily': 21, 'Intraday': 21, 'Weekly': 4, 'Biweekly': 6, 'Monthly': 3, 'Quarterly': 1}[freq]
    if k in ('ISMPrices', 'core_cpi_mom', 'core_pce_mom'):
        method = 'Average'
    eligible = a['cat'] in ('Daily', 'Release')
    return dict(group=group, break_date='2025-11-17' if k=='BTOS0700' else None, release=k in release.split(), reference=k in ref.split(),
                sign=-1 if k in NEGATIVE else 1, method=method, window=n, eligible=eligible,
                minimum=12 if k in DIRECT else 36, note=NOTES.get(k, a['why']))


def settings(catalog):
    plans = {k: plan(k, a) for k, a in catalog.items()}
    book = load_workbook(BOOK, read_only=True, data_only=True)
    if 'Index Selection' in book.sheetnames:
        for row in book['Index Selection'].iter_rows(min_row=5, values_only=True):
            k = row[0]
            if not k or k not in plans:
                continue
            g, rel, ref, sign = row[1], row[4], row[5], row[6]
            if g not in GROUPS and g not in ('Other / To Discuss', 'External reference'):
                raise ValueError(f'Unknown group for {k}: {g}')
            if sign not in ('+', '-') or rel not in ('Yes', 'No') or ref not in ('Yes', 'No'):
                raise ValueError(f'Check selection cells for {k}')
            if rel == 'Yes' and not plans[k]['eligible']:
                raise ValueError(f'{k} has no verified timing. Use the reference column only.')
            if g not in GROUPS and 'Yes' in (rel, ref):
                raise ValueError(f'Choose an index group for {k} first.')
            plans[k].update(group=g, release=rel == 'Yes', reference=ref == 'Yes', sign=1 if sign == '+' else -1)
    book.close()
    return plans


def monthly(rows, spec, freq, grid, dated):
    """Compute native features, then sample the last available signal at each cutoff."""
    if not rows:
        return {}
    f = pd.DataFrame(rows, columns=['ref', 'pub', 'x'])
    ref = pd.to_datetime(f.ref)
    f['when'] = pd.to_datetime(f.pub.fillna(f.ref) if dated else f.ref)
    if not f.when.is_monotonic_increasing:
        raise ValueError('Out-of-order publication dates require review.')
    gap = ref.diff().dt.days
    if freq in ('Monthly', 'Quarterly'):
        period = ref.dt.to_period('M' if freq == 'Monthly' else 'Q')
        broken = period.astype(int).diff().ne(1)
    elif freq in ('Weekly', 'Biweekly'):
        broken = ~gap.between(5, 9) if freq == 'Weekly' else ~gap.between(11, 17)
    else:
        broken = gap.gt(7)
    if spec.get('break_date'):
        before = ref < pd.Timestamp(spec['break_date'])
        broken |= before.ne(before.shift(1))
    x = f.x.astype(float)
    n = spec['window']
    kind = spec['method']
    lag = n if kind in ('Change', 'Symmetric growth') else n-1
    if kind == 'Symmetric growth':
        base = x.shift(n)
        signal = (200*(x-base)/(x+base)).where((x>0)&(base>0))
    elif kind == 'Change':
        signal = x.diff(n)
    else:
        signal = x.rolling(n).mean()
    blocks = broken.cumsum()
    f['signal'] = signal.where(blocks.eq(blocks.shift(lag)))
    latest = f.drop_duplicates('when', keep='last').set_index('when', drop=False)
    obs = latest.reindex(grid, method='ffill', tolerance=pd.Timedelta(days=MAX_AGE[freq]))
    y = obs.signal
    # Prior observations only. One month per slot, irrespective of source frequency.
    prior = y.shift(1).rolling(120, min_periods=spec['minimum'])
    std = prior.std()
    z = ((y-prior.mean())/std.where(std>1e-10)).clip(-3, 3)
    if spec.get('break_date'):
        cutoff = pd.Timestamp(spec['break_date'])
        post = y.where(grid >= cutoff).shift(1).rolling(120, min_periods=spec['minimum'])
        z.loc[grid>=cutoff] = ((y-post.mean())/post.std().where(post.std()>1e-10)).clip(-3,3)

    # Dampen excess noise in changes of standardized scores, never divide by raw volatility twice.
    fluct = z.diff().shift(1).rolling(36, min_periods=12).std()
    weight = 1/fluct.fillna(1).clip(.5, 2)
    def number(v):
        return round(float(v), 7) if pd.notna(v) and math.isfinite(v) else None
    return {day.strftime('%Y-%m-%d'): [number(value), number(score), number(w),
            stamp.strftime('%Y-%m-%d'), str(period), number(raw)]
            for day,value,score,w,stamp,period,raw in zip(grid,y,z,weight,obs.when,obs.ref,obs.x)
            if day.year>=2006 and pd.notna(stamp)}


def composite(series, keys, sign, risk=True):
    active = {k:v for k in keys if (v:=series.get(k)) and v[1] is not None}
    if len(active)<max(2,math.ceil(.6*len(keys))):
        return None, {}
    w = {k:(v[2] if risk else 1) for k,v in active.items()}
    total = sum(w.values())
    w = {k:v/total for k,v in w.items()}
    top = max(w,key=w.get)
    if w[top]>.5:
        factor = .5/(1-w[top])
        w = {k:(.5 if k==top else v*factor) for k,v in w.items()}
    return sum(w[k]*sign[k]*v[1] for k,v in active.items()), w


def analyze(folder, end, catalog, values):
    spec = settings(catalog)
    end = pd.Timestamp(end)
    grid = pd.date_range('1980-01-31', end, freq=pd.offsets.MonthEnd())
    if grid.empty or grid[-1]!=end:
        grid = grid.union(pd.DatetimeIndex([end]))
    dates = [day.strftime('%Y-%m-%d') for day in grid if day.year>=2006]
    if not dates:
        raise ValueError('Use a report end date in 2006 or later.')
    data = {}
    for k,a in catalog.items():
        opt = spec[k]
        item = dict(opt, name=a['name'], ticker=a['symbol'], freq=a['freq'], unit=a['unit'],
                    timing=a['cat'], team=a['decision'], what=a['what'], publisher=a.get('publisher','OpenAI'))
        for clock in ('release','reference'):
            raw = clock=='reference'
            if not raw and not opt['eligible']:
                continue
            if raw and a['cat']=='Daily':
                item['referenceData'] = item['releaseData']
                continue
            rows = values.get('raw_'+k if raw and a['cat']=='Release' else k, [])
            s = monthly(rows, opt, a['freq'], grid, not raw)
            item[clock+'Data'] = [s.get(date) for date in dates]
        data[k]=item
    series = {}
    summary = []
    for g in GROUPS:
        for clock in ('release','reference'):
            keys = [k for k,v in spec.items() if v['group']==g and v[clock]]
            if not keys:
                continue
            scores=[]
            for j in range(len(dates)):
                snapshots={k:data[k][clock+'Data'][j] for k in keys}
                score,w=composite(snapshots,keys,{k:spec[k]['sign'] for k in keys})
                scores.append(score)
            series[g+' | '+clock]=scores
            valid=[j for j,v in enumerate(scores) if v is not None]
            summary.append([g,clock,len(keys),len(valid),dates[valid[0]] if valid else None,
                            dates[valid[-1]] if valid else None,scores[-1]])
    report=folder/'analysis'
    report.mkdir(exist_ok=True)
    frame=pd.DataFrame(series, index=pd.to_datetime(dates))
    frame.index.name='Date'
    frame.reset_index().to_parquet(report/'monthly_scores.parquet',index=False)
    overview=pd.DataFrame(summary,columns=['Group','Clock','Inputs','Months','First','Last','Current'])
    print(overview.round(2).to_string(index=False))
    run=json.loads((folder/'.cache'/'run.json').read_text(encoding='utf8'))
    payload=dict(book=hashlib.sha256(BOOK.read_bytes()).hexdigest(), token=run['token'], dates=dates, items=data, groups={g:v[2] for g,v in GROUPS.items()},
                 scores=series, end=dates[-1], partial=not end.is_month_end)
    (report/'signals.json').write_text(json.dumps(payload,allow_nan=False,ensure_ascii=False,separators=(',',':')),encoding='utf8')
    return payload


if __name__ == '__main__':
    folder,end,catalog,values,_=read_run()
    analyze(folder,end,catalog,values)
