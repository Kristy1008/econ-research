"""Build the offline explorer using the review workbook and local Bloomberg data."""
from collections import Counter, defaultdict
from datetime import date, timedelta
import gzip
import json
import math
import os
from pathlib import Path
from urllib.parse import quote

if __name__ == '__main__':
    from main import ensure_packages
    ensure_packages(offline=True)

from openpyxl import load_workbook
import pandas as pd
from plotly.offline import get_plotlyjs

from pull_data import CFG, Desktop, bounds, load

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / 'dashboard_assets'
BOOK = ROOT / 'Economic_Indicator_Review.xlsx'
# Confirmed joint releases in workbook sources [6] and [7].
JOINT = {'2026-01-23': {'2025-10', '2025-11'}, '2026-04-30': {'2026-02', '2026-03'}}

UNITS = {}
for unit, keys in {
    'USD mn': 'DC Buildings FactoryBuild WALCL WRESBAL',
    'USD bn': 'InfoEquip Software Nonres CICRTOT WageBill Trade TIC',
    '%': 'RAMPOVER RAMPOPEN RAMPANTH BTOS0700 capex_mom durable_mom orders_mom construction_mom FactoryProd core_cpi_mom core_pce_mom cpi_mom pce_mom PPI cpi_yoy core_cpi_yoy pce_yoy core_pce_yoy CorePPI ImportPx TRUFUSFZ BPPXALLY real_pce_mom RetailEx retail_mom NominalPCE RetailNoAuto REDSWYOY OPENCOUS PersIncome HourlyMoM Saving PayYoY INDDWUSY WGTROVRA UNRATE JTSJOR JTSQUR CIVPART U6RATE LEImom gdp_advance ip_mom TCU 5y_5y_US_inflation_expectations Y2 us_10_yr us_real_yield IG HY CEI USPHTMOM MTIBCHNG MWINCHNG AAIIBULL GDGCAFJP',
    'cost index': 'ANERACOI',
    'price index': 'SDLLMTK',
    'rental rate': 'SDA100RT SDH100RT SDB200RT',
    'spot price': 'ISPPDR48',
    'months': 'ABCOCBIT',
    'USD': 'ZRIOACUR',
    'travelers': 'TSAT',
    'million SAAR': 'TOTALSA ETSLTOTL',
    'real USD bn': 'Durables Nondurables Services RealDisp ExTransfer',
    'reported level': 'CFRSCART',
    'flights': 'FL24CFMA',
    'USD / hour': 'AHETPI',
    'thousand': 'payroll_change ICSA PvtJobs CCSA TEMPHELPS PAYEMS PrivateLevel ADP USMMMNCH ADPUWKLY',
    'hours': 'AWHAETP MfgHours',
    'weeks': 'Duration',
    'reported total': 'WARNSUM',
    'ratio': 'ISMratio',
    'thousand SAAR': 'PERMIT HOUST HSN1F',
    'price': 'fed_fund_futures',
    'bp': 'commercial_paper_spread baa_spread_daily',
    'estimate': 'world_ebitda_ntm world_eps_ntm world_sales_ntm',
    'reported output': 'EPUSTOT',
}.items():
    UNITS.update(dict.fromkeys(keys.split(), unit))
RATES = set('capex_mom durable_mom orders_mom construction_mom FactoryProd core_cpi_mom core_pce_mom cpi_mom pce_mom PPI cpi_yoy core_cpi_yoy pce_yoy core_pce_yoy CorePPI ImportPx TRUFUSFZ BPPXALLY real_pce_mom RetailEx retail_mom NominalPCE RetailNoAuto CICRTOT REDSWYOY OPENCOUS PersIncome HourlyMoM PayYoY INDDWUSY WGTROVRA payroll_change PvtJobs ADP USMMMNCH ADPUWKLY LEImom gdp_advance ip_mom CEI USPHTMOM MTIBCHNG MWINCHNG GDGCAFJP'.split())


def iso(value):
    return value.strftime('%Y-%m-%d') if isinstance(value, date) else None


def load_catalog():
    book = load_workbook(BOOK, data_only=True)
    main = book['Economic Indicator Review']
    audit = book['10Y Release Checks']
    coverage = book['History and Release Dates']
    additions = {r[3] for r in book['ECSU and WSL'].values if r[4] == 'Added'}
    # Use name + ticker, since the same equity ticker has multiple forecast fields.
    checks = {(r[0], r[1]): r for r in list(audit.values)[3:]}
    ranges = {(r[0], r[1]): r for r in list(coverage.values)[3:]}
    catalog = {}
    group = ''
    for cells in main.iter_rows(min_row=2, max_col=20):
        r = [cell.value for cell in cells]
        if not r[1] or r[2] in (None, "—"):
            continue
        group = r[0] or group
        pair = (r[1], r[2])
        if pair not in checks or pair not in ranges:
            raise ValueError(f'Check the indicator name and ticker across worksheets: {pair}')
        e, h = checks[pair], ranges[pair]
        key = e[24]
        if not key.replace('_', '').isalnum() or key in catalog or r[13] not in ('Yes', 'No'):
            raise ValueError(f'Unexpected ID or industry flag in the workbook: {key}')
        basis = e[4]
        if basis == 'Release' and not e[3].startswith('ACTUAL_RELEASE'):
            raise ValueError(f'No actual release field for {key}')
        category = 'Release' if basis == 'Release' else (
            'Calendar' if r[5] == 'Calendar only' else
            'Daily' if basis == 'Daily' and r[5] == 'N/A' else 'Unverified')
        hist = dict(field=h[2].split()[0], first=iso(h[3]), last=iso(h[4]), nraw=h[5],
                    kind=basis, firstpub=iso(h[8]), lastpub=iso(h[9]), npair=h[10], gap=h[11])
        comment = cells[13].comment
        info = comment.text.splitlines() if comment else []
        kind = info[0] if info and r[13] == 'Yes' else 'Unconfirmed'
        catalog[key] = dict(
            id=key, group=group, name=r[1], symbol=r[2],
            freq=r[3], initial=r[6], survey=r[7], lei=r[9], ecs=r[10], role=r[10].split(' • ')[0],
            sur=r[11], other=r[12], industry=r[13], kind=kind,
            industryNote=info[1] if len(info) > 1 else 'See workbook.',
            publisher=r[19], timing=r[14], decision=r[15], wsl=r[16], what=r[17], why=r[18], added7=r[2] in additions,
            field=e[3], basis=basis, cat=category, origin='Existing' if e[2] == 'Existing' else 'New',
            proof=e[23], test=e[22], hist=hist, caution=h[14], unit=UNITS.get(key, 'index'),
            rate=key in RATES)
    if len(catalog) != sum(ticker not in (None, "—") for _, ticker in checks):
        raise ValueError('Indicator and audit sheets have different series counts.')
    # Keep non-Bloomberg references at the bottom and outside Desktop requests.
    if ('US ChatGPT work-related message share', '—') in checks:
        public = [[iso(month), None, value] for month, _, value in book['Sources and Methods'].values
                  if isinstance(month, date) and isinstance(value, (float, int))]
        if public:
            catalog['ChatGPT'] = dict(
                id='ChatGPT', group='External reference', name='US ChatGPT work-related message share',
                symbol='OpenAI Signals', freq='Monthly', initial='N/A', survey='N/A',
                lei='—', ecs='—', role='—', sur='—', other='—', industry='No', kind='Unconfirmed',
                industryNote='No employer industry is reported.', timing='Coincident', decision='Benchmark',
                wsl='—', what='Share of US consumer ChatGPT messages classified as work-related.',
                why='Tracks the mix of tasks. The share can rise even if total message volume falls.',
                added7=False, field='Work share', basis='Period', cat='Unverified', origin='External',
                proof='OpenAI Signals v3.0', test='The Bloomberg audit does not apply.',
                hist=dict(field='OpenAI Signals', first=public[0][0], last=public[-1][0],
                          kind='Period', nraw=len(public), firstpub=None),
                caution='Public monthly snapshot. A Bloomberg equivalent is unconfirmed.',
                unit='%', rate=False, values=public)
    book.close()
    return catalog


def keyed(rows, field):
    values = {}
    for row in rows:
        day = iso(row['date'])
        if day and row.get(field) is not None and math.isfinite(row[field]):
            if day in values and values[day] != row:
                raise ValueError(f'Conflicting Bloomberg observations for {day}')
            values[day] = row
    return values


def releases(key, periods, events, end):
    linked = {}
    for ref, entry in periods.items():
        raw = entry.get('ECO_RELEASE_DT')
        if not raw:
            continue
        stamp = str(int(raw))
        if len(stamp) == 8:
            pub = date(int(stamp[:4]), int(stamp[4:6]), int(stamp[6:])).isoformat()
            if pub <= end:
                linked[ref] = pub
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


def history(catalog, folder, end, offline=False, refresh=False):
    """Save successful pulls by field. Recheck the last year on a new end date."""
    cache = folder / '.cache' / 'explorer'
    cache.mkdir(parents=True, exist_ok=True)
    work = defaultdict(list)
    values, missing = {}, []

    def skip(key, message):
        print(f"Skipped {key}: {message}", flush=True)
        missing.append(catalog[key]['name'])

    for key, meta in catalog.items():
        label = meta['field']
        signature = [meta['symbol'], label]
        file = cache / (key + '.json.gz')
        start, carry = '1900-01-01', []
        if file.exists() and not refresh:
            with gzip.open(file, 'rt', encoding='utf8') as stream:
                saved = json.load(stream)
            if saved['signature'] == signature:
                if saved['end'] >= end:
                    rows = [r for r in saved['records'] if (r[1] or r[0]) <= end]
                    if rows:
                        values[key] = rows
                    else:
                        skip(key, 'No cached observations in this window.')
                    continue
                start = (date.fromisoformat(saved['end']) - timedelta(days=366)).isoformat()
                carry = [r for r in saved['records'] if max(r[0], r[1] or '') < start]
        if offline:
            skip(key, 'Missing cache or requested end date exceeds saved history.')
            continue
        work[label, start].append((key, file, signature, carry))
    if work:
        with Desktop() as api:
            for (label, start), jobs in work.items():
                field, _, stage = label.partition(' • ')
                opts = {}
                if stage:
                    option = 'BEST_FPERIOD_OVERRIDE' if stage == '1BF' else 'RELEASE_STAGE_OVERRIDE'
                    opts[option] = stage
                event = field == 'ACTUAL_RELEASE'
                fields = [field, 'ECO_RELEASE_DT'] if event else [field]
                for offset in range(0, len(jobs), 10):
                    batch = jobs[offset:offset+10]
                    tickers = [j[2][0] for j in batch]
                    # Some surveys report before the reference month has ended.
                    upper = iso(pd.Timestamp(end) + pd.offsets.MonthEnd(0)) if event else end
                    rows, errors = api.fetch(tickers, fields, opts, start, upper)
                    if event:
                        checks, failures = api.fetch(tickers, [field], dict(opts, RELEASE_DATE_OVERRIDE='1'), start, end)
                        errors.update(failures)
                    for key, file, signature, carry in batch:
                        ticker = signature[0]
                        if ticker in errors:
                            skip(key, errors[ticker])
                            continue
                        parts = keyed(rows.get(ticker, []), field)
                        if event:
                            new = releases(key, parts, keyed(checks.get(ticker, []), field), end)
                        else:
                            new = [[dt, None, row[field]] for dt, row in sorted(parts.items()) if dt <= end]
                        if not new:
                            skip(key, 'No eligible history in Bloomberg response.')
                            continue
                        values[key] = carry + new
                        tmp = file.with_suffix('.partial')
                        with gzip.open(tmp, 'wt', encoding='utf8') as stream:
                            json.dump(dict(signature=signature, end=end, records=values[key]), stream)
                        tmp.replace(file)
                    print(f'Loaded {len(values)} of {len(catalog)} dashboard series and benchmarks.', flush=True)
    return values, missing


def growth(rows, months):
    if not rows:
        return []
    series = pd.Series({pd.Timestamp(dt): v for dt, _, v in rows}).sort_index()
    lag = series.index - pd.DateOffset(months=months)
    base = series.reindex(lag, method='ffill', tolerance='7D').to_numpy()
    change = (100 * (series / base - 1)).where(base > 0).dropna()
    return [[iso(t), None, float(v)] for t, v in change.items()]


def forward_outcomes(values, end):
    """Outcomes are keyed by decision quarter, never by the predictor's reference month."""
    last = pd.Timestamp(end)
    dates = pd.date_range('1900-03-31', last, freq=pd.offsets.QuarterEnd())

    def snapshots(key):
        s = pd.Series({pd.Timestamp(d): v for d, _, v in values.get(key, [])}, dtype=float)
        if s.empty:
            return pd.Series(index=dates, dtype=float)
        return s.sort_index().reindex(dates, method='ffill', tolerance='7D')

    price, eps = snapshots('SPXprice'), snapshots('SPXeps')
    series = {'spx': price, 'eps': eps, 'pe': price / eps.where(eps > 0)}
    targets = pd.DataFrame(index=dates)
    for label, level in series.items():
        for q in (1, 2, 4):
            targets[label + str(3*q)] = 100 * (level.shift(-q) / level.where(level > 0) - 1)
    for name, key, periods in [('gdp', 'gdp_advance', [3]), ('lei', 'LEImom', [1, 2, 3])]:
        actual = {pd.Timestamp(d): (pd.Timestamp(pub), v) for d, pub, v in values.get(key, []) if pub}
        def outcome(cutoff):
            prints = [actual.get(cutoff + pd.offsets.MonthEnd(i)) for i in periods]
            if any(p is None or not cutoff < p[0] <= last for p in prints):
                return None
            if name == 'gdp':
                return prints[0][1]
            return 100 * (math.prod(1 + p[1] / 100 for p in prints) - 1)
        targets[name] = [outcome(dt) for dt in dates]
    return [[iso(dt), row.dropna().to_dict()] for dt, row in targets.dropna(how='all').iterrows()]


def load_inputs(folder, end, offline, refresh):
    catalog = load_catalog()
    queries = dict({k: a for k, a in catalog.items() if a['origin'] != 'External'},
                   SPXprice=dict(symbol='SPX Index', name='S&P 500 price', field='PX_LAST'),
                   SPXeps=dict(symbol='SPX Index', name='Forward EPS', field='BEST_EPS • 1BF'),
                   SPXtrail=dict(symbol='SPX Index', name='Trailing EPS', field='TRAIL_12M_EPS'))
    values, missing = history(queries, folder, end, offline, refresh)
    return catalog, values, missing


def prepare(folder, end, offline=False, refresh=False):
    print('Preparing full indicator histories, S&P 500 price and EPS benchmarks ...', flush=True)
    _, values, missing = load_inputs(folder, end, offline, refresh)
    if not values:
        raise RuntimeError('No chart data available. Check Bloomberg Desktop and permissions.')
    marker = folder / '.cache' / 'explorer' / 'as_of.txt'
    marker.write_text(end, encoding='utf8')
    print(f'Cached {len(values)} chart inputs through {end}. Unavailable: {len(missing)}.')


def build(folder, end, offline=True, refresh=False):
    catalog, values, missing = load_inputs(folder, end, offline, refresh)
    for key, item in catalog.items():
        if item['origin'] == 'External':
            public = [row for row in item['values'] if row[0] <= end]
            if public:
                values[key] = public
    items = [dict(meta, values=values[key]) for key, meta in catalog.items() if key in values]
    if not any(a['origin'] != 'External' for a in items):
        raise RuntimeError('No Bloomberg data available. Check login, entitlements and the configured end date.')
    eps = values.get('SPXeps', [])
    spx = values.get('SPXprice', [])
    estimates = {day: v for day, _, v in eps if v > 0}
    pe = [[day, None, price / estimates[day]] for day, _, price in spx if day in estimates]
    data = dict(items=items, missing=missing, pe=pe,
                outcomes=forward_outcomes(values, end), eps=eps, eps3=growth(eps, 3),
                forward=growth(eps, 12), trail=growth(values.get('SPXtrail'), 12))
    return write_pages(folder, end, data)

# Editorial shortlist. XLSX results apply only to the exact feature and target.
# Current paired outcomes are calculated from the local pull in both pages.
IDEAS = [
    ('commercial_paper_spread', 'eps', 'Latest',
     'Short-term funding costs',
     'A widening spread can make working capital more expensive. Watch for weaker earnings estimates as borrowing costs rise. A brief liquidity squeeze can also unwind before profits change.'),
    ('pce_yoy', 'pe', '3M accel.',
     'Inflation momentum',
     'Compare the latest three published year-over-year inflation rates with the previous three. Faster inflation can raise discount rates and compress multiples. Check whether a few inflation shocks dominate.'),
    ('EMPIRE', 'gdp', 'Latest',
     'Factory conditions in New York',
     'This survey can flag changes in orders and production early. Services and other regions can diverge. Check how much forecast accuracy changes when 2020 and 2021 are removed.'),
    ('world_sales_ntm', 'eps', 'Growth',
     'Global sales expectations',
     'Growth over 21 observations captures changes in the global revenue outlook. Currency moves, the rolling forecast horizon and US constituents can all contribute.'),
    ('ism_manufacturing_pmi', 'eps', '3M change',
     'Factory momentum',
     'The three-month change measures whether manufacturing conditions are improving. A recovery in orders may support revenue before companies report, while margins can still weaken.'),
    ('Bloomberg', 'eps', 'Latest',
     'US economic surprises',
     'A positive surprise means data beat expectations. A weak economy can still beat a low forecast. Compare this series with the level of activity before drawing an earnings conclusion.'),
    ('UNRATE', 'eps', 'Latest',
     'A check on simple correlation',
     'A high unemployment rate can coincide with depressed earnings estimates before a rebound. Compare the rank correlation with incremental forecast accuracy to assess this base effect.'),
    ('HY', 'pe', '5D mean',
     'High-yield credit spreads',
     'A wide option-adjusted spread may coincide with equity multiple compression. A subsequent rebound can produce a positive association even while credit remains stressed.'),
    ('ISMPrices', 'pe', 'Latest',
     'Breadth of input cost pressures',
     'This survey measures how many manufacturers report rising prices. Broader cost pressure can coincide with higher expected rates. The index does not measure the size of each price rise.'),
    ('fed_fund_futures', 'pe', '21D accel.',
     'Policy expectations',
     'The front-month futures price moves inversely to expected rates. Contract rolls and month-to-date policy realizations can affect changes in price momentum.'),
    ('CFNAI', 'gdp', '3M accel.',
     'Changes in national activity momentum',
     'This index combines many activity series. Acceleration compares two successive shifts in three-month averages. A rebound from an unusually low base can reverse quickly.'),
    ('ISMPrices', 'gdp', '3M trend',
     'Demand or supply pressure',
     'Compare adjacent three-month averages. Strong demand can push prices and output up together. Supply constraints can produce the opposite pattern.'),
    ('core_pce_yoy', 'lei', '6M mean',
     'Inflation persistence',
     'Six months of core PCE inflation smooths monthly noise. Persistent pressure may precede weaker leading indicators through restrictive policy. The LEI is a secondary business-cycle benchmark.')
]


def research_notes(catalog, end):
    # Keep the workbook assessment separate from the updated descriptive statistics.
    frozen = {}
    if end >= '2026-12-16':
        book = load_workbook(BOOK, read_only=True, data_only=True)
        if '20Y Tests' in book.sheetnames:
            for row in book['20Y Tests'].iter_rows(min_row=5, values_only=True):
                name, _, target, feature = row[:4]
                frozen[name, target, feature] = dict(q=row[12], gain=row[13], sensitivity=row[14])
        book.close()
    ideas = []
    for key, target, feature, title, note in IDEAS:
        if key not in catalog:
            continue
        n, _, kind = feature.partition(' ')
        mode = {'Latest': 'level', 'Growth': 'growth'}.get(n, 'acc' if kind == 'accel.' else kind)
        size = int(n[:-1]) if kind else None
        label = {'eps': 'EPS', 'pe': 'P/E', 'gdp': 'GDP', 'lei': 'LEI'}[target]
        ideas.append(dict(id=key, target=target, feature=feature, mode=mode, size=size,
                          title=title, note=note, audit=frozen.get((catalog[key]['name'], label, feature))))
    return ideas


def write_pages(folder, end, data):
    catalog = {a['id']: a for a in data['items']}
    ideas = research_notes(catalog, end)
    keys = {idea['id'] for idea in ideas}
    plotly = get_plotlyjs()
    try:
        book_url = quote(Path(os.path.relpath(BOOK, folder)).as_posix())
    except ValueError:
        book_url = BOOK.as_uri()

    def asset(name):
        return (ASSETS / name).read_text(encoding='utf8')

    def write(template, filename, contents):
        page = asset(template).replace('__COMMON_JS__', asset('analysis.js'))
        if '__RESEARCH_JS__' in page:
            page = page.replace('__RESEARCH_JS__', asset('forward.js'))
        for months in (240, 120, 60, 24, 12, 6):
            start = pd.Timestamp(end) - pd.DateOffset(months=months) + pd.Timedelta(days=1)
            page = page.replace(f'__START{months}__', iso(start))
        page = page.replace('__END__', end).replace('__BOOK__', book_url)
        payload = json.dumps(dict(contents, ideas=ideas), ensure_ascii=False,
                             allow_nan=False, separators=(',', ':')).replace('</', '<\\/')
        dest = folder / filename
        tmp = dest.with_suffix('.partial')
        tmp.write_text(page.replace('__PLOTLY__', plotly).replace('__DATA__', payload), encoding='utf8')
        tmp.replace(dest)
        print(f'Built {dest}')
        return dest

    write('explorer.html.in', 'Indicator_Explorer.html', data)
    overview = dict(items=[catalog[k] for k in sorted(keys)], outcomes=data['outcomes'],
                    missing=data['missing'], count=len(catalog))
    return write('summary.html.in', 'Summary.html', overview)


if __name__ == '__main__':
    config, _ = load(CFG)
    folder = ROOT / config['output_dir']
    marker = folder / '.cache' / 'explorer' / 'as_of.txt'
    if not marker.exists():
        raise SystemExit('Run pull_data.py first to prepare the full chart history.')
    end = marker.read_text(encoding='utf8').strip()
    if config.get('end_date') not in (None, 'auto') and bounds(config)[1] != end:
        raise SystemExit('The end date changed. Run pull_data.py before building the dashboard.')
    print(f'Using local chart history through {end}.')
    build(folder, end)
