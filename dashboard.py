"""Build the offline explorer using the review workbook and local Bloomberg data."""
from collections import Counter, defaultdict
from datetime import date, timedelta
import gzip
import json
import math
import os
from pathlib import Path
from urllib.parse import quote

from openpyxl import load_workbook
import pandas as pd
from plotly.offline import get_plotlyjs

from pull_data import CFG, Desktop, bounds, load

ROOT = Path(__file__).resolve().parent
BOOK = ROOT / 'Economic_Indicator_Review.xlsx'
# Confirmed joint releases in workbook sources [6] and [7].
JOINT = {'2026-01-23': {'2025-10', '2025-11'}, '2026-04-30': {'2026-02', '2026-03'}}

UNITS = {}
for unit, keys in {
    'USD mn': 'DC Buildings FactoryBuild WALCL WRESBAL',
    'USD bn': 'InfoEquip Software Nonres CICRTOT WageBill Trade TIC',
    '%': 'RAMPOVER RAMPOPEN RAMPANTH BTOS0700 ChatGPT capex_mom durable_mom orders_mom construction_mom FactoryProd core_cpi_mom core_pce_mom cpi_mom pce_mom PPI cpi_yoy core_cpi_yoy pce_yoy core_pce_yoy CorePPI ImportPx TRUFUSFZ BPPXALLY real_pce_mom RetailEx retail_mom NominalPCE RetailNoAuto REDSWYOY OPENCOUS PersIncome HourlyMoM Saving PayYoY INDDWUSY WGTROVRA UNRATE JTSJOR JTSQUR CIVPART U6RATE LEImom gdp_advance ip_mom TCU 5y_5y_US_inflation_expectations Y2 us_10_yr us_real_yield IG HY CEI USPHTMOM MTIBCHNG MWINCHNG AAIIBULL GDGCAFJP',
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

# Chatterji et al. (2026), OpenAI Signals v3.0, CC BY 4.0.
# https://openai.com/signals/data-download/ • US work-related share x 100, month end.
# Public snapshot through September 2026. These are reference months only.
CHATGPT = [51.4, 51.7, 47.0, 45.3, 44.2, 41.5, 41.2, 40.6, 39.6, 38.9, 36.5, 34.9, 32.9, 33.1, 35.1, 36.4, 35.1, 32.1, 33.3, 33.9, 34.2, 34.6, 32.0, 31.2, 31.2, 30.5, 33.1]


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
    for cells in main.iter_rows(min_row=2, max_col=19):
        r = [cell.value for cell in cells]
        if not r[1]:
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
            id=key, group=group, name=r[1], symbol=r[2] if key != 'ChatGPT' else 'OpenAI Signals',
            freq=r[3], initial=r[6], survey=r[7], lei=r[9], ecs=r[10], role=r[10].split(' • ')[0],
            sur=r[11], other=r[12], industry=r[13], kind=kind,
            industryNote=info[1] if len(info) > 1 else 'See workbook.',
            timing=r[14], decision=r[15], wsl=r[16], what=r[17], why=r[18], added7=r[2] in additions,
            field=e[3], basis=basis, cat=category, origin='Existing' if e[2] == 'Existing' else 'New',
            proof=e[23], test=e[22], hist=hist, caution=h[14], unit=UNITS.get(key, 'index'),
            rate=key in RATES)
    book.close()
    if len(catalog) != len(checks):
        raise ValueError('Indicator and audit sheets have different series counts.')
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
        if key == 'ChatGPT':
            dates = pd.date_range('2024-07-31', periods=len(CHATGPT), freq=pd.offsets.MonthEnd())
            points = [[iso(day), None, v] for day, v in zip(dates, CHATGPT) if iso(day) <= end]
            if points:
                values[key] = points
            else:
                skip(key, 'No public observations for the requested period.')
            continue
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


def build(folder, end, offline=False, refresh=False):
    catalog = load_catalog()
    queries = dict(catalog, SPXeps=dict(symbol='SPX Index', name='Forward EPS', field='BEST_EPS • 1BF'),
                   SPXtrail=dict(symbol='SPX Index', name='Trailing EPS', field='TRAIL_12M_EPS'))
    values, missing = history(queries, folder, end, offline, refresh)
    items = [dict(meta, values=values[key]) for key, meta in catalog.items() if key in values]
    if not any(a['id'] != 'ChatGPT' for a in items):
        raise RuntimeError('No Bloomberg data available. Check login, entitlements and the configured end date.')
    eps = values.get('SPXeps', [])
    data = dict(items=items, missing=missing, eps=eps, eps3=growth(eps, 3),
                forward=growth(eps, 12), trail=growth(values.get('SPXtrail'), 12))
    page = (ROOT / 'explorer.html.in').read_text(encoding='utf8')
    for months in (240, 120, 60, 24, 12, 6):
        start = pd.Timestamp(end) - pd.DateOffset(months=months) + pd.Timedelta(days=1)
        page = page.replace(f'__START{months}__', iso(start))
    try:
        book_url = quote(Path(os.path.relpath(BOOK, folder)).as_posix())
    except ValueError:  # Output is on a different Windows drive.
        book_url = BOOK.as_uri()
    page = page.replace('__END__', end).replace('__BOOK__', book_url)
    payload = json.dumps(data, ensure_ascii=False, allow_nan=False, separators=(',', ':')).replace('</', '<\\/')
    dest = folder / 'Indicator_Explorer.html'
    tmp = dest.with_suffix('.partial')
    tmp.write_text(page.replace('__PLOTLY__', get_plotlyjs()).replace('__DATA__', payload), encoding='utf8')
    tmp.replace(dest)
    print(f'Built {len(items)} indicators at {dest}')
    return dest


if __name__ == '__main__':
    config, _ = load(CFG)
    build(ROOT / config['output_dir'], bounds(config)[1])
