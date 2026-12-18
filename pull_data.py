"""Cache Bloomberg data once. Write reference histories separately from dated prints."""
import argparse
from collections import Counter, defaultdict
from datetime import date, timedelta
import gzip
import json
import math
from pathlib import Path
import sys
import time

if __name__ == '__main__':
    from dashboard_assets.runtime import ensure_packages
    ensure_packages('--offline' in sys.argv)

import pandas as pd
import yaml
from openpyxl import load_workbook
import xlsxwriter

CFG = Path(__file__).with_name('config.yml')


def load(path=CFG):
    config = yaml.safe_load(path.read_text(encoding='utf8'))
    config.setdefault('output_dir', 'data')
    return config


def bounds(config, start_override=None, end_override=None, today=None):
    yesterday = (today or date.today()) - timedelta(days=1)
    start = start_override or config.get("start_date")
    end = end_override or config.get("end_date", "auto")
    if end is None or end == "auto":
        end = yesterday
        while end.weekday() >= 5:
            end -= timedelta(days=1)
    try:
        start, end = date.fromisoformat(str(start)), date.fromisoformat(str(end))
    except ValueError as exc:
        raise ValueError("Use YYYY-MM-DD for start_date and YYYY-MM-DD or auto for end_date.") from exc
    if start > end or end > yesterday:
        raise ValueError("Use an ordered date range ending yesterday or earlier.")
    return start.isoformat(), end.isoformat()


class Desktop:
    def __enter__(self):
        import blpapi
        self.b = blpapi
        self.session = blpapi.Session()
        if not self.session.start() or not self.session.openService("//blp/refdata"):
            self.session.stop()
            raise ConnectionError("Sign in to Bloomberg Desktop and check API access.")
        self.service = self.session.getService("//blp/refdata")
        return self

    def __exit__(self, *args):
        self.session.stop()

    def responses(self, req):
        self.session.sendRequest(req)
        until = time.monotonic() + 120
        while time.monotonic() < until:
            event = self.session.nextEvent(1000)
            if event.eventType() not in (self.b.Event.RESPONSE, self.b.Event.PARTIAL_RESPONSE):
                continue
            for msg in event:
                response = msg.toPy()
                if response.get("responseError"):
                    raise RuntimeError("Bloomberg request failed. Check Desktop access and overrides.")
                yield response
            if event.eventType() == self.b.Event.RESPONSE:
                return
        raise TimeoutError("Bloomberg did not complete the request.")

    @staticmethod
    def apply_overrides(req, overrides):
        for k, v in overrides.items():
            ov = req.getElement("overrides").appendElement()
            ov.setElement("fieldId", k)
            ov.setElement("value", str(v))

    def fetch(self, tickers, fields, overrides, start, end):
        req = self.service.createRequest("HistoricalDataRequest")
        for t in tickers:
            req.append("securities", t)
        for f in fields:
            req.append("fields", f)
        req.set("startDate", start.replace("-", ""))
        req.set("endDate", end.replace("-", ""))
        req.set("periodicitySelection", "DAILY")
        req.set("nonTradingDayFillOption", "ACTIVE_DAYS_ONLY")
        self.apply_overrides(req, overrides)
        data, errors = defaultdict(list), {}
        for response in self.responses(req):
            q = response.get("securityData", {})
            ticker = q.get("security")
            if ticker not in tickers:
                # Bloomberg may normalize multiple spaces in a security name.
                i = q.get("sequenceNumber", -1)
                if not 0 <= i < len(tickers):
                    raise RuntimeError("Unexpected Bloomberg security identifier")
                ticker = tickers[i]
            if q.get("securityError"):
                errors[ticker] = q["securityError"].get("category", "Security error")
            elif q.get("fieldExceptions"):
                errors[ticker] = "Unavailable fields " + ", ".join(
                    z["fieldId"] for z in q["fieldExceptions"])
            elif "fieldData" in q:
                data[ticker].extend(q["fieldData"])
        return data, errors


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
    for cells in main.iter_rows(min_row=2, max_col=22):
        r = [cell.value for cell in cells]
        if not any(r[:3]):
            continue
        if r[1]=='US ChatGPT work-related message share' and r[2]=='—':
            continue
        if not r[1] or r[2] in (None, "—"):
            raise ValueError(f'Incomplete indicator name or ticker on review row {cells[0].row}')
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
            id=key, group=group, name=r[1], symbol=r[2],surveyFamily=r[21] or '',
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
                id='ChatGPT', group='External reference', surveyFamily='', name='US ChatGPT work-related message share',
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
    # The full pull follows the review sheet, independent of the Include flag.
    reviewed=[row[1] for row in list(main.values)[1:] if row[1]]
    if Counter(reviewed)!=Counter(i['name'] for i in catalog.values()):
        raise ValueError('Every review row requires a Bloomberg field or an explicit external series.')
    for row in book['Stage 1 Selection'].iter_rows(min_row=5,values_only=True):
        if row[0] and row[0] not in ('real_income_proxy','real_wage_proxy'):
            if row[0] not in catalog or row[10]!=catalog[row[0]]['symbol']:
                raise ValueError(f'Check the selection against the full review sheet for {row[0]}.')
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


# Multi-period initial reports confirmed in the agency archive (see docs/Stage1.md).
# No date is manufactured here. Each member must supply this date via ECO_RELEASE_DT.
BULLETINS = {
    '2013-11-26': (('permits_default',), ('2013-09', '2013-10')),
    '2013-12-04': (('HSN1F',), ('2013-09', '2013-10')),
    # Census NRS initial estimates for adjacent months. Both Bloomberg
    # reference rows must share the date and the later print must match.
    '2026-01-13': (('HSN1F',), ('2025-09', '2025-10')),
    '2026-02-20': (('HSN1F',), ('2025-11', '2025-12')),
    '2026-05-05': (('HSN1F',), ('2026-02', '2026-03')),
    '2025-12-23': (('ip_mom',), ('2025-10', '2025-11')),
    '2026-01-21': (('construction_mom',), ('2025-09', '2025-10')),
    '2026-02-27': (('construction_mom',), ('2025-11', '2025-12')),
    '2026-05-07': (('construction_mom',), ('2026-02', '2026-03')),
    '2025-12-16': (('payroll_change', 'HourlyMoM', 'AWHAETP', 'PvtJobs', 'USMMMNCH'),
                   ('2025-10', '2025-11')),
    '2026-01-22': (('core_pce_mom', 'pce_mom', 'real_pce_mom', 'PersIncome',
                    'pce_yoy', 'core_pce_yoy', 'NominalPCE'), ('2025-10', '2025-11')),
    '2019-03-01': (('PersIncome',), ('2018-12', '2019-01')),
    '2019-04-29': (('core_pce_mom', 'pce_mom', 'real_pce_mom', 'pce_yoy',
                    'core_pce_yoy', 'NominalPCE'), ('2019-02', '2019-03')),
    '2013-12-18': (('HOUST',), ('2013-09', '2013-10', '2013-11')),
    '2026-01-09': (('HOUST',), ('2025-09', '2025-10')),
    '2026-02-18': (('HOUST',), ('2025-11', '2025-12')),
    '2026-04-29': (('HOUST',), ('2026-02', '2026-03')),
}

# Both series appeared on the same day, but continuing claims lag by one week.
CLAIMS_BULLETINS = {
    ('2025-11-20', key): tuple(str(day.date()) for day in pd.date_range(start, periods=8, freq='7D'))
    for key, start in [('ICSA', '2025-09-26'), ('CCSA', '2025-09-19')]
}
# These conservative floors are within the verified parent history. Do not use a
# proxy after first-print coverage starts, including gaps inside the A history.
BRIDGES = {
    'ism_orders': ('ism_manufacturing_pmi', '1996-10', '2016-01'),
    'ConsumerExp': ('CONF', '1997-02', '2017-01'),
    'real_pce_mom': ('core_pce_mom', '2005-05', '2015-02'),
}

# First regular monthly release using the matching published detail, not the
# start of backfilled PX_LAST history. See docs/Stage1.md for archive links.
AI_INPUTS = {
    'Chips': ('ip_mom', '2015-07', 'IPCUSOES Index'),
    'Computers': ('ip_mom', '2002-11', 'IPNECOMP Index'),
    'DC': ('construction_mom', '2024-05', 'CNSTPRDA Index'),
}


def joint_members(key, pub):
    if key == 'LEImom':
        return set(JOINT.get(pub, ()))
    if (pub, key) in CLAIMS_BULLETINS:
        return set(CLAIMS_BULLETINS[pub, key])
    if key == 'PERMIT' and pub == '2013-11-26':
        key = 'permits_default'
    names, periods = BULLETINS.get(pub, ((), ()))
    return set(periods) if key in names else set()


def event_rows(catalog, values, end):
    """Keep separate rows for every period. A is authoritative on overlaps."""
    rows = []
    for key, item in catalog.items():
        if item['cat'] != 'Release':
            continue
        used = set()
        for ref, pub, value in values.get(key, []):
            if not pub or pub > end:
                continue
            if ref in used:
                raise ValueError(f'Duplicate matched print for {key} {ref}')
            used.add(ref)
            source = 'Matched ACTUAL_RELEASE'
            if key == 'capex_mom' and ref < '2015-10':
                source = 'Default ACTUAL_RELEASE + durable advance date'
            if joint_members(key, pub):
                source = 'Joint bulletin + ACTUAL_RELEASE'
            # Census calls the September sales figure revised in the joint report.
            revised = key == 'HSN1F' and ref[:7] == '2013-09' and pub == '2013-12-04'
            if revised:
                source = 'Joint bulletin, revised September figure'
            rows.append([key, ref, pub, value, 'B' if revised else 'A', source, key])
        if key not in BRIDGES:
            continue
        parent, floor, stop = BRIDGES[key]
        parents = {ref[:7]: pub for ref, pub, _ in values.get(parent, []) if pub and pub <= end}
        for ref, _, value in values.get('raw_' + key, []):
            period = ref[:7]
            if floor <= period < stop and ref not in used and period in parents:
                rows.append([key, ref, parents[period], value, 'B', 'Revised PX_LAST + parent date', parent])
    for key, (parent, floor, ticker) in AI_INPUTS.items():
        if catalog[key]['symbol'] != ticker or catalog[key]['field'] != 'PX_LAST':
            raise ValueError(f'Review the published detail for {key} before changing its source.')
        dates = {ref[:7]: day for ref, day, _ in values.get(parent, []) if day and day <= end}
        for ref, _, value in values.get(key, []):
            month = ref[:7]
            if month >= floor and month in dates:
                rows.append([key, ref, dates[month], value, 'B', 'Revised PX_LAST + parent date', parent])
    frame = pd.DataFrame(rows, columns=['id', 'reference', 'published', 'value', 'tier', 'source', 'parent'])
    # Both legs are first prints. A real measure is available only when both are public.
    for new, nominal, price in [('real_income_proxy','PersIncome','pce_mom'),
                                 ('real_wage_proxy','HourlyMoM','cpi_mom')]:
        def leg(k):
            return frame[(frame.id == k) & (frame.tier == 'A')].set_index('reference')
        pairs = leg(nominal).join(leg(price).add_suffix('_price'), how='inner', validate='one_to_one')
        if new == 'real_income_proxy':
            pairs = pairs[pairs.published == pairs.published_price]
        extra = pd.DataFrame(dict(id=new, reference=pairs.index,
                 published=pairs[['published','published_price']].max(axis=1).values,
                 value=(pairs.value-pairs.value_price).round(8).values, tier='A-derived',
                 source='MoM difference in percentage points', parent=nominal+' - '+price))
        frame = pd.concat([frame, extra], ignore_index=True)
    if frame.duplicated(['id', 'reference']).any() or (frame.published > end).any():
        raise ValueError('Event grid contains duplicates or dates beyond the cutoff')
    return frame.sort_values(['id', 'reference']).reset_index(drop=True)


def patch_legacy(catalog, values, folder, end, offline):
    """Old caches rejected all duplicate event dates. Repair only affected slices."""
    cache = folder / '.cache' / 'explorer'
    requests = []
    bulletins = list(BULLETINS.items()) + [
        (pub, ((key,), refs)) for (pub, key), refs in CLAIMS_BULLETINS.items()
    ]
    for pub, (names, refs) in bulletins:
        if pub > end:
            continue
        for k in names:
            if k not in values:
                continue
            have = {r[:len(refs[0])] for r, d, _ in values[k] if d == pub}
            if set(refs) - have:
                requests.append((k, pub, refs))
    if not requests or offline:
        return
    with Desktop() as api:
        for key, pub, refs in requests:
            t = catalog[key]['symbol']
            start = min(refs)[:7] + '-01'
            stop = str((pd.Timestamp(max(refs)[:7] + '-01') + pd.offsets.MonthEnd()).date())
            raw, er = api.fetch([t], ['ACTUAL_RELEASE', 'ECO_RELEASE_DT'], {}, start, stop)
            bydate, er2 = api.fetch([t], ['ACTUAL_RELEASE'], {'RELEASE_DATE_OVERRIDE': 1}, pub, pub)
            if er or er2:
                print('Check joint release', key, pub, er, er2)
                continue
            events = releases(key, keyed(raw[t], 'ACTUAL_RELEASE'),
                              keyed(bydate[t], 'ACTUAL_RELEASE'), end)
            repair = [row for row in events if row[1] == pub]
            if len(repair) != len(refs):
                print('Joint release not fully resolved', key, pub)
                continue
            # Reuse the complete file even for a historical end date.
            file = cache / (key + '.json.gz')
            with gzip.open(file, 'rt', encoding='utf8') as stream:
                saved = json.load(stream)
            merged = {r[0]: r for r in saved['records']}
            merged.update({r[0]: r for r in repair})
            saved['records'] = [merged[k] for k in sorted(merged)]
            tmp = file.with_suffix('.partial')
            with gzip.open(tmp, 'wt', encoding='utf8') as stream:
                json.dump(saved, stream)
            tmp.replace(file)
            values[key] = [r for r in saved['records'] if r[1] <= end]


def early_capex(catalog, values, folder, end, offline, refresh):
    # Later default releases can be revised full reports. Only extend BEFORE
    # the fixed start of P coverage, on matching advance durable-goods dates.
    cache = folder / '.cache' / 'explorer' / 'capex_advance_2010_15.json'
    tickers = [catalog[k]['symbol'] for k in ('capex_mom','durable_mom')]
    saved = json.loads(cache.read_text()) if cache.exists() else {}
    if not offline and (refresh or saved.get('tickers') != tickers or not saved.get('records')):
        with Desktop() as api:
            raw, err = api.fetch(tickers, ['ACTUAL_RELEASE','ECO_RELEASE_DT'], {},
                                 '2010-06-01', '2015-09-30')
            checks, err2 = api.fetch(tickers, ['ACTUAL_RELEASE'], {'RELEASE_DATE_OVERRIDE':'1'},
                                     '2010-06-01', '2015-11-24')
        if not err and not err2:
            cap, durable = [releases('advance', keyed(raw[t], 'ACTUAL_RELEASE'),
                                      keyed(checks[t], 'ACTUAL_RELEASE'), '2015-11-24')
                            for t in tickers]
            allowed = {(r, d) for r, d, _ in durable}
            saved = dict(tickers=tickers, records=[v for v in cap if tuple(v[:2]) in allowed])
            cache.write_text(json.dumps(saved))
    if saved.get('tickers') != tickers:
        print('Early capital goods extension unavailable.')
        return
    combined = {r[0]: r for r in saved['records'] if r[0] < '2015-10' and r[1] <= end}
    combined.update({r[0]: r for r in values.get('capex_mom', [])})
    values['capex_mom'] = [combined[k] for k in sorted(combined)]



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
    approved = set()
    for pub, count in counts.items():
        required = joint_members(key, pub)
        if not required or len(required) != count:
            continue
        members = sorted(r for r, day in linked.items() if day == pub)
        if {r[:len(next(iter(required)))] for r in members} != required:
            continue
        v = events.get(pub, {}).get('ACTUAL_RELEASE')
        if key == 'LEImom' or (v is not None and math.isclose(
                v, periods[members[-1]]['ACTUAL_RELEASE'], abs_tol=1e-9)):
            approved.add(pub)
    result = []
    for ref, pub in sorted(linked.items()):
        value = periods[ref]['ACTUAL_RELEASE']
        other = events.get(pub, {}).get('ACTUAL_RELEASE')
        dual = counts[pub] == 1 and other is not None and math.isclose(
            value, other, rel_tol=1e-8, abs_tol=1e-9)
        if dual or pub in approved:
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
                # Keep enough overlap for revisions and late reports.
                start = (date.fromisoformat(saved['end']) - timedelta(days=366)).isoformat()
                # The release-date query and reference-period query use different clocks.
                # Keep anything outside either refresh window. A delayed release can
                # have an older reference period and still be inside the date window.
                carry = [r for r in saved['records'] if min(r[0], r[1] or r[0]) < start]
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
                        if not new and not carry:
                            skip(key, 'No eligible history in Bloomberg response.')
                            continue
                        joined = {r[0]: r for r in carry}
                        joined.update({r[0]: r for r in new})
                        values[key] = [joined[day] for day in sorted(joined)]
                        tmp = file.with_suffix('.partial')
                        with gzip.open(tmp, 'wt', encoding='utf8') as stream:
                            json.dump(dict(signature=signature, end=end, records=values[key]), stream)
                        tmp.replace(file)
                    print(f'Loaded {len(values)} of {len(catalog)} dashboard series and benchmarks.', flush=True)
    return values, missing


BENCHMARKS = {
    'SPXprice': dict(symbol='SPX Index', name='S&P 500 price', field='PX_LAST'),
    'SPXeps': dict(symbol='SPX Index', name='Forward EPS', field='BEST_EPS • 1BF'),
    'SPXtrail': dict(symbol='SPX Index', name='Trailing EPS', field='TRAIL_12M_EPS')
}


def load_inputs(folder, end, offline, refresh):
    catalog = load_catalog()
    queries = {k: a for k, a in catalog.items() if a['origin'] != 'External'}
    queries.update(BENCHMARKS)
    queries.update({'raw_' + k: dict(v, field='PX_LAST') for k, v in catalog.items() if v['cat'] == 'Release'})
    values, missing = history(queries, folder, end, offline, refresh)
    for key, item in catalog.items():
        if item['origin'] == 'External':
            values[key] = [r for r in item['values'] if r[0] <= end]
    patch_legacy(catalog, values, folder, end, offline)
    early_capex(catalog, values, folder, end, offline, refresh)
    return catalog, values, missing


def pull_coverage(catalog, values, start, end):
    """Count distinct workbook inputs, including different fields on the same security."""
    records=[]
    for key,item in {**catalog, **BENCHMARKS}.items():
        release=item.get('cat')=='Release'
        raw=values.get('raw_'+key if release else key, [])
        history=[ref for ref,_,_ in raw if start<=ref<=end]
        dated=values.get(key,[]) if release else []
        records.append(dict(ID=key,Indicator=item['name'],Ticker=item['symbol'],
            Series='Benchmark' if key in BENCHMARKS else 'External snapshot' if item['origin']=='External' else 'Bloomberg',
            Field='PX_LAST' if release else item['field'],SurveyFamily=item.get('surveyFamily',''),
            Observations=len(history),First=min(history,default=None),Last=max(history,default=None),
            ReleaseField=item['field'] if release else None,
            MatchedReleases=sum(start<=day<=end for _,day,_ in dated) if release else None))
    return pd.DataFrame(records)


def wide(catalog, values, start, end, dated):
    columns = {}
    for key, item in catalog.items():
        if dated and item['cat'] not in ('Daily', 'Release'):
            continue
        ref_field = not dated and item['cat'] == 'Release'
        rows = values.get('raw_' + key if ref_field else key, [])
        # For a joint bulletin keep the newest reference month in a wide cell.
        # The record-level cache retains every matching reference month.
        series = {}
        for ref, pub, value in rows:
            day = pub if dated and item['cat'] == 'Release' else ref
            if day and start <= day <= end:
                series[day] = value
        if item['name'] in columns:
            raise ValueError('Duplicate indicator name: ' + item['name'])
        columns[item['name']] = pd.Series(series, dtype=float)
    frame = pd.DataFrame(columns).sort_index()
    frame.index = pd.to_datetime(frame.index)
    frame.index.name = 'Date'
    return frame


def export(folder, stem, frame, catalog):
    from datetime import datetime
    tmp = folder / (stem + '.partial')
    frame.reset_index().to_parquet(tmp, index=False)
    tmp.replace(folder / (stem + '.parquet'))
    groups = defaultdict(list)
    for item in catalog.values():
        if item['name'] in frame:
            groups['Survey Data' if item['surveyFamily'] else item['group']].append(item['name'])
    with xlsxwriter.Workbook(str(tmp), {'constant_memory': True}) as wb:
        header = wb.add_format({'bold': True, 'bg_color': '#163449', 'font_color': 'white',
                                'text_wrap': True, 'valign': 'vcenter', 'align': 'center'})
        dt = wb.add_format({'num_format': 'yyyy-mm-dd', 'font_color': '#1E5566'})
        num = wb.add_format({'num_format': '#,##0.0###'})
        for group, columns in groups.items():
            tab = wb.add_worksheet(group.replace('/', '-')[:31])
            panel = frame[columns].dropna(how='all')
            tab.freeze_panes(1, 1)
            tab.set_row(0, 54)
            tab.set_column(0, 0, 15)
            tab.set_column(1, len(columns), 25)
            tab.write_row(0, 0, ['Date', *columns], header)
            for i, row in enumerate(panel.itertuples(name=None), 1):
                tab.write_datetime(i, 0, row[0].to_pydatetime(), dt)
                for j, val in enumerate(row[1:], 1):
                    if math.isfinite(val):
                        tab.write_number(i, j, val, num)
    dest = folder / (stem + '.xlsx')
    try:
        tmp.replace(dest)
    except PermissionError:
        dest = folder / (stem + datetime.now().strftime('_%Y%m%d_%H%M%S.xlsx'))
        tmp.replace(dest)
        print('Output workbook locked. Saved a separate copy.')
    print(f'{dest} • {len(frame)} dates • {len(frame.columns)} indicators')


def read_run():
    config = load()
    folder = ROOT / config['output_dir']
    manifest = folder / '.cache' / 'run.json'
    if not manifest.exists():
        raise SystemExit('Run pull_data.py before building reports.')
    run = json.loads(manifest.read_text(encoding='utf8'))
    end = run['end']
    if config.get('end_date') not in (None, 'auto') and bounds(config)[1] != end:
        raise SystemExit('The configured end date changed. Run pull_data.py.')
    catalog, values, missing = load_inputs(folder, end, True, False)
    if any(run['catalog'].get(k) != [a['symbol'], a['field']] for k, a in catalog.items()):
        raise SystemExit('The reviewed series changed. Run pull_data.py.')
    return folder, end, catalog, values, missing


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--offline', action='store_true', help='Use the saved history only')
    parser.add_argument('--refresh', action='store_true', help='Refetch all histories')
    args = parser.parse_args()
    if args.offline and args.refresh:
        parser.error('Select either offline or refresh.')
    config = load()
    start, end = bounds(config)
    folder = ROOT / config['output_dir']
    catalog, values, missing = load_inputs(folder, end, args.offline, args.refresh)
    required=set(catalog)|set(BENCHMARKS)|{'raw_'+k for k,a in catalog.items() if a['cat']=='Release'}
    absent=sorted(k for k in required if not values.get(k))
    if missing or absent:
        raise SystemExit('Incomplete pull. Previous exports retained. Check the Bloomberg session, '
                         'entitlements and cache for '+', '.join(absent or missing))
    coverage=pull_coverage(catalog,values,start,end)
    print('Full pull by source',coverage.Series.value_counts().to_dict())
    print('Series with observations in the export window:',int(coverage.Observations.gt(0).sum()),'of',len(coverage))
    for stem, dated in [('all_indicators', False), ('economic_data', True)]:
        panel = wide(catalog, values, start, end, dated)
        if panel.empty:
            raise SystemExit('No data in the requested export period.')
        export(folder, stem, panel, catalog)
        for col in panel.columns[panel.isna().all()]:
            print(f'Empty in {stem} • {col}')
    events = event_rows(catalog, values, end)
    events.to_parquet(folder / 'release_events.parquet', index=False)
    print('Release events by tier', events.tier.value_counts().to_dict())
    manifest = folder / '.cache' / 'run.json'
    from uuid import uuid4
    run = dict(end=end, start=start, token=uuid4().hex, missing=missing,
               catalog={k: [a['symbol'], a['field']] for k, a in catalog.items()})
    manifest.write_text(json.dumps(run), encoding='utf8')
    print(f'Cached through {end}. Missing requests: {len(missing)}. Run build_dashboard.py or analyze.py.')


if __name__ == '__main__':
    main()
