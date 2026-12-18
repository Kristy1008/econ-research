"""Build the optional, offline indicator and outcome explorer."""
from datetime import date
import json
import math
import os
from pathlib import Path
from urllib.parse import quote

if __name__ == '__main__':
    from dashboard_assets.runtime import ensure_packages
    ensure_packages(offline=True)

from openpyxl import load_workbook
import pandas as pd
from plotly.offline import get_plotlyjs

from pull_data import ASSETS, BOOK, ROOT, iso, load, load_catalog, read_run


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


def saved_scores(panel, meta):
    """Expose each saved column with a distinct ID, separate from Bloomberg inputs."""
    info = panel.attrs
    order = list(dict.fromkeys(["Overall", "Overall ex AI", *info["groups"],
                                *info["subgroups"], "Activity", *info["selected"], *panel]))
    for key in order:
        data = panel[key].dropna()
        if key in ("Overall", "Overall ex AI", "Activity"):
            section = "Scores · Overall"
        elif key in info["groups"]:
            section = "Scores · Groups"
        elif key in info["subgroups"]:
            section = "Scores · Subgroups"
        elif key in info["selected"]:
            section = "Scores · Components"
        else:
            section = "Scores · Other indicators"
        label = meta["series"].get(key, {}).get("name", key)
        path = []
        parent = info["parents"].get(key)
        while parent and parent != "Overall":
            path.insert(0, parent)
            parent = info["parents"].get(parent)
        detail = {
            "Overall": "Equal shares for available groups. Inflation enters with a minus sign.",
            "Overall ex AI": "Excludes AI Infrastructure and equally weights the remaining available groups. Inflation enters negatively.",
            "Activity": "Average of eligible growth groups, excluding inflation.",
        }.get(key, " / ".join(path + [label]))
        yield dict(
            id="score_" + key.replace(" ", "_"), group=section,
            name=label + " · score", symbol=key, field="Saved score", unit="points",
            cat="Score", basis="Score", freq="Monthly", origin="Model", rate=False,
            what=detail, why="Saved by main.py with the A+B basket. Browser edits in Economic Conditions are separate.",
            settings=f'{info["lookback"]}m history · {info["smoothing"]}m input smoothing · ±{info["cap"]} cap',
            decision="Included" if key in info["selected"] else "Monitor" if key in meta["series"] else "Composite",
            role="—", wsl="—", industry="No", timing="Variable", surveyFamily="",
            hist=dict(field="Score", nraw=len(data)), values=[[iso(t), None, float(v)] for t, v in data.items()])


def read_bundle(bundle):
    """Read one completed pull and its matching main.py snapshot, offline."""
    meta = json.loads((bundle / "metadata.json").read_text(encoding="utf8"))
    if not meta.get("pull_id") or not (bundle / "benchmarks.parquet").exists():
        raise SystemExit("This pull predates the market comparison. Run pullPY.py and main.py once.")
    score_file = bundle / "scores.parquet"
    if not score_file.exists():
        raise SystemExit("Run main.py after pullPY.py to save the scores.")
    panel = pd.read_parquet(score_file, engine="pyarrow")
    end = meta["end"]
    if (panel.attrs.get("pull_id") != meta["pull_id"] or panel.empty
            or iso(panel.index[-1]) != end or not panel.index.is_monotonic_increasing
            or not panel.index.is_unique):
        raise SystemExit("Saved scores do not match the latest pull. Run main.py again.")
    catalog = load_catalog()
    raw = pd.read_parquet(bundle / "observations.parquet")
    benchmarks = pd.read_parquet(bundle / "benchmarks.parquet")
    events = pd.read_parquet(bundle / "events.parquet")
    # Preserve the explorer's original first-print view for underlying releases.
    releases = {key: list(rows[["reference", "published", "value"]].itertuples(index=False, name=None))
                for key, rows in events[events.tier == "A"].groupby("id")}

    def observations(series):
        return [[str(d), None, float(v)] for d, v in series.dropna().items()]

    values = {key: observations(benchmarks[key]) for key in benchmarks}
    for key, item in catalog.items():
        if item["origin"] == "External":
            values[key] = [r for r in item["values"] if r[0] <= end]
        elif item["cat"] == "Release":
            values[key] = releases.get(key, [])
        elif key in raw:
            values[key] = observations(raw[key])
    print(f"Read {score_file} through {end}")
    return end, catalog, values, meta["missing"], list(saved_scores(panel, meta))


def build(require_scores=False):
    folder = ROOT / load()["output_dir"]
    pointer = folder / "us_activity" / "latest.txt"
    bundle = pointer.parent / pointer.read_text().strip() if pointer.is_file() else None
    if bundle and (require_scores or (bundle / "scores.parquet").exists()):
        end, catalog, values, missing, items = read_bundle(bundle)
    elif require_scores:
        raise SystemExit("Run pullPY.py, then main.py before dashboard.py.")
    else:
        folder, end, catalog, values, missing = read_run()
        items = []
    items.extend(dict(meta, values=values[key]) for key, meta in catalog.items() if values.get(key))
    if not any(a['origin'] != 'External' for a in items):
        raise RuntimeError('No Bloomberg data available. Check login, entitlements and the configured end date.')
    eps = values.get('SPXeps', [])
    spx = values.get('SPXprice', [])
    estimates = {day: v for day, _, v in eps if v > 0}
    pe = [[day, None, price / estimates[day]] for day, _, price in spx if day in estimates]
    data = dict(items=items, missing=missing, pe=pe, spx=spx, spxYoY=growth(spx, 12),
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
    return write('summary.html.in', 'Forecast_Examples.html', overview)


if __name__ == '__main__':
    build()
