"""Edit start_date and end_date in config.yml, save it, then run this file.
The Excel and Parquet exports share one date panel with missing values left blank.
Keep data/.cache for incremental updates. Requires Bloomberg Desktop, blpapi,
pandas, pyarrow, pyyaml and xlsxwriter.
"""
import argparse
from collections import defaultdict
from datetime import date, datetime, timezone, timedelta
from hashlib import sha256
import json
import math
from pathlib import Path
import re
import shutil
import time

if __name__ == "__main__":
    import sys
    from main import ensure_packages
    ensure_packages("--offline" in sys.argv or "--plan" in sys.argv)

import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq
import yaml

CFG = Path(__file__).with_name("config.yml")
META = b"bbg_acquisition_v1"
RAW = ["stream", "layout", "provider_date", "value", "provider_release_date",
       "survey_median", "survey_n", "collected_utc", "version", "ticker", "field"]
DATES = ["provider_date", "provider_release_date", "reference_period", "observation_date",
         "actual_release_date", "calendar_candidate", "comparison_date"]
SECTIONS = {"daily": "index", "releases": "release", "calendar_checked": "calendar"}

# Display names only. Keep config IDs stable for cache lookups and report links.
HEADERS = {
    # Daily surprise indices
    "citi_economic_surprise_index_us": "Citi US Economic Surprise Index",
    "Bloomberg": "Bloomberg US Economic Surprise Index",
    "BEGrowth": "Bloomberg Economics US Growth Surprise",
    "BEInflation": "Bloomberg Economics US Inflation Surprise",
    "Industry": "Bloomberg US Industrial Sector Surprise Index",
    "Housing": "Bloomberg US Housing and Real Estate Surprise Index",
    "Households": "Bloomberg US Household Sector Surprise Index",
    "Surveys": "Bloomberg US Surveys and Business Cycle Surprise Index",
    "Retail": "Bloomberg US Retail and Wholesale Surprise Index",
    "Labor": "Bloomberg US Labor Market Surprise Index",
    # Rates, credit and risk
    "fed_fund_futures": "Fed Funds Futures Price (Front Month)",
    "5y_5y_US_inflation_expectations": "US 5-Year Breakeven Inflation Rate 5 Years Forward (%)",
    "us_10_yr": "US 10-Year Treasury Yield (%)",
    "commercial_paper_spread": "US 3-Month Commercial Paper Spread (bps)",
    "us_real_yield": "US 10-Year Treasury Real Yield (TIPS, %)",
    "baa_spread_daily": "US 10-Year Baa Corporate Bond Spread (bps)",
    "Y2": "US 2-Year Treasury Yield (%)",
    "IG": "Bloomberg US Investment Grade Corporate Bond OAS (%)",
    "HY": "Bloomberg US High Yield Corporate Bond OAS (%)",
    "global_financial_stress": "BofA Global Financial Stress Index",
    "implied_vol_tsy": "ICE BofA MOVE Index (US Treasury Implied Volatility)",
    "bofa_flow": "BofA Global Financial Stress Index - Flows",
    "bofa_liquidity_risk": "BofA Global Financial Stress Index - Liquidity Risk",
    "vix": "Cboe VIX Index (S&P 500 Implied Volatility)",
    # Global estimates
    "world_ebitda_ntm": "MSCI World Consensus EBITDA (Next 12 Months)",
    "world_eps_ntm": "MSCI World Consensus Earnings per Share (Next 12 Months)",
    "world_sales_ntm": "MSCI World Consensus Sales (Next 12 Months)",
    # Business surveys
    "ism_manufacturing_pmi": "US ISM Manufacturing PMI",
    "ism_services_pmi": "US ISM Services PMI",
    "china_headline_pmi": "China NBS Manufacturing PMI",
    "ism_orders": "US ISM Manufacturing New Orders Index",
    "GACDFSA066MSFRBPHI": "Philadelphia Fed Manufacturing Survey - General Activity Index",
    "BACTSAMFRBDAL": "Dallas Fed Texas Manufacturing Survey - General Business Activity Index",
    "CONF": "Conference Board US Consumer Confidence Index",
    "NFIB": "NFIB US Small Business Optimism Index",
    "EMPIRE": "New York Fed Empire State Manufacturing Survey - General Business Conditions Index",
    "CHICAGO": "MNI Chicago Business Barometer (Chicago PMI)",
    "new_export_orders_chinese_pmi": "China NBS Manufacturing PMI - New Export Orders",
    "ism_inventories": "US ISM Manufacturing Inventories Index",
    # Inflation
    "pce_yoy": "US PCE Price Index (YoY %)",
    "core_pce_yoy": "US Core PCE Price Index (YoY %)",
    "cpi_yoy": "US Consumer Price Index (CPI, YoY %, NSA)",
    "core_cpi_yoy": "US Core CPI Excluding Food and Energy (YoY %, NSA)",
    "CPILFESL": "US Core CPI Excluding Food and Energy (Index Level, SA)",
    "cpi_mom": "US Consumer Price Index (CPI, MoM %, SA)",
    "core_cpi_mom": "US Core CPI Excluding Food and Energy (MoM %, SA)",
    "core_pce_mom": "US Core PCE Price Index (MoM %, SA)",
    # Growth and activity
    "ip_mom": "US Industrial Production (MoM %)",
    "durable_mom": "US Durable Goods New Orders (Preliminary, MoM %)",
    "orders_mom": "US Factory New Orders (MoM %)",
    "capex_mom": "US Nondefense Capital Goods Orders Excluding Aircraft (Preliminary, MoM %)",
    "construction_mom": "US Construction Spending (MoM %)",
    "TCU": "US Total Capacity Utilization (%)",
    "CFNAI": "Chicago Fed National Activity Index (CFNAI)",
    "gdp_advance": "US Real GDP Growth (Advance, QoQ Annualized %)",
    # Consumption and housing
    "real_pce_mom": "US Real Personal Consumption Expenditures (MoM %)",
    "TOTALSA": "US Total Vehicle Sales (Millions, SAAR)",
    "PERMIT": "US Housing Units Authorized by Building Permits (Preliminary, Thousands, SAAR)",
    "HOUST": "US Housing Starts (Thousands, SAAR)",
    "HSN1F": "US New Single-Family Home Sales (Thousands, SAAR)",
    "retail_mom": "US Retail and Food Services Sales (MoM %)",
    # Labor
    "UNRATE": "US Unemployment Rate (U-3, %)",
    "ICSA": "US Weekly Initial Jobless Claims (Thousands, SA)",
    "CCSA": "US Weekly Continuing Jobless Claims (Thousands, SA)",
    "JTSQUR": "US JOLTS Quits Rate (%)",
    "JTSJOR": "US JOLTS Job Openings Rate (%)",
    "CIVPART": "US Labor Force Participation Rate (%)",
    "AWHAETP": "US Average Weekly Hours - All Private Employees",
    "U6RATE": "US Broad Labor Underutilization Rate (U-6, %)",
    "payroll_change": "US Nonfarm Payrolls - Monthly Change (Thousands)",
    "PAYEMS": "US Nonfarm Payrolls - Total Employment (Thousands)",
    "TEMPHELPS": "US Temporary Help Services Employment (Thousands)",
    "AHETPI": "US Average Hourly Earnings - Private Production and Nonsupervisory Workers (USD)",
    # Federal Reserve balance sheet
    "WALCL": "Federal Reserve Total Assets (USD Millions)",
    "WRESBAL": "Reserve Balances at Federal Reserve Banks (USD Millions)",
}


class UniqueLoader(yaml.SafeLoader):
    """A repeated ticker ID or category must not silently replace earlier settings."""
    def construct_mapping(self, node, deep=False):
        result = super().construct_mapping(node, deep)
        if len(result) != len(node.value):
            raise ValueError(f"Duplicate YAML key near line {node.start_mark.line + 1}")
        return result


WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
LIST_FIELD = "ECO_RELEASE_DT_LIST"


def calendar_matches(r, dates):
    """Accept only a unique Bloomberg issue within one day of a valid period end."""
    candidates = defaultdict(set)
    for issued in dates:
        issue = date.fromisoformat(issued)
        if "week_ending" in r:
            # H.4.1 cannot be published before the reference day is complete.
            ref = issue - timedelta(days=1)
            if WEEKDAYS[ref.weekday()] == r["week_ending"]:
                candidates[ref.isoformat()].add(issued)
        else:
            for delta in (-1, 0, 1):
                ref = issue + timedelta(days=delta)
                if (ref + timedelta(days=1)).day == 1:
                    candidates[ref.isoformat()].add(issued)
    return {ref: next(iter(ds)) for ref, ds in candidates.items() if len(ds) == 1}


def release_lists(items, ledger, start, end, client=None):
    """Refresh historical Bloomberg calendars. Offline mode uses only saved vendor lists."""
    levels = [r for r in items.values() if r["kind"] == "calendar"]
    if not levels:
        return
    saved = {p["stream"]: p for p in ledger if p["layout"] == LIST_FIELD}
    if client is not None:
        live = client.release_dates([r["ticker"] for r in levels], start, end)
        print(f"Refreshed Bloomberg {LIST_FIELD} for {len(levels)} securities.")
    for r in levels:
        key = stream_id(r)
        entry = saved.get(key)
        dates = set(entry["dates"]) if entry else set()
        if client is not None:
            # A corrected or removed calendar entry must supersede the old date.
            current = live.get(r["ticker"], set())
            dates = {d for d in dates if d < start or d > end} | current
            if entry is None:
                entry = dict(stream=key, layout=LIST_FIELD, ticker=r["ticker"], id=r["id"])
                ledger.append(entry)
            entry.update(dates=sorted(dates), status="Calendar", start=start, end=end,
                         collected_utc=datetime.now(timezone.utc).isoformat(timespec="seconds"))
        r["dates"] = calendar_matches(r, dates)
        if not any(start <= d <= end for d in r["dates"].values()):
            print(f"{r['id']}: no eligible Bloomberg release dates in this window.")


def within_one_day(reference, issued):
    return bool(issued) and abs((date.fromisoformat(issued) - date.fromisoformat(reference)).days) <= 1


def load(path):
    config = yaml.load(path.read_text(encoding="utf-8"), Loader=UniqueLoader)
    if not isinstance(config, dict):
        raise ValueError("Expected a YAML mapping")
    unknown = set(config) - set(SECTIONS) - {"start_date", "end_date", "output_dir", "batch_size"}
    if unknown:
        raise ValueError(f"Unknown config settings: {unknown}. Check the current config.yml.")
    config.setdefault("batch_size", 12)
    config.setdefault("output_dir", "data")
    if not 1 <= config["batch_size"] <= 50:
        raise ValueError("batch_size must be between 1 and 50")
    items, mapped = {}, set()
    for section, kind in SECTIONS.items():
        for category, rows in (config.get(section) or {}).items():
            if not isinstance(category, str) or not category.strip() or not isinstance(rows, dict):
                raise ValueError(f"Check the category and variables in {section}")
            for key, spec in rows.items():
                if (not isinstance(key, str) or not re.fullmatch(r"[A-Za-z0-9_]+", key)
                        or key.lower() == "date" or key in items):
                    raise ValueError(f"Invalid, repeated or reserved column ID {key!r}")
                options = {"ticker": spec} if isinstance(spec, str) else spec
                allowed = {"index": {"field", "overrides"}, "release": {"frequency", "overrides"},
                           "calendar": {"report", "week_ending"}}[kind]
                if not isinstance(options, dict) or set(options) - allowed - {"ticker"}:
                    raise ValueError(f"Check settings for {key}")
                ticker = options.get("ticker")
                if not isinstance(ticker, str) or not ticker.strip():
                    raise ValueError(f"Missing ticker for {key}")
                if not isinstance(options.get("overrides", {}), dict):
                    raise ValueError(f"Expected Bloomberg overrides for {key}")
                if "RELEASE_DATE_OVERRIDE" in options.get("overrides", {}):
                    raise ValueError("The collector controls RELEASE_DATE_OVERRIDE")
                r = dict(options, id=key, category=category, kind=kind)
                if kind == "release":
                    if r.setdefault("frequency", "M") not in ("W", "M", "Q"):
                        raise ValueError(f"Invalid frequency for {key}")
                elif kind == "calendar":
                    if ("report" in r) == ("week_ending" in r):
                        raise ValueError(f"Specify one report or week_ending for {key}")
                    if "week_ending" in r and r["week_ending"] not in WEEKDAYS:
                        raise ValueError(f"Invalid week_ending for {key}")
                    if "report" in r:
                        report = items.get(r["report"], {})
                        if report.get("kind") != "release" or report["frequency"] != "M":
                            raise ValueError(f"{key} needs a configured monthly release as its report")
                    r["dates"] = {}
                code = stream_id(r)
                if code in mapped:
                    raise ValueError(f"Duplicate Bloomberg stream for {key}")
                mapped.add(code)
                items[key] = r
    if not items:
        raise ValueError("No variables configured")
    return config, items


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


def request_spec(r, layout):
    overrides = dict(r.get("overrides", {}))
    if r["kind"] == "release":
        fields = ["ACTUAL_RELEASE"]
        if layout == "check":
            overrides["RELEASE_DATE_OVERRIDE"] = "1"
        else:
            fields.append("ECO_RELEASE_DT")
        if r.get("survey"):
            fields.append("BN_SURVEY_MEDIAN")
            if layout != "check":
                fields.append("BN_SURVEY_NUMBER_OBSERVATIONS")
    else:
        fields = [r.get("field", "PX_LAST")]
    return fields, overrides


def stream_id(r):
    # A category or label edit never changes the request identity.
    signature = json.dumps([r["ticker"], request_spec(r, "source")], sort_keys=True)
    return sha256(signature.encode()).hexdigest()[:24]


def reuse_cached_fields(items, ledger):
    """Older caches included poll fields on ten releases. Preserve their stream IDs on updates."""
    known = {p["stream"] for p in ledger}
    for r in items.values():
        if (r["kind"] == "release" and stream_id(r) not in known
                and stream_id(dict(r, survey=True)) in known):
            r["survey"] = True


def day(x):
    if x is None or pd.isna(x):
        return None
    if isinstance(x, (int, float)):
        x = str(int(x))
    return pd.Timestamp(x).date().isoformat()


def number(x):
    if x is None or pd.isna(x):
        return None
    v = float(x)
    if not math.isfinite(v):
        raise ValueError("Non-finite Bloomberg response")
    return v


def normalize(r, layout, rows, start, end):
    field = request_spec(r, layout)[0][0]
    result = {}
    for row in rows:
        dt = day(row["date"])
        if dt is None or not start <= dt <= end:
            raise ValueError("Response outside the requested range")
        val = number(row.get(field))
        if val is None:
            continue  # No actual means no release, including calendar-only future rows.
        point = dict(stream=stream_id(r), layout=layout, provider_date=dt, value=val,
                     provider_release_date=day(row.get("ECO_RELEASE_DT")),
                     survey_median=number(row.get("BN_SURVEY_MEDIAN")),
                     survey_n=number(row.get("BN_SURVEY_NUMBER_OBSERVATIONS")),
                     ticker=r["ticker"], field=field)
        if dt in result and result[dt] != point:
            raise ValueError("Conflicting rows on one vendor date")
        result[dt] = point
    return list(result.values())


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

    def release_dates(self, tickers, start, end):
        """Request dated lists in New York time, excluding scheduled dates after the cutoff."""
        dates = defaultdict(set)
        left, stop = date.fromisoformat(start), date.fromisoformat(end)
        while left <= stop:
            right = min(stop, left + timedelta(days=730))
            req = self.service.createRequest("ReferenceDataRequest")
            for t in tickers:
                req.append("securities", t)
            req.append("fields", LIST_FIELD)
            self.apply_overrides(req, {"START_DT": left.strftime("%Y%m%d"),
                                       "END_DT": right.strftime("%Y%m%d"), "TIME_ZONE_OVERRIDE": "7"})
            for response in self.responses(req):
                for security in response.get("securityData", []):
                    ticker = security.get("security")
                    if ticker not in tickers or security.get("securityError") or security.get("fieldExceptions"):
                        print(f"{ticker}: Bloomberg release list unavailable, skipping.")
                        continue
                    for row in security.get("fieldData", {}).get(LIST_FIELD, []):
                        # The bulk field labels historical and future entries identically.
                        if len(row) != 1:
                            continue
                        issued = day(next(iter(row.values())))
                        if issued and left.isoformat() <= issued <= right.isoformat():
                            dates[ticker].add(issued)
            left = right + timedelta(days=1)
        return dates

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


def read(path):
    if not path.exists():
        return [], []
    table = pq.read_table(path)
    metadata = table.schema.metadata or {}
    if META not in metadata:
        raise ValueError("Unrecognized Parquet file. Choose another output directory.")
    rows = table.select(RAW).to_pylist()
    rows = [r for r in rows if r["layout"] in ("source", "check")]
    for r in rows:
        for key in ["provider_date", "provider_release_date"]:
            r[key] = day(r[key])
    return rows, json.loads(metadata[META])


def save(path, frame, ledger):
    a = frame.copy()
    for k in DATES:
        a[k] = pd.to_datetime(a[k], errors="raise").dt.normalize()
    table = pa.Table.from_pandas(a, preserve_index=False)
    table = table.replace_schema_metadata({**(table.schema.metadata or {}), META: json.dumps(ledger).encode()})
    tmp = path.with_suffix(".parquet.partial")
    pq.write_table(table, tmp, compression="zstd")
    tmp.replace(path)


def subtract(start, end, intervals):
    cursor = date.fromisoformat(start)
    stop = date.fromisoformat(end)
    for left, right in sorted(intervals):
        left, right = date.fromisoformat(left), date.fromisoformat(right)
        if left > stop:
            break
        if left > cursor:
            yield cursor.isoformat(), (left - timedelta(days=1)).isoformat()
        cursor = max(cursor, right + timedelta(days=1))
    if cursor <= stop:
        yield cursor.isoformat(), stop.isoformat()


def plan(items, ledger, raw, start, end, retry):
    previous = defaultdict(list)
    for entry in ledger:
        previous[entry["stream"], entry["layout"]].append(entry)
    jobs, held = [], set()
    for r in items.values():
        key = stream_id(r)
        left, right = start, end
        if r["kind"] == "calendar":
            # Date bounds refer to publications. A matching period can cross an endpoint.
            today = date.today().isoformat()
            dates = [ref for ref, issued in r["dates"].items()
                     if start <= issued <= end and within_one_day(ref, issued) and ref < today]
            if not dates:
                continue
            left, right = min(dates), max(dates)
        layouts = ["check", "source"] if r["kind"] == "release" else ["source"]
        for layout in layouts:
            entries = previous[key, layout]
            done = [(p["start"], p["end"]) for p in entries if p["status"] in ("Saved", "Empty", "No event")]
            if not retry and entries and entries[-1]["status"] == "Failed":
                held.add(r["id"])
                continue
            for a, b in subtract(left, right, done):
                # A published reference period can predate the acquisition window.
                # Check only the unresolved period tail, plus a bounded release lookback.
                if layout == "source" and r["kind"] == "release":
                    days = {"W": 35, "Q": 190}.get(r["frequency"], 105)
                    a = (date.fromisoformat(a) - timedelta(days=days)).isoformat()
                elif r["kind"] == "calendar":
                    needed = [d for d in dates if a <= d <= b]
                    if not needed:
                        continue
                    a, b = min(needed), max(needed)
                jobs.append((r, layout, a, b))
    if held:
        print("Held after provider errors. Inspect the cache request ledger before --retry-failed:", ", ".join(sorted(held)))
    return jobs


def acquire(client, jobs, raw, ledger, batch_size, checkpoint):
    groups = defaultdict(list)
    for r, layout, start, end in jobs:
        fields, opts = request_spec(r, layout)
        groups[layout, start, end, tuple(fields), json.dumps(opts, sort_keys=True)].append(r)
    known = {}
    for row in raw:
        key = (row["stream"], row["layout"], row["provider_date"])
        if key not in known or row["version"] > known[key]["version"]:
            known[key] = row
    # Read release-calendar increments before querying reference periods.
    # Skip a repeat reference window if the date-keyed response shows no release.
    for (layout, a, b, fields, opts), group in sorted(groups.items()):
        keep = []
        for r in group:
            key = stream_id(r)
            prior = [p["end"] for p in ledger if p["stream"] == key and p["layout"] == "source"
                     and p["status"] in ("Saved", "Empty", "No event")]
            if layout == "source" and r["kind"] == "release" and prior and b > max(prior):
                lo = (date.fromisoformat(max(prior)) + timedelta(days=1)).isoformat()
                if any(p["stream"] == key and p["layout"] == "check" and p["status"] == "Empty"
                       and p["start"] <= lo and p["end"] >= b for p in ledger):
                    ledger.append(dict(id=r["id"], stream=key, ticker=r["ticker"], layout=layout,
                                       fields=", ".join(fields), overrides=opts, start=lo, end=b, rows=0,
                                       status="No event", collected_utc=datetime.now(timezone.utc).isoformat(),
                                       detail="Empty date-keyed response. No reference request sent."))
                    continue
            keep.append(r)
        group = keep
        for i in range(0, len(group), batch_size):
            batch = group[i:i + batch_size]
            tickers = [r["ticker"] for r in batch]
            print(layout, a, b, "series", len(batch), ", ".join(tickers), flush=True)
            data, errors = client.fetch(tickers, fields, json.loads(opts), a, b)
            now = datetime.now(timezone.utc).isoformat(timespec="seconds")
            for r in batch:
                t = r["ticker"]
                err = errors.get(t, "" if t in data else "No security response")
                try:
                    rows = normalize(r, layout, data.get(t, []), a, b) if not err else []
                except (ValueError, TypeError, KeyError) as exc:
                    rows, err = [], str(exc)[:150]
                for row in rows:
                    key = row["stream"], layout, row["provider_date"]
                    old = known.get(key)
                    if old and all(old.get(k) == v for k, v in row.items()):
                        continue
                    row.update(version=old["version"] + 1 if old else 1, collected_utc=now)
                    raw.append(row)
                    known[key] = row
                ledger.append(dict(id=r["id"], ticker=t, stream=stream_id(r), layout=layout,
                                   fields=", ".join(fields), overrides=opts, start=a, end=b,
                                   status="Failed" if err else "Saved" if rows else "Empty",
                                   rows=len(rows), collected_utc=now, detail=err))
            checkpoint()


EXTRA = ["id", "category", "record_type", "date_status", "reference_period",
         "observation_date", "actual_release_date", "calendar_candidate",
         "comparison_date", "formula", "check_value", "check_median"]
COLUMNS = RAW + EXTRA


def same(x, y):
    return x is not None and y is not None and math.isclose(x, y, rel_tol=1e-9, abs_tol=1e-9)


def annotate(items, raw, end, ledger=()):
    # Keep both request layouts. A dated first print must agree with the response
    # keyed by release date. A changed observation is quarantined, never backdated.
    first_check = {}
    for item in ledger:
        if item["layout"] == "check":
            key = item["stream"]
            first_check[key] = min(first_check.get(key, item["start"]), item["start"])
    rows = defaultdict(list)
    for p in raw:
        rows[p["stream"]].append(p)
    output, reports = [], {}
    # Configuration loading visits direct releases before their dependent levels.
    for k, r in items.items():
        kind = r["kind"]
        observations = rows.pop(stream_id(r), [])
        checks, sources = defaultdict(list), defaultdict(list)
        for p in observations:
            if p["layout"] == "check":
                checks[p["provider_date"]].append(p)
            else:
                sources[p["provider_date"]].append(p)
        assigned = defaultdict(set)
        for dt, records in sources.items():
            for p in records:
                assigned[p["provider_release_date"]].add(dt)
        for p in observations:
            q = dict(p, id=k, category=r["category"], record_type="data",
                     actual_release_date=None, calendar_candidate=None)
            output.append(q)
            dt = p["provider_date"]
            if p["layout"] == "check":
                q.update(record_type="date_check", date_status=(
                    "Calendar evidence only" if dt in assigned else "Missing period match"))
                continue
            if kind == "release" and (p["provider_release_date"] or dt) < first_check.get(p["stream"], ""):
                q.update(record_type="lookback", date_status="Reference lookback outside review")
                continue
            if len(sources[dt]) > 1:
                q.update(record_type="conflict", date_status="Changed source value or metadata")
                continue
            if kind == "index":
                q.update(observation_date=dt, date_status="Observation only")
                continue
            q["reference_period"] = dt
            if kind == "calendar":
                issued = r["dates"].get(dt)
                q["calendar_candidate"] = issued
                agrees = "report" not in r or reports.get((r["report"], dt)) == issued
                if within_one_day(dt, issued) and issued <= end and agrees:
                    q.update(actual_release_date=issued, date_status="Bloomberg release list matched")
                else:
                    q.update(record_type="withheld", date_status="Missing or inconsistent release date")
                continue
            d = p["provider_release_date"]
            if not d:
                q["date_status"] = "Missing historical release date"
            elif d > end:
                q.update(record_type="conflict", date_status="Beyond cutoff")
            elif d < day(pd.Period(dt, freq=r["frequency"]).start_time):
                q.update(record_type="conflict", date_status="Before reference period")
            elif len(assigned[d]) != 1 or len(checks[d]) > 1:
                q["date_status"] = "Ambiguous release"
            elif not checks[d]:
                q["date_status"] = "No calendar match"
            else:
                z = checks[d][0]
                q.update(check_value=z["value"], check_median=z["survey_median"])
                if same(p["value"], z["value"]):
                    reports[k, dt] = d
                    q.update(actual_release_date=d, date_status="Bloomberg cross-checked")
                else:
                    q["date_status"] = "Actual mismatch"
    for group in rows.values():
        for p in group:
            output.append(dict(p, record_type="archived", date_status="Disabled or changed mapping"))
    frame = pd.DataFrame(output, columns=COLUMNS)
    frame["release_verified"] = frame.record_type.eq("data") & frame.actual_release_date.notna()
    return frame.sort_values(["actual_release_date", "category", "id", "provider_date", "layout", "version"],
                             kind="stable", ignore_index=True)


def panel_basis(r):
    return "Daily" if r["kind"] == "index" else "Releases"


def make_panel(items, frame, start, end):
    """Index observations by their own day and releases by their confirmed publication day."""
    columns = list(items)
    valid = frame.record_type.eq("data") & frame.value.notna() & frame.id.isin(columns)
    timing = frame.id.map({k: panel_basis(r) for k, r in items.items()})
    release = valid & timing.eq("Releases") & frame.release_verified.eq(True)
    observation = valid & timing.eq("Daily")
    parts = []
    for mask, field in [(release, "actual_release_date"), (observation, "observation_date")]:
        part = frame.loc[mask & frame[field].notna(), ["id", field, "value"]].copy()
        part["Date"] = pd.to_datetime(part.pop(field)).dt.normalize()
        parts.append(part.loc[part.Date.between(start, end)])
    points = pd.concat(parts, ignore_index=True)
    duplicate = points.duplicated(["id", "Date"], keep=False)
    if duplicate.any():
        ids = ", ".join(points.loc[duplicate, "id"].unique())
        raise ValueError(f"Multiple values for the same variable and date for {ids}. Check the cache.")
    print(f"Dated releases: {len(parts[0])} values. Daily observations: {len(parts[1])} values.")
    result = points.pivot(index="Date", columns="id", values="value")
    result = result.reindex(columns=columns).astype("float64").sort_index()
    result = result.dropna(axis=1, how="all")
    result.index = pd.DatetimeIndex(result.index, name="Date")
    result.columns.name = None
    return result.reset_index()


def workbook(path, items, panel, headers):
    """Keep each worksheet on its own observation or release calendar."""
    from xlsxwriter import Workbook

    panels = defaultdict(list)
    values_by_date = panel.set_index("Date")
    for key in values_by_date:
        r = items[key]
        panels[r["category"], panel_basis(r)].append(key)
    if not panels:
        panels["Data", "Observations"] = []
    tmp = path.with_name(path.stem + ".partial.xlsx")
    colors = {"Releases": "#165565", "Daily": "#25466A", "Observations": "#594675"}
    order = {"Daily": 0, "Observations": 1, "Releases": 2}
    with Workbook(tmp, {"strings_to_formulas": False, "strings_to_urls": False}) as wb:
        styles = []
        for shade in ("#FFFFFF", "#F1F6F8"):
            base = {"font_name": "Calibri", "font_size": 11, "font_color": "#18394A",
                    "bg_color": shade, "valign": "vcenter"}
            styles.append((
                wb.add_format({**base, "num_format": "yyyy-mm-dd", "align": "center"}),
                wb.add_format({**base, "align": "right", "indent": 1}),
            ))
        names = set()
        for (category, timing), ids in sorted(panels.items(), key=lambda panel: order[panel[0][1]]):
            if sum(cat == category for cat, _ in panels) > 1:
                category = f"{timing} - {category}"
            columns = ids
            data = values_by_date.loc[:, columns].dropna(how="all")
            if len(data) >= 1048576 or len(columns) >= 16384:
                raise ValueError(f"Split {category} in config.yml and run --offline.")
            title = re.sub(r"[\[\]:*?/\\]", " ", category).strip()[:31].strip("'") or "Series"
            name, n = title, 1
            while name.casefold() in names or name.casefold() == "history":
                n += 1
                name = f"{title[:26]} {n}"
            color = colors[timing]
            names.add(name.casefold())
            ws = wb.add_worksheet(name)
            ws.set_tab_color(color)
            ws.freeze_panes(1, 1)
            ws.hide_gridlines(2)
            ws.set_default_row(21)
            ws.set_row(0, 54)
            header = wb.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": color,
                                    "align": "center", "valign": "vcenter", "text_wrap": True})
            ws.write_string(0, 0, "Date", header)
            ws.set_column(0, 0, 17)
            for j, key in enumerate(columns, 1):
                label = headers[key]
                ws.write_string(0, j, label, header)
                ws.set_column(j, j, min(40, max(26, len(label) + 5)))
            if len(data):
                ws.autofilter(0, 0, len(data), len(columns))
            for i, row in enumerate(data.itertuples(name=None), 1):
                date_fmt, value_fmt = styles[(i - 1) % 2]
                ws.write_datetime(i, 0, row[0].to_pydatetime(), date_fmt)
                for j, value in enumerate(row[1:], 1):
                    if pd.isna(value):
                        ws.write_blank(i, j, None, value_fmt)
                    else:
                        ws.write_number(i, j, float(value), value_fmt)
    try:
        tmp.replace(path)
    except PermissionError:
        # Excel on Windows locks the target while it is open. Leave it untouched.
        if not path.exists():
            raise
        path = path.with_name(f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        tmp.replace(path)
        print(f"Output workbook is locked. Saved this run separately as {path.name}.")
    return len(names), path


PANEL = b"econ_date_panel_v1"


def cache_source(cache, export):
    """Support the original long-form file without treating wide values as receipts."""
    if export.exists():
        metadata = pq.read_schema(export).metadata or {}
        if META in metadata:
            return cache if cache.exists() else export
        if PANEL not in metadata:
            raise ValueError(f"Unrecognized export {export}. Choose a different output_dir.")
        if not cache.exists():
            raise FileNotFoundError(f"Restore {cache} before updating. The wide file has no raw history.")
    return cache


def migrate(source, cache):
    """Preserve the old file byte for byte before replacing the visible export."""
    if source == cache:
        return
    tmp = cache.with_suffix(".parquet.partial")
    shutil.copyfile(source, tmp)
    if read(tmp) != read(source):
        raise RuntimeError("Migration check failed. The original export is unchanged.")
    tmp.replace(cache)
    print(f"Previous long-form file preserved in {cache}")


def export(folder, items, panel):
    # Stage both exports before replacing the wide file. An open Excel workbook
    # must not damage the cache or trigger another historical download.
    path = folder / "economic_data.parquet"
    tmp = path.with_suffix(".parquet.partial")
    headers = {key: HEADERS.get(key, key.replace("_", " ")) for key in panel if key != "Date"}
    if len({label.casefold() for label in headers.values()}) != len(headers):
        raise ValueError("Duplicate export headers. Check HEADERS and config.yml.")
    table = pa.Table.from_pandas(panel.rename(columns=headers), preserve_index=False)
    # Keep a machine-readable lookup for research scripts without extra columns or tabs.
    column_ids = {label: key for key, label in headers.items()}
    table = table.replace_schema_metadata({**(table.schema.metadata or {}), PANEL: b"1",
                                           b"econ_column_ids": json.dumps(column_ids).encode()})
    pq.write_table(table, tmp, compression="zstd")
    excel = folder / "economic_data.xlsx"
    sheets, excel = workbook(excel, items, panel, headers)
    tmp.replace(path)
    print(f"{len(panel)} dates, {len(panel.columns) - 1} variables, {sheets} Excel tabs.")
    print(path, excel, sep="\n")


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, default=CFG)
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--start", type=date.fromisoformat, help="Optional start_date override")
    parser.add_argument("--end", type=date.fromisoformat, help="Optional end_date override")
    parser.add_argument("--plan", action="store_true", help="Preview requests without a connection")
    parser.add_argument("--offline", action="store_true", help="Rebuild the selected dates from cache")
    parser.add_argument("--retry-failed", action="store_true")
    args = parser.parse_args(argv)
    config, items = load(args.config)
    start, end = bounds(config, args.start, args.end)
    folder = args.output_dir or (CFG.parent / Path(config["output_dir"]))
    if not args.plan and (not folder.anchor and re.match(r"^[A-Za-z]:", str(folder))
                          or folder.anchor and not Path(folder.anchor).exists()):
        parser.error("Output drive unavailable. Check output_dir in config.yml.")
    cache = folder / ".cache" / "bloomberg.parquet"
    source = cache_source(cache, folder / "economic_data.parquet")
    if args.offline and not source.exists():
        parser.error("No cached Bloomberg history in the selected directory.")
    raw, ledger = read(source)
    reuse_cached_fields(items, ledger)
    has_lists = any(r["kind"] == "calendar" for r in items.values())
    if args.plan:
        if has_lists:
            print(f"Online runs refresh {LIST_FIELD} first. This preview uses cached dates.")
        release_lists(items, ledger, start, end)
        for r, layout, a, b in plan(items, ledger, raw, start, end, args.retry_failed):
            print(r["id"], r["ticker"], layout, *request_spec(r, layout), a, b)
        return

    cache.parent.mkdir(parents=True, exist_ok=True)
    # Keep local Bloomberg files private in fresh checkouts.
    ignore = folder / ".gitignore"
    if (CFG.parent / ".git").exists() and folder == CFG.parent / "data" and not ignore.exists():
        ignore.write_text("*\n", encoding="utf-8")
    migrate(source, cache)

    def checkpoint():
        save(cache, pd.DataFrame(raw, columns=COLUMNS), ledger)

    jobs = []
    if args.offline:
        release_lists(items, ledger, start, end)
    else:
        with Desktop() as client:
            release_lists(items, ledger, start, end, client)
            jobs = plan(items, ledger, raw, start, end, args.retry_failed)
            print(f"{start} through {end}, {len(jobs)} history requests before batching.")
            acquire(client, jobs, raw, ledger, config["batch_size"], checkpoint)

    # The requested interval limits the visible outputs, never the cache.
    through = max([end] + [p["end"] for p in ledger if p["status"] in ("Empty", "Saved")])
    frame = annotate(items, raw, through, ledger)
    if jobs or (has_lists and not args.offline) or not cache.exists():
        save(cache, frame, ledger)
    panel = make_panel(items, frame, start, end)
    export(folder, items, panel)
    return folder, end, args.offline


if __name__ == "__main__":
    # Explicit export options keep their panel-only behavior.
    run = main()
    if run and all(arg == "--offline" for arg in sys.argv[1:]):
        from dashboard import prepare
        folder, end, offline = run
        prepare(folder, end, offline=offline)
        print("Run dashboard.py to build the summary and indicator explorer.")
