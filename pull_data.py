"""Edit start_date and end_date in config.yml, save it, then run this file.
The Excel and Parquet exports share one date panel with missing values left blank.
Keep data/.cache with the outputs for incremental updates and release verification.
Use --plan for a read-only preview or --offline for a cache-only rebuild.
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
SECTIONS = ("daily", "monthly", "releases", "formulas", "period_only", "pending")
OPS = {"ma4": 1, "surprise": 1, "monthly_mean": 1, "change_3m": 1, "deflate": 2, "ratio": 2}


class UniqueLoader(yaml.SafeLoader):
    """A repeated ticker ID or category must not silently replace earlier settings."""
    def construct_mapping(self, node, deep=False):
        result = super().construct_mapping(node, deep)
        if len(result) != len(node.value):
            raise ValueError(f"Duplicate YAML key near line {node.start_mark.line + 1}")
        return result


def variable(section, category, key, spec):
    if not isinstance(key, str) or not re.fullmatch(r"[A-Za-z0-9_]+", key) or key.lower() == "date":
        raise ValueError(f"Invalid or reserved column ID {key!r}")
    r = dict(id=key, category=category)
    if section == "pending":
        if spec is not None:
            raise ValueError(f"Move {key} to a dated section before assigning a ticker.")
        return dict(r, kind="pending")
    if section == "formulas":
        match = re.fullmatch(r"(\w+)\(([^()]*)\)", str(spec))
        if not match:
            raise ValueError(f"Use function(input, ...) for {key}")
        op, args = match.groups()
        inputs = [v.strip() for v in args.split(",")]
        if OPS.get(op) != len(inputs):
            raise ValueError(f"Unknown formula or wrong input count for {key}")
        freq = {"monthly_mean": "M", "change_3m": "D", "ma4": "W", "surprise": "Event"}
        return dict(r, kind="derived", op=op, inputs=inputs, frequency=freq.get(op, "M"))
    options = {"ticker": spec} if isinstance(spec, str) else spec
    if not isinstance(options, dict) or not isinstance(options.get("ticker"), str) or not options["ticker"].strip():
        raise ValueError(f"Missing ticker for {key}")
    unknown = set(options) - {"ticker", "overrides", "enabled", "field", "frequency", "anchor"}
    if unknown or not isinstance(options.get("enabled", True), bool):
        raise ValueError(f"Check options for {key}: {unknown}")
    if not isinstance(options.get("overrides", {}), dict):
        raise ValueError(f"Expected a mapping of Bloomberg overrides for {key}")
    if section == "releases" and "field" in options:
        raise ValueError(f"{key} uses verified release fields automatically")
    if "frequency" in options and (section != "releases" or options["frequency"] not in ("W", "M", "Q")):
        raise ValueError(f"Frequency is only used for weekly, monthly or quarterly releases: {key}")
    r.update(options)
    r["kind"] = {"releases": "release", "period_only": "period"}.get(section, "index")
    r.setdefault("frequency", "D" if section == "daily" else "M")
    return r


def load(path):
    config = yaml.load(path.read_text(encoding="utf-8"), Loader=UniqueLoader)
    if not isinstance(config, dict):
        raise ValueError("Expected a YAML mapping")
    unknown = set(config) - set(SECTIONS) - {"start_date", "end_date", "output_dir", "batch_size"}
    if unknown:
        raise ValueError(f"Unknown config settings: {unknown}")
    config.setdefault("batch_size", 12)
    config.setdefault("output_dir", "data")
    if not 1 <= config["batch_size"] <= 50:
        raise ValueError("batch_size must be between 1 and 50")
    items = {}
    for section in SECTIONS:
        for category, rows in (config.get(section) or {}).items():
            if not isinstance(category, str) or not category.strip() or not isinstance(rows, dict):
                raise ValueError(f"Check the category and variables in {section}")
            for key, spec in rows.items():
                if key in items:
                    raise ValueError(f"Duplicate variable {key}")
                items[key] = variable(section, category, key, spec)
    if not items:
        raise ValueError("No variables configured")
    for key, r in items.items():
        for dep in r.get("inputs", []) + ([r["anchor"]] if r.get("anchor") else []):
            if dep not in items:
                raise ValueError(f"Unknown input {dep} in {key}")
            if items[dep]["kind"] in ("derived", "pending"):
                raise ValueError(f"{key} needs a direct source for {dep}")
        if r.get("op") == "surprise":
            source = items[r["inputs"][0]]
            if source["kind"] != "release":
                raise ValueError(f"{key} needs an economic release")
            source["survey"] = True
    mapped = {}
    for key, r in items.items():
        if r["kind"] not in ("pending", "derived") and r.get("enabled", True):
            code = stream_id(r)
            if code in mapped:
                raise ValueError(f"Duplicate Bloomberg stream for {mapped[code]} and {key}")
            mapped[code] = key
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
        for k, v in overrides.items():
            ov = req.getElement("overrides").appendElement()
            ov.setElement("fieldId", k)
            ov.setElement("value", str(v))
        self.session.sendRequest(req)
        data, errors = defaultdict(list), {}
        until = time.monotonic() + 120
        while time.monotonic() < until:
            event = self.session.nextEvent(1000)
            if event.eventType() not in (self.b.Event.RESPONSE, self.b.Event.PARTIAL_RESPONSE):
                continue
            for msg in event:
                response = msg.toPy()
                if response.get("responseError"):
                    raise RuntimeError("Historical request failed. Check Bloomberg Desktop.")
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
            if event.eventType() == self.b.Event.RESPONSE:
                return data, errors
        raise TimeoutError("Bloomberg did not complete the response. Earlier batches were saved.")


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
    latest = {}
    for r in raw:
        if r["layout"] == "source":
            latest[r["stream"]] = max(latest.get(r["stream"], ""), r["provider_date"])
    jobs, seen, held = [], set(), set()
    for r in items.values():
        if not r.get("enabled", True) or r["kind"] in ("pending", "derived"):
            continue
        key = stream_id(r)
        if key in seen:
            continue
        seen.add(key)
        layouts = ["check", "source"] if r["kind"] == "release" else ["source"]
        for layout in layouts:
            entries = previous[key, layout]
            done = [(p["start"], p["end"]) for p in entries if p["status"] in ("Saved", "Empty", "No event")]
            if not retry and entries and entries[-1]["status"] == "Failed":
                held.add(r["id"])
                continue
            for a, b in subtract(start, end, done):
                # A published reference period can predate the acquisition window.
                # Check only the unresolved period tail, plus a bounded release lookback.
                if layout == "source" and r["kind"] == "release":
                    days = {"W": 35, "Q": 190}.get(r["frequency"], 105)
                    a = (date.fromisoformat(a) - timedelta(days=days)).isoformat()
                elif layout == "source" and (r["kind"] == "period" or r["frequency"] == "M") and key in latest:
                    a = min(a, (date.fromisoformat(latest[key]) + timedelta(days=1)).isoformat())
                    a = max(a, start)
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
    output, series = [], {}
    for k, r in items.items():
        kind = r["kind"]
        if not r.get("enabled", True) or kind in ("pending", "derived"):
            continue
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
        series[k] = {}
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
            series[k][dt] = q
            if kind in ("index", "market"):
                q.update(observation_date=dt, date_status="Observation only")
                continue
            q["reference_period"] = dt
            if kind == "period":
                q["date_status"] = "Period only, possibly revised"
                continue
            d = p["provider_release_date"]
            if not d:
                q["date_status"] = "Missing historical release date"
            elif d > end:
                q.update(record_type="conflict", date_status="Beyond cutoff")
                del series[k][dt]
            elif d < day(pd.Period(dt, freq=r["frequency"]).start_time):
                q.update(record_type="conflict", date_status="Before reference period")
                del series[k][dt]
            elif len(assigned[d]) != 1 or len(checks[d]) > 1:
                q["date_status"] = "Ambiguous release"
            elif not checks[d]:
                q["date_status"] = "No calendar match"
            else:
                z = checks[d][0]
                q.update(check_value=z["value"], check_median=z["survey_median"])
                if same(p["value"], z["value"]):
                    q.update(actual_release_date=d, date_status="Bloomberg cross-checked")
                else:
                    q["date_status"] = "Actual mismatch"
    for group in rows.values():
        for p in group:
            output.append(dict(p, record_type="archived", date_status="Disabled or changed mapping"))
    for k, r in items.items():
        if r.get("anchor"):
            for dt, q in series.get(k, {}).items():
                peer = series.get(r["anchor"], {}).get(dt, {})
                q["calendar_candidate"] = peer.get("actual_release_date")
    for k, r in items.items():
        if r["kind"] == "derived" and r.get("enabled", True):
            derived = calculate(r, series, end)
            series[k] = {p["provider_date"]: p for p in derived}
            output.extend(derived)
    frame = pd.DataFrame(output, columns=COLUMNS)
    frame["release_verified"] = frame.record_type.eq("data") & frame.actual_release_date.notna()
    return frame.sort_values(["actual_release_date", "category", "id", "provider_date", "layout", "version"],
                             kind="stable", ignore_index=True)


def calculate(r, series, end):
    ids, op = r["inputs"], r["op"]
    source = series.get(ids[0], {})
    dates = sorted(source)
    result = []

    def emit(dt, value, inputs, comparison=None):
        if not math.isfinite(value):
            return
        releases = [v.get("actual_release_date") for v in inputs]
        verified = max(releases) if all(releases) else None
        observed = all(p.get("observation_date") for p in inputs)
        candidates = [p.get("actual_release_date") or p.get("calendar_candidate") for p in inputs]
        result.append(dict(id=r["id"], category=r["category"], record_type="data",
                           layout="derived", provider_date=dt, value=value,
                           formula=op + "(" + ", ".join(ids) + ")", comparison_date=comparison,
                           collected_utc=max(p["collected_utc"] for p in inputs),
                           reference_period=None if observed else dt,
                           observation_date=dt if observed else None,
                           actual_release_date=verified,
                           calendar_candidate=max(candidates) if not verified and all(candidates) else None,
                           date_status="Latest verified input" if verified else
                           "Observation only" if observed else "Input date unverified"))

    if op == "monthly_mean":
        buckets = defaultdict(list)
        for dt in dates:
            buckets[dt[:7]].append(source[dt])
        for month, group in buckets.items():
            last = pd.Period(month, freq="M").end_time.date().isoformat()
            if last <= end and len(group) >= 15 and group[0]["provider_date"][-2:] <= "07" and (
                    date.fromisoformat(last) - date.fromisoformat(group[-1]["provider_date"])).days <= 5:
                emit(last, sum(v["value"] for v in group) / len(group), group, group[0]["provider_date"])
        return result
    if op == "change_3m":
        index = pd.DatetimeIndex(dates)
    for i, dt in enumerate(dates):
        a = source[dt]
        x = a["value"]
        if op == "ma4" and i >= 3:
            group = [source[d] for d in dates[i-3:i+1]]
            if all((date.fromisoformat(dates[j]) - date.fromisoformat(dates[j-1])).days == 7
                   for j in range(i-2, i+1)):
                emit(dt, sum(p["value"] for p in group) / 4, group, dates[i-3])
        elif op == "change_3m":
            cutoff = index[i] - pd.DateOffset(months=3)
            j = index.searchsorted(cutoff, side="right") - 1
            if j >= 0 and (cutoff - index[j]).days <= 7:
                b = source[dates[j]]
                if b["value"] > 0:
                    emit(dt, 100 * (x / b["value"] - 1), [a, b], dates[j])
        elif op in ("ratio", "deflate"):
            b = series.get(ids[1], {}).get(dt)
            if b and b["value"] > 0:
                emit(dt, (100 if op == "deflate" else 1) * x / b["value"], [a, b])
        elif op == "surprise" and a["actual_release_date"] and (a["survey_n"] or 0) >= 5:
            if same(a["survey_median"], a.get("check_median")):
                emit(dt, x - a["survey_median"], [a])
    return result


def panel_basis(r):
    """Choose a single calendar per variable before looking at any missing values."""
    kind = r["kind"]
    if kind == "index" or (
        kind == "derived" and r["op"] in ("monthly_mean", "change_3m")
    ):
        return {"D": "Daily", "M": "Monthly"}.get(r["frequency"], "Observations")
    return "Releases"


def make_panel(items, frame, start, end):
    """Build the one sparse date grid used by both exports. Never fill or shift."""
    enabled = {k: r for k, r in items.items() if r.get("enabled", True)}
    if not enabled:
        raise ValueError("Enable at least one variable in the configuration.")

    # Keep column order stable even when a short interval has no releases.
    direct = {k for k, r in enabled.items() if r["kind"] in ("index", "release")}
    columns = [k for k, r in enabled.items() if k in direct or (
        r["kind"] == "derived" and all(dep in direct for dep in r["inputs"]))]
    valid = frame.record_type.eq("data") & frame.value.notna() & frame.id.isin(columns)
    timing = frame.id.map({k: panel_basis(r) for k, r in enabled.items()})
    release = valid & timing.eq("Releases") & frame.release_verified.eq(True)
    observation = valid & timing.isin(["Daily", "Monthly", "Observations"])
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
    print(f"Verified releases: {len(parts[0])} values. Dated observations: {len(parts[1])} values.")
    result = points.pivot(index="Date", columns="id", values="value")
    result = result.reindex(columns=columns).astype("float64").sort_index()
    result.index = pd.DatetimeIndex(result.index, name="Date")
    result.columns.name = None
    return result.reset_index()


def workbook(path, items, panel):
    """Keep each worksheet on its own observation or release calendar."""
    from xlsxwriter import Workbook

    panels = defaultdict(list)
    values_by_date = panel.set_index("Date")
    for key in values_by_date:
        r = items[key]
        panels[r["category"], panel_basis(r)].append(key)
    if not panels:
        panels["Data", "Observations"] = []
    available = set(values_by_date.dropna(axis=1, how="all").columns)
    tmp = path.with_name(path.stem + ".partial.xlsx")
    colors = {"Releases": "#165565", "Daily": "#25466A", "Monthly": "#805520",
              "Observations": "#594675"}
    order = {"Daily": 0, "Monthly": 1, "Observations": 2, "Releases": 3}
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
            values = [k for k in ids if k in available]
            if not values and available:
                continue
            # Keep blank headings together and collapsed so the visible panel stays compact.
            empty = [k for k in ids if k not in available]
            columns = values + empty
            data = values_by_date.loc[:, values].dropna(how="all")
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
            ws.set_row(0, 31)
            header = wb.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": color,
                                    "align": "center", "valign": "vcenter"})
            ws.write_string(0, 0, "Date", header)
            ws.set_column(0, 0, 17)
            for j, key in enumerate(columns, 1):
                ws.write_string(0, j, key, header)
                options = {"level": 1, "hidden": True} if values and j > len(values) else {}
                ws.set_column(j, j, max(15, len(key) + 6), None, options)
            if len(data):
                ws.autofilter(0, 0, len(data), len(values))
            for i, row in enumerate(data.itertuples(name=None), 1):
                date_fmt, value_fmt = styles[(i - 1) % 2]
                ws.write_datetime(i, 0, row[0].to_pydatetime(), date_fmt)
                for j, value in enumerate(row[1:], 1):
                    if pd.isna(value):
                        ws.write_blank(i, j, None, value_fmt)
                    else:
                        ws.write_number(i, j, float(value), value_fmt)
    tmp.replace(path)
    return len(names)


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
    table = pa.Table.from_pandas(panel, preserve_index=False)
    table = table.replace_schema_metadata({**(table.schema.metadata or {}), PANEL: b"1"})
    pq.write_table(table, tmp, compression="zstd")
    excel = folder / "economic_data.xlsx"
    sheets = workbook(excel, items, panel)
    tmp.replace(path)
    print(f"{len(panel)} dates, {len(panel.columns) - 1} variables, {sheets} Excel tabs.")
    print(path, excel, sep="\n")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, default=CFG)
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--start", type=date.fromisoformat, help="Optional start_date override")
    parser.add_argument("--end", type=date.fromisoformat, help="Optional end_date override")
    parser.add_argument("--plan", action="store_true", help="Preview requests without a connection")
    parser.add_argument("--offline", action="store_true", help="Rebuild the selected dates from cache")
    parser.add_argument("--retry-failed", action="store_true")
    args = parser.parse_args()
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
    jobs = [] if args.offline else plan(items, ledger, raw, start, end, args.retry_failed)
    print(f"{start} through {end}, {len(jobs)} security requests before batching. Output: {folder}")
    if args.plan:
        for r, layout, a, b in jobs:
            print(r["id"], r["ticker"], layout, *request_spec(r, layout), a, b)
        return

    cache.parent.mkdir(parents=True, exist_ok=True)
    migrate(source, cache)

    def checkpoint():
        save(cache, pd.DataFrame(raw, columns=COLUMNS), ledger)

    if jobs:
        with Desktop() as client:
            acquire(client, jobs, raw, ledger, config["batch_size"], checkpoint)

    # The requested interval limits the visible outputs, never the cache.
    through = max([end] + [p["end"] for p in ledger if p["status"] in ("Empty", "Saved")])
    frame = annotate(items, raw, through, ledger)
    if jobs or not cache.exists():
        save(cache, frame, ledger)
    panel = make_panel(items, frame, start, end)
    export(folder, items, panel)


if __name__ == "__main__":
    main()
