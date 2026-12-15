"""Bloomberg Desktop macro data review. Python 3.11+ with blpapi, pandas, pyarrow,
pyyaml and xlsxwriter. Use python pull_data.py --plan to inspect the scope offline.
Run python pull_data.py to update the two local files. For category edits use
python pull_data.py --offline. Override the location with --output-dir PATH.
The Parquet is the durable cache. Filter record_type == 'data' for current definitions.
Date checks and superseded observations stay available for audit. Never publish outputs.
"""
import argparse
from collections import defaultdict
from datetime import date, datetime, timezone, timedelta
from hashlib import sha256
import json
import math
from pathlib import Path
import re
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
TYPES = {"release", "market", "index", "period", "pending", "derived"}
OPS = {"ma4": 1, "surprise": 1, "monthly_mean": 1, "change_3m": 1, "deflate": 2, "ratio": 2}


def load(path):
    config = yaml.safe_load(path.read_text(encoding="utf-8"))
    items = {}
    for r in config["variables"]:
        k = r["id"]
        if k in items or not re.fullmatch(r"[A-Za-z0-9_]+", k):
            raise ValueError(f"Duplicate or invalid ID {k}")
        if r["kind"] not in TYPES or not str(r["category"]).strip():
            raise ValueError(f"Check kind or category for {k}")
        if r["kind"] not in ("derived", "pending") and not r.get("ticker"):
            raise ValueError(f"Missing ticker for {k}")
        if r["kind"] == "derived" and OPS.get(r["op"]) != len(r["inputs"]):
            raise ValueError(f"Unknown formula or wrong input count for {k}")
        if r.get("enabled", True) not in (True, False):
            raise ValueError(f"Invalid enabled setting for {k}")
        items[k] = r
    mapped = {}
    for r in items.values():
        if r["kind"] not in ("pending", "derived") and r.get("enabled", True):
            code = stream_id(r)
            if code in mapped:
                raise ValueError(f"Duplicate Bloomberg stream for {mapped[code]} and {r['id']}. Reuse one input.")
            mapped[code] = r["id"]
        for dep in r.get("inputs", []) + ([r["anchor"]] if r.get("anchor") else []):
            if dep not in items:
                raise ValueError(f"Unknown dependency {dep}")
    if not 1 <= config["batch_size"] <= 50 or config["review_days"] < 1:
        raise ValueError("Check batch_size and review_days")
    return config, items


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
        print("Held after provider errors. Inspect Requests before --retry-failed:", ", ".join(sorted(held)))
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
         "comparison_date", "unit", "formula", "check_value", "check_median"]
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
            q = dict(p, id=k, category=r["category"], unit=r["unit"], record_type="data",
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
    return frame.sort_values(["category", "id", "provider_date", "layout", "version"],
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
                           layout="derived", unit=r["unit"], provider_date=dt, value=value,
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


def workbook(path, items, frame, ledger, end):
    groups = defaultdict(list)
    for q in frame.to_dict("records"):
        if q["record_type"] == "data":
            groups[q["id"]].append(q)
    review, tabs = [], defaultdict(list)
    for k, r in items.items():
        data = sorted(groups[k], key=lambda v: v["provider_date"])
        last = data[-1] if data else {}
        if not r.get("enabled", True):
            status = "Disabled"
        elif r["kind"] == "pending":
            status = "Needs mapping"
        else:
            status = last.get("date_status", "No usable observations")
        inputs = r.get("inputs", [])
        review.append({"Variable": k, "Category": r["category"], "Status": status,
                       "Ticker or inputs": r.get("ticker", ", ".join(inputs)), "Definition": r["name"],
                       "Frequency": r["frequency"], "Unit": r["unit"], "Rows": len(data),
                       "Verified dates": sum(pd.notna(p["actual_release_date"]) for p in data),
                       "Latest value": last.get("value"), "Reference period": last.get("reference_period"),
                       "Actual release": last.get("actual_release_date"), "Observation date": last.get("observation_date"),
                       "Field or calculation": r.get("op") or (", ".join(request_spec(r, "source")[0]) if r.get("ticker") else ""),
                       "Overrides": json.dumps(r.get("overrides", {})), "Review notes": r.get("note", ""),
                       "Previous ID": r.get("previous_id", k if not r.get("priority") else ""),
                       "Priority": bool(r.get("priority"))})
        for p in data or [{}]:
            tabs[r["category"]].append({"Variable": k, "Reference period": p.get("reference_period"),
                "Actual release": p.get("actual_release_date"), "Observation date": p.get("observation_date"),
                "Value": p.get("value"), "Units": r["unit"], "Date status": p.get("date_status", status),
                "Bloomberg date": p.get("provider_release_date"), "Check value": p.get("check_value"),
                "Calendar candidate": p.get("calendar_candidate"), "Anchor": r.get("anchor"),
                "Median": p.get("survey_median"), "Responses": p.get("survey_n"),
                "Comparison date": p.get("comparison_date"), "Ticker": r.get("ticker"),
                "Field or formula": p.get("formula") if inputs else p.get("field"), "Collected UTC": p.get("collected_utc")})
    rules = [
        ("Through", end),
        ("Review scope", "Priority review lists requested variables first. Inventory includes sources, calculations, alternative definitions and unresolved requests."),
        ("Source", "Bloomberg Desktop API only. Check every proposed field, tenor, unit, universe and transformation against the intended specification."),
        ("Reference period", "Period covered by the indicator, exactly as indexed by Bloomberg. It is not the release date."),
        ("Actual release", "Historical ACTUAL_RELEASE with ECO_RELEASE_DT must match a second history by release date and value. Date only, without an intraday execution assumption."),
        ("Verification", "Both histories are from Bloomberg. They can share vendor errors. No independent agency verification or immutable vintage is implied."),
        ("Calendar candidate", "A related release for the identical reference period. For review only. Never used to fill Actual release."),
        ("Observation date", "Date of the market price, index or analyst estimate. Publication time and historical availability are not guaranteed."),
        ("Derived releases", "Latest verified release of every input. No date is assigned if any input lacks verification."),
        ("Periods", "PX_LAST can contain revisions. Data without release evidence are for review, not historical release signals."),
        ("Survey gaps", "Actual less median with at least five replies and identical medians in both layouts. Historical poll snapshots may change."),
        ("Monthly mean", "Completed month only. At least 15 readings with coverage near both boundaries. Not an official monthly print."),
        ("Change over 3 months", "100 times current divided by past minus one in percentage terms. Past is at or before three calendar months ago with a seven-day tolerance."),
        ("Parquet", "Use record_type = data for the active rows. Date checks, conflicting versions and archived mappings remain separate. Keep the original file and its schema metadata."),
        ("Conflicts", "Two versions of the same source key are quarantined. Check the audit rows before using those observations."),
        ("Requests", "Failed requests are held for review. Use --retry-failed after fixing permissions. Empty intervals are recorded. No non-Bloomberg fallback."),
    ]
    tmp = path.with_name(path.stem + ".partial.xlsx")
    with pd.ExcelWriter(tmp, engine="xlsxwriter", engine_kwargs={"options": {
        "strings_to_formulas": False, "strings_to_urls": False}}) as writer:
        wb = writer.book
        head = wb.add_format({"bg_color": "#123449", "font_color": "#FFFFFF", "bold": True, "valign": "vcenter"})
        note = wb.add_format({"text_wrap": True, "valign": "vcenter"})
        warn = wb.add_format({"bg_color": "#FFF0CC", "font_color": "#83410B"})
        ok = wb.add_format({"bg_color": "#DAF3EA", "font_color": "#11654F"})
        used = set()

        def sheet(name, rows, color="#228277"):
            name = re.sub(r"[\[\]:*?/\\]", " ", name).strip(" '")[:31] or "Series"
            base, i = name, 1
            while name.casefold() in used:
                i += 1
                name = base[:26] + " " + str(i)
            used.add(name.casefold())
            v = pd.DataFrame(rows)
            if v.empty:
                v = pd.DataFrame([{"Status": "No entries"}])
            if len(v) >= 1048576:
                raise ValueError("Excel row limit. Split the category in config.yml and run --offline.")
            for field in ("Reference period", "Actual release", "Observation date", "Bloomberg date",
                          "Calendar candidate", "Comparison date", "start", "end"):
                if field in v:
                    v[field] = pd.to_datetime(v[field]).dt.date
            v.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes(1, 1)
            ws.set_tab_color(color)
            ws.hide_gridlines(2)
            ws.autofilter(0, 0, len(v), len(v.columns)-1)
            ws.set_row(0, 30)
            ws.set_default_row(40 if name in ("Priority review", "Inventory", "Date rules") else 18)
            for j, c in enumerate(v.columns):
                ws.write(0, j, c, head)
                width = {"Variable": 61, "Definition": 45, "Review notes": 57, "Interpretation": 100,
                         "Category": 28, "Status": 33, "Date status": 33, "Ticker or inputs": 30,
                         "Collected UTC": 31, "Field or calculation": 38, "Field or formula": 36,
                         "fields": 48, "id": 40, "detail": 36, "stream": 29}.get(c, max(17, len(c)+3))
                ws.set_column(j, j, width, note if c in ("Definition", "Review notes", "Interpretation", "Field or calculation") else None)
                if c in ("Status", "Date status"):
                    for token, fmt in [("Latest verified", ok), ("cross-checked", ok), ("Needs", warn),
                                       ("unverified", warn), ("Period only", warn), ("mismatch", warn), ("No ", warn)]:
                        ws.conditional_format(1, j, len(v), j, {"type": "text", "criteria": "containing", "value": token, "format": fmt})
        sheet("Priority review", [r for r in review if r["Priority"]], "#C48024")
        sheet("Inventory", review, "#163957")
        sheet("Date rules", [{"Term": k, "Interpretation": v} for k, v in rules], "#163957")
        for category, rows in tabs.items():
            sheet(category, rows)
        sheet("Exceptions", frame[frame.record_type.eq("conflict") | frame.date_status.isin(
            ["Actual mismatch", "No calendar match", "Missing historical release date", "Missing period match",
             "Ambiguous release", "Beyond cutoff", "Before reference period"])], "#B85032")
        sheet("Requests", ledger, "#163957")
    tmp.replace(path)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, default=CFG)
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--start", type=date.fromisoformat, help="Explicitly authorize coverage from this date")
    parser.add_argument("--end", type=date.fromisoformat, help="Last completed date, YYYY-MM-DD")
    parser.add_argument("--plan", action="store_true", help="Preview requests without a connection")
    parser.add_argument("--offline", action="store_true", help="Reclassify and export existing data only")
    parser.add_argument("--retry-failed", action="store_true")
    args = parser.parse_args()
    config, items = load(args.config)
    folder = args.output_dir or (CFG.parent / Path(config['output_dir']))
    if not args.plan and (not folder.anchor and re.match(r"^[A-Za-z]:", str(folder))
                          or folder.anchor and not Path(folder.anchor).exists()):
        parser.error("Output drive unavailable. Mount it or specify --output-dir PATH.")
    parquet = folder / "economic_data.parquet"
    excel = folder / "economic_data.xlsx"
    raw, ledger = read(parquet)
    yesterday = date.today() - timedelta(days=1)
    end = args.end or yesterday
    if not args.end:
        while end.weekday() >= 5:
            end -= timedelta(days=1)  # Weekend observations enter the next completed weekday batch.
    # Follow the existing coverage forward across long holidays and offline periods.
    past = [date.fromisoformat(p["end"]) for p in ledger if p["status"] in ("Empty", "Saved")]
    initial = [date.fromisoformat(p["start"]) for p in ledger
               if p["layout"] == "check" or "ACTUAL_RELEASE" not in p["fields"]]
    start = args.start or (min(initial) if initial else end - timedelta(days=config["review_days"]-1))
    if end > yesterday or start > end:
        parser.error("Use a valid interval through yesterday or earlier.")
    if args.offline and not parquet.exists():
        parser.error("No cached Parquet file in the selected directory.")
    jobs = [] if args.offline else plan(items, ledger, raw, start.isoformat(), end.isoformat(), args.retry_failed)
    print(f"{len(items)} variables, {sum(bool(r.get('priority')) for r in items.values())} priority. "
          f"{len(jobs)} security requests before batching. Output: {folder}")
    if args.plan:
        for r, layout, a, b in jobs:
            print(r["id"], r["ticker"], layout, *request_spec(r, layout), a, b)
        return
    folder.mkdir(parents=True, exist_ok=True)
    through = max(past, default=end) if args.offline else max([end] + past)

    def checkpoint():
        # Preserve raw records after every batch, including requests returning no rows.
        save(parquet, pd.DataFrame(raw, columns=COLUMNS), ledger)

    if jobs:
        try:
            with Desktop() as client:
                acquire(client, jobs, raw, ledger, config["batch_size"], checkpoint)
        except Exception:
            if raw:
                save(parquet, annotate(items, raw, through.isoformat(), ledger), ledger)
            raise
    frame = annotate(items, raw, through.isoformat(), ledger)
    save(parquet, frame, ledger)
    workbook(excel, items, frame, ledger, through.isoformat())
    active = frame[frame.record_type.eq("data")]
    print(f"{active.id.nunique()} populated series, {len(active)} observations, "
          f"{active.actual_release_date.notna().sum()} with verified release dates.")
    print("Review Priority review, Exceptions and Requests before use.")
    print(parquet, excel, sep="\n")


if __name__ == "__main__":
    main()
