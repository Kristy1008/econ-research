"""Step 1. Pull Bloomberg into a local data bundle. Export the input workbook without scoring."""

import argparse
import json
from uuid import uuid4
from pathlib import Path
import sys

if __name__ == "__main__":
    from dashboard_assets.runtime import ensure_packages

    ensure_packages("--offline" in sys.argv)

import pandas as pd
import pull_data as bbg

ROOT = Path(__file__).resolve().parent
EXTRA = {
    "MIEXP": (
        "CONSEXP Index",
        "Michigan consumer expectations, preliminary",
        "Monthly",
        "ACTUAL_RELEASE • P",
    ),
    "MBA": ("MBAVCHNG Index", "MBA market index, weekly change", "Weekly", "ACTUAL_RELEASE"),
    "MBA_purchase": ("MBAVPRCH Index", "MBA purchase applications index", "Weekly", "PX_LAST"),
    "LANG": ("COMFCOMF Index", "Langer consumer comfort, historical only", "Weekly", "ACTUAL_RELEASE"),
}


def collect(offline=False, refresh=False):
    cfg = bbg.load()
    start, end = bbg.bounds(cfg)
    folder = ROOT / cfg["output_dir"]
    source = json.loads((ROOT / "review_catalog.json").read_text("utf8"))
    # Use the live Indicator Review when present. The code-only kit carries its Bloomberg definitions.
    if bbg.BOOK.exists():
        registry = {
            k: {
                a: row[a]
                for a in (
                    "name",
                    "symbol",
                    "field",
                    "freq",
                    "cat",
                    "unit",
                    "origin",
                    "lei",
                    "ecs",
                    "sur",
                    "other",
                )
            }
            for k, row in bbg.load_catalog().items()
            if row["origin"] != "External"
        }
    else:
        registry = source["series"]
    omitted = set(source["series"]) - set(registry)
    if omitted:
        raise ValueError(f"Review workbook is missing expected IDs {sorted(omitted)}")
    n_review = len(registry)
    for k, (ticker, label, freq, field) in EXTRA.items():
        registry[k] = dict(
            symbol=ticker,
            name=label,
            field=field,
            cat="Reference" if field == "PX_LAST" else "Release",
            freq=freq,
            unit="%" if k == "MBA" else "index",
        )
    jobs = dict(registry)
    # Market benchmarks are saved separately and never enter score inputs.
    jobs.update(bbg.BENCHMARKS)
    for k, x in registry.items():
        if x["cat"] == "Release":
            jobs["raw_" + k] = dict(x, field="PX_LAST")
    jobs["permits_default"] = dict(registry["PERMIT"], field="ACTUAL_RELEASE")
    jobs["durable_default"] = dict(registry["durable_mom"], field="ACTUAL_RELEASE")
    values, missing = bbg.history(jobs, folder, end, offline, refresh)
    bbg.patch_legacy(jobs, values, folder, end, offline)
    bbg.early_capex(registry, values, folder, end, offline, refresh)
    # Retain the checked older stage up to the known preliminary-stage cutover.
    for k, old, cut in [
        ("PERMIT", "permits_default", "2024-12-01"),
        ("durable_mom", "durable_default", "2015-11-01"),
    ]:
        recent = [r for r in values.get(k, []) if r[1] >= cut]
        newer = {r[0] for r in recent}
        values[k] = [r for r in values.get(old, []) if r[1] < cut and r[0] not in newer] + recent

    if any(
        not values.get(k) for k in ("ip_mom", "construction_mom", "PERMIT", "payroll_change", "NominalPCE")
    ):
        raise RuntimeError("Key input missing. Check Bloomberg access. Previous completed bundle retained.")
    events = bbg.event_rows(registry, values, end)
    # These Census releases call the prior month's permit figure revised.
    # Require the earlier period's own matched default-stage event AND the
    # later period's matched preliminary print on that exact day.
    permits = {r[:7]: day for r, day, _ in values["PERMIT"]}
    supplements = []
    for ref, day, value in values.get("permits_default", []):
        month = ref[:7]
        if month not in {"2025-09", "2025-11", "2026-02"} or month in permits:
            continue
        if day == permits.get(str(pd.Period(month, freq="M") + 1)) and day:
            supplements.append(["PERMIT", ref, day, value, "B",
                                "Revised permit figure, own matched default stage", "PERMIT"])
    # The purchase index is a different series from the market index.
    mba_days = {r: day for r, day, _ in values.get("MBA", []) if day}
    for ref, _, value in values.get("MBA_purchase", []):
        if ref in mba_days:
            supplements.append(["MBA_purchase", ref, mba_days[ref], value, "B",
                                "Purchase PX_LAST + same-week MBA report date", "MBA"])
    # Saving is a diagnostic. Require a same-period BEA consumption announcement.
    # Conservative floor from https://www.bea.gov/news/2010/personal-income-and-outlays-october-2010
    parents = {r[:7]: day for r, day, v in values["NominalPCE"]}
    saving = [
        ["Saving", ref, parents[ref[:7]], v, "B", "Revised PX_LAST + parent date", "NominalPCE"]
        for ref, _, v in values.get("Saving", [])
        if ref[:7] >= "2010-10" and ref[:7] in parents
    ]
    events = pd.concat([events, pd.DataFrame(saving + supplements, columns=events.columns)],
                       ignore_index=True).sort_values(["id", "reference"]).reset_index(drop=True)
    for k, label, a, b in [
        ("real_income_proxy", "Real personal income proxy, MoM", "PersIncome", "pce_mom"),
        ("real_wage_proxy", "Real hourly wage proxy, MoM", "HourlyMoM", "cpi_mom"),
    ]:
        registry[k] = dict(
            name=label,
            symbol=registry[a]["symbol"] + " minus " + registry[b]["symbol"],
            field="Derived",
            unit="pp",
            freq="Monthly",
            cat="Derived",
        )
    if events[["id", "reference"]].duplicated().any() or events.published.gt(end).any():
        raise ValueError("Unresolved announcement timing")

    def observation(k):
        return pd.Series({d: v for d, _, v in values.get(k, [])}, dtype=float)

    histories = {
        k: observation("raw_" + k if x["cat"] == "Release" else k)
        for k, x in registry.items()
        if x["cat"] != "Derived"
    }
    raw_panel = pd.DataFrame(histories).sort_index().loc[:end]
    raw_panel.index.name = "observation_date"
    benchmarks = pd.DataFrame({k: observation(k) for k in bbg.BENCHMARKS}).sort_index().loc[:end]
    benchmarks.index.name = "observation_date"
    bundle = folder / "us_activity" / end
    bundle.mkdir(exist_ok=True, parents=True)
    content = dict(
        pull_id=uuid4().hex,
        start=start,
        end=end,
        series=registry,
        review_count=n_review,
        missing=missing,
        counts={k: int(histories[k].count()) for k in registry if k in histories},
    )
    # Preserve old bundles and replace the ready pointer only after successful writes.
    for name, df in [("events", events), ("observations", raw_panel), ("benchmarks", benchmarks)]:
        tmp = bundle / (name + ".partial")
        df.to_parquet(tmp)
        tmp.replace(bundle / (name + ".parquet"))
    (bundle / "metadata.json").write_text(json.dumps(content, ensure_ascii=False), encoding="utf8")
    from output import release_workbook

    release_workbook(bundle, content, events, raw_panel)
    tmp = bundle.parent / "latest.partial"
    tmp.write_text(end)
    tmp.replace(bundle.parent / "latest.txt")
    print(
        f"{n_review} Bloomberg review definitions plus {len(EXTRA)} US series / {len(events):,} dated records through {end}"
    )
    if missing:
        print("Unavailable requests:", missing)
    print("Saved", bundle, "\nNow run main.py")


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    group = p.add_mutually_exclusive_group()
    group.add_argument("--offline", action="store_true")
    group.add_argument("--refresh", action="store_true")
    collect(**vars(p.parse_args()))
