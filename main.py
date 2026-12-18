"""Step 2. Debug or run locally. No Bloomberg session or network is used here."""

from pathlib import Path
import json
import sys

if __name__ == "__main__":
    from dashboard_assets.runtime import ensure_packages

    ensure_packages(True)

import pandas as pd
import yaml
import key_calculations as kc

# Try "ism_orders", "PERMIT", "ICSA", "payroll_change" or "DC".
DEBUG_SERIES = "PERMIT"
CALCULATIONS_ONLY = False
HISTORY = 60
SMOOTH = 1
CAP = 3
ROOT = Path(__file__).resolve().parent


def save_scores(bundle, meta, result):
    """Export the exact monthly panel for the offline Indicator Explorer."""
    scores = result["scores"].rename_axis("as_of")
    scores.attrs = {
        "pull_id": meta.get("pull_id"),
        "groups": kc.GROUPS,
        "subgroups": list(kc.SUBS),
        "parents": kc.PARENT,
        "selected": kc.LEAVES,
        "lookback": result["lookback"],
        "smoothing": result["smooth"],
        "cap": result["cap"],
    }
    dest = bundle / "scores.parquet"
    tmp = dest.with_suffix(".partial")
    scores.to_parquet(tmp, engine="pyarrow")
    tmp.replace(dest)
    print(f"Saved {dest} ({len(scores)} dates, {len(scores.columns)} scores)")


def main():
    config = yaml.safe_load((ROOT / "config.yml").read_text("utf8"))
    base = ROOT / config["output_dir"] / "us_activity"
    pointer = base / "latest.txt"
    if not pointer.exists():
        raise SystemExit("Run pull_data.py once before main.py.")
    bundle = base / pointer.read_text().strip()
    meta = json.loads((bundle / "metadata.json").read_text("utf8"))
    events = pd.read_parquet(bundle / "events.parquet")
    print("Using saved Bloomberg inputs through", meta["end"])
    example = {"ISMNO": "ism_orders", "CAP": "capex_mom", "CBEXP": "ConsumerExp"}.get(
        DEBUG_SERIES, DEBUG_SERIES
    )
    raw = pd.read_parquet(bundle / "observations.parquet")
    seeds = kc.revised_history(raw, events, meta)
    options = dict(lookback=HISTORY, smooth=SMOOTH, cap=CAP, seeds=seeds)
    result = kc.calculate(events, meta, example=example, **options)
    first_only = kc.calculate(events, meta, tier="A", **options)
    equal = kc.calculate(events, meta, method="equal", **options)

    # Presentation only. No input to any of the three score calculations.
    result["change"], result["acceleration"] = kc.score_dynamics(result["scores"])
    recent = pd.concat(
        {key: result[key]["Overall"].tail(3) for key in ("scores", "change", "acceleration")}, axis=1
    )
    print(recent.round(6))

    # Compare these objects with the Tree sheet and the HTML before rendering.
    group_scores = result["scores"][kc.GROUPS].iloc[-1]
    subgroup_scores = result["scores"][list(kc.SUBS)].iloc[-1]
    indicator_calculation = result["ledger"][example].tail(3)
    indicator_weights = result["effective"][kc.LEAVES].iloc[-1]
    indicator_contributions = result["impact"][kc.LEAVES].iloc[-1]
    subgroup_weights = result["local"][list(kc.SUBS)].iloc[-1]
    selected_subgroup = kc.PARENT.get(example)
    selected_group = kc.PARENT.get(selected_subgroup)
    selected_path = [k for k in [selected_group, selected_subgroup, example] if k]
    trace = pd.DataFrame(
        {
            k: result[k].iloc[-1].reindex(selected_path)
            for k in ("scores", "change", "acceleration", "local", "effective", "impact", "risk")
        }
    )
    overall = result["scores"]["Overall"].iloc[-1]
    comparison = pd.DataFrame(
        {k: v["scores"].iloc[-1] for k, v in [("A+B", result), ("A only", first_only), ("Equal", equal)]}
    )
    print(trace.round(6))
    print(comparison.loc[["Overall", kc.EX_AI, *kc.GROUPS, *kc.SUBS]].round(4))  # STOP BEFORE OUTPUT
    if CALCULATIONS_ONLY:
        return result

    from output import write_reports

    write_reports(ROOT, bundle, meta, result, first_only, equal)
    save_scores(bundle, meta, result)
    print("Run dashboard.py for the market comparison.")
    return result


if __name__ == "__main__":
    main()
