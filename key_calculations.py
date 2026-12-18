"""US economic conditions. All scoring from checked announcements to the composite lives here."""

import math
import numpy as np
import pandas as pd

# The six groups follow Stage 1 Selection. A series has only one parent.
# Each row is (relative subgroup budget, initial members, optional members).
TREE = {
    "AI Infrastructure": {
        "Hardware": (2, "Chips Computers", ""),
        "Data centers": (1, "DC", ""),
    },
    "Non-AI Investment": {
        "Industrial": (
            1,
            "capex_mom ism_orders FactoryProd orders_mom",
            "ip_mom TCU construction_mom durable_mom MTIBCHNG MWINCHNG NFIB EMPIRE GACDFSA066MSFRBPHI ism_manufacturing_pmi BACTSAMFRBDAL RCHSINDX CHICAGO",
        ),
        "Residential": (1, "PERMIT HOUST HSN1F USPHTMOM USHBMIDX", "ETSLTOTL MBA_purchase"),
    },
    "Consumption": {
        "Spending": (2, "real_pce_mom RetailEx TOTALSA", "retail_mom RetailNoAuto NominalPCE CICRTOT"),
        "Confidence": (1, "ConsumerExp Michigan", "MIEXP CONF LANG ism_services_pmi"),
    },
    "Income": {
        "Purchasing power": (1, "real_income_proxy", "PersIncome"),
        "Wages": (2, "real_wage_proxy HourlyMoM", "PayYoY"),
    },
    "Employment": {
        "Hiring and hours": (
            1,
            "payroll_change AWHAETP ADP ISMHire",
            "PvtJobs USMMMNCH JTSJOR JTSQUR CIVPART ADPUWKLY",
        ),
        "Labor slack": (1, "ICSA CCSA UNRATE", "U6RATE"),
    },
    "Inflation": {
        "Consumer prices": (
            1,
            "core_cpi_mom core_pce_mom",
            "cpi_mom pce_mom CPILFESL cpi_yoy core_cpi_yoy pce_yoy core_pce_yoy",
        ),
        "Pipeline prices": (1, "ISMPrices CorePPI ImportPx", "PPI NAPMNPRC"),
    },
}
NEGATIVE = {"ICSA", "CCSA", "UNRATE", "U6RATE"}
EX_AI = "Overall ex AI"
GROUPS = list(TREE)
SUBS = {s: spec for branch in TREE.values() for s, spec in branch.items()}
MEMBERS = {s: spec[1].split() for s, spec in SUBS.items()}
PARENT = {k: s for s, (_, on, off) in SUBS.items() for k in (on + " " + off).split()}
PARENT.update({s: g for g, branch in TREE.items() for s in branch})
PARENT.update({g: "Overall" for g in GROUPS})
LEAVES = [k for keys in MEMBERS.values() for k in keys]
if len(set(LEAVES)) != len(LEAVES):
    raise ValueError("A component occurs in more than one subgroup")


# Legacy transforms. Use None when Bloomberg already supplies the change.
TRANSFORMS = {}
for rule, ids in {
    "None": """
        ADP ADPUWKLY CICRTOT CorePPI FactoryProd HourlyMoM ImportPx LEImom MBA
        MTIBCHNG MWINCHNG NominalPCE PPI PayYoY PersIncome PvtJobs RetailEx
        RetailNoAuto USMMMNCH USPHTMOM capex_mom construction_mom core_cpi_mom
        core_cpi_yoy core_pce_mom core_pce_yoy cpi_mom cpi_yoy durable_mom
        gdp_advance ip_mom orders_mom payroll_change pce_mom pce_yoy
        real_income_proxy real_pce_mom real_wage_proxy retail_mom TIC Trade
    """,
    "Chg": """
        BACTSAMFRBDAL CFNAI CHICAGO CONF ConsumerExp EMPIRE GACDFSA066MSFRBPHI
        ISMHire ISMPrices LANG MIEXP Michigan NAPMNPRC NFIB RCHSINDX USHBMIDX
        china_headline_pmi ism_manufacturing_pmi ism_orders ism_services_pmi
        ICSA CCSA CIVPART JTSJOR JTSQUR Saving TCU U6RATE UNRATE AWHAETP
    """,
    "Pct": """
        CPILFESL Chips Computers DC ETSLTOTL HOUST HSN1F PERMIT TOTALSA MBA_purchase
    """,
}.items():
    for key in ids.split():
        if key in TRANSFORMS:
            raise ValueError(f"Duplicate transform for {key}")
        TRANSFORMS[key] = rule


def needs_previous(k):
    return TRANSFORMS[k] != "None"


def revised_history(raw, events, meta):
    """Collect contiguous observations strictly before the first dated period.
    These observations have no announcement date and never enter the event panel.
    """
    raw = raw.copy()
    raw.index = pd.to_datetime(raw.index)
    if raw.index.has_duplicates:
        raise ValueError("Duplicate reference dates in observation history")
    for k, a, b in [
        ("real_income_proxy", "PersIncome", "pce_mom"),
        ("real_wage_proxy", "HourlyMoM", "cpi_mom"),
    ]:
        if a in raw and b in raw:
            raw[k] = (raw[a] - raw[b]).round(8)
    seeds = {}
    for k, first in events.groupby("id").reference.min().items():
        # No data before the approved start of separate publication.
        if k not in raw or k in {"Chips", "Computers", "DC", "Saving", "MBA_purchase"}:
            continue
        freq = meta["series"][k]["freq"]
        step = {"Monthly": "M", "Weekly": "W-SUN", "Quarterly": "Q"}.get(freq)
        if not step:
            continue
        limit = {"Monthly": 120, "Weekly": 480, "Quarterly": 40}[freq]
        ref = pd.Timestamp(first)
        boundary = ref.to_period(step)
        s = raw.loc[raw.index < ref, k].dropna().sort_index()
        periods = s.index.to_period(step)
        # Stop at a missing or ambiguous period. Do not bridge gaps.
        length = 0
        for n in range(1, min(len(s), limit + 1) + 1):
            if periods[-n] != boundary - n or (n < len(s) and periods[-n - 1] == periods[-n]):
                break
            length = n
        if length >= 1 + int(needs_previous(k)):
            prior = s.iloc[-length:]
            seeds[k] = [(day.strftime("%Y-%m-%d"), float(v)) for day, v in prior.items()]
    return seeds


def period_gaps(k, refs, frequency):
    """Use reference periods after tier selection. Release-day spacing is irrelevant."""
    dates = pd.to_datetime(refs)
    if frequency == "Weekly":
        adjacent = dates.diff().eq(pd.Timedelta(days=7))
    else:
        period = dates.dt.to_period("Q" if frequency == "Quarterly" else "M")
        adjacent = period.astype("int64").diff().eq(1)
    # BLS did not collect October 2025 unemployment. Retain its Sep-Nov comparison.
    if k == "UNRATE":
        adjacent |= refs.str[:7].eq("2025-11") & refs.shift().str[:7].eq("2025-09")
    return ~adjacent & refs.shift().notna()


def transform_input(k, value, inspect=False, gaps=None):
    """Apply one transform per release. Pct returns a fraction, as in Legacy."""
    rule = TRANSFORMS[k]
    if rule == "Pct":
        if (value <= 0).any():
            raise ValueError(f"Non-positive quantity for {k}. Review before scoring.")
        signal = value / value.shift(1) - 1
    elif rule == "Chg":
        signal = value.diff()
    else:
        signal = value.copy()
    if gaps is not None:
        signal = signal.mask(gaps)
    if inspect:
        current_value = value.iloc[-1]
        previous_value = value.iloc[-2] if len(value) > 1 else None
        print("1.", rule, previous_value, current_value, signal.iloc[-1])  # DEBUG 1
    return signal


def warm_inputs(k, seed):
    """Never take a difference across the warm-up and live data boundary."""
    values = pd.Series({ref: v for ref, v in seed}, dtype=float)
    return transform_input(k, values).dropna()


def calculate_z_score(signal, window, minimum, inspect=False):
    """Exclude this signal from the mean and sample standard deviation."""
    prior = signal.shift(1).rolling(window, min_periods=minimum)
    prior_mean = prior.mean()
    prior_sd = prior.std(ddof=1)
    z = (signal - prior_mean) / prior_sd.where(prior_sd > 1e-10)
    if inspect:
        prior_window = signal.iloc[-window - 1 : -1]
        mean, sd, latest_z = prior_mean.iloc[-1], prior_sd.iloc[-1], z.iloc[-1]
        print("2. Prior mean, SD, raw z", mean, sd, latest_z)  # DEBUG 2
    return prior_mean, prior_sd, z


def history_requirements(k, frequency, lookback):
    """Target and minimum counts of prior inputs for the z-score."""
    target = (
        lookback * 4
        if frequency == "Weekly"
        else max(4, lookback // 3) if frequency == "Quarterly" else lookback
    )
    return target, min(target, 24) if k == "DC" else target


def calculate_series(k, records, frequency, lookback, smooth, cap, inspect=False, seed=()):
    """A is a checked release, A-derived uses matched legs, B uses revised history."""
    x = records.sort_values("reference").reset_index(drop=True).copy()
    if x.reference.duplicated().any() or not x.published.is_monotonic_increasing:
        raise ValueError(f"Review dates for {k}")
    weekly = frequency == "Weekly"
    window, minimum = history_requirements(k, frequency, lookback)
    span = smooth * 4 if weekly else 1 if frequency == "Quarterly" else smooth
    lag = int(needs_previous(k))
    x["gap"] = period_gaps(k, x.reference, frequency) if lag else False
    x["signal"] = transform_input(k, x.value, inspect, x.gap)
    # Blank gaps never count as observations or displace valid history.
    past = warm_inputs(k, seed)
    past.index = np.arange(-len(past), 0)
    inputs = pd.concat([past, x.signal.dropna()])
    stats = calculate_z_score(inputs, window, minimum, inspect and len(x) > lag)
    for field, values in zip(("mean", "sd", "z"), stats):
        x[field] = values.reindex(x.index)
    prior_live = x.signal.notna().cumsum().shift(fill_value=0).to_numpy()
    past_count = prior_live + len(past)
    x["n"] = past_count.clip(max=window)
    x["warm_n"] = np.minimum(len(past), np.maximum(window - prior_live, 0))
    # Excel's range can span blank ledger rows. Count only numeric inputs.
    starts = np.append(inputs.index.to_numpy(), len(x))[past_count - x.n.to_numpy()]
    x["history_rows"] = np.where(x.n > 0, x.index.to_numpy() - starts, 0)
    x["warm"] = (x.warm_n.gt(0) & x.z.notna()).rolling(span, min_periods=1).max().astype(bool)
    x["signed"] = x.z * (-1 if k in NEGATIVE else 1)
    x["smooth"] = x.signed.rolling(span, min_periods=1).mean().where(x.signed.notna())
    x["score"] = x.smooth.clip(-cap, cap)
    # Mark a B observation in the transform and in the calibration separately.
    is_b = x.tier.eq("B")
    x["uses_b"] = is_b.rolling(span + lag, min_periods=1).max().astype(bool)
    b_input = is_b.rolling(1 + lag, min_periods=1).max().where(x.signal.notna())
    calibrated = b_input.dropna().rolling(window + 1, min_periods=1).max()
    x["cal_b"] = calibrated.reindex(x.index).fillna(0).rolling(span, min_periods=1).max().astype(bool)
    if inspect:
        latest_signed, latest_smoothed, latest_score = x.iloc[-1][["signed", "smooth", "score"]]
        print("3. Signed, smoothed, capped", latest_signed, latest_smoothed, latest_score)  # DEBUG 3
    return x


WEIGHT_WARMUP = 36


def weight_volatility(panel, lookback):
    """Use monthly score changes strictly before the current snapshot, even for weekly inputs."""
    prior = panel.diff().shift(1)
    minimum = min(WEIGHT_WARMUP, lookback)
    return prior.rolling(lookback, min_periods=minimum).std(ddof=1)


def weights(active, risk, method):
    """Relative weights within a subgroup. Preserve existing 40% and pair rules."""
    if len(active) == 1:
        return {active[0]: 1.0}, "Single"
    if len(active) == 2:
        return dict.fromkeys(active, 0.5), "Pair 50/50"
    if method == "equal" or any(not np.isfinite(risk[k]) or risk[k] <= 1e-10 for k in active):
        return dict.fromkeys(active, 1 / len(active)), "Equal" if method == "equal" else "Equal warm-up"
    remaining = {k: 1 / risk[k] for k in active}
    result = {}
    while remaining:
        scale = (1 - sum(result.values())) / sum(remaining.values())
        over = [k for k, v in remaining.items() if v * scale > 0.4]
        if not over:
            result.update({k: v * scale for k, v in remaining.items()})
            break
        for k in over:
            result[k] = 0.4
            del remaining[k]
    return result, "Inverse SD"


def group_budgets(available, local):
    """Respect target budgets subject to the component cap across a two-branch group."""
    if sum(len(local[s]) for s in available) < 2:
        return {}
    if len(available) == 1:
        return {available[0]: 1.0}
    a, b = available
    if len(local[a]) + len(local[b]) == 2:
        return {a: 0.5, b: 0.5}
    target = SUBS[a][0] / (SUBS[a][0] + SUBS[b][0])
    share_a = np.clip(target, 1 - 0.4 / max(local[b].values()), 0.4 / max(local[a].values()))
    return {a: share_a, b: 1 - share_a}


def combine_month(row, risk, method):
    """Build independent subgroup scores, group scores and signed contributions."""
    scores = {}
    local = {}
    rules = {}
    for sub, keys in MEMBERS.items():
        active = [k for k in keys if np.isfinite(row[k])]
        required = max(1 if len(keys) == 1 else 2, math.ceil(len(keys) / 2))
        if len(active) < required:
            continue
        w, rule = weights(active, risk, method)
        local[sub], rules[sub] = w, rule
        scores[sub] = sum(row[k] * v for k, v in w.items())
    for group, branch in TREE.items():
        available = [s for s in branch if s in scores]
        w = group_budgets(available, local)
        if w:
            local[group] = w
            scores[group] = sum(scores[s] * v for s, v in w.items())
    growth = [k for k in GROUPS[:-1] if k in scores]
    # A reading requires at least three activity groups. Keep missing groups blank.
    if len(growth) >= 3:
        scores["Activity"] = sum(scores[g] for g in growth) / len(growth)
        if "Inflation" in scores:
            n = len(growth) + 1
            local["Overall"] = {g: 1 / n for g in growth + ["Inflation"]}
            scores["Overall"] = (sum(scores[g] for g in growth) - scores["Inflation"]) / n
    # Separate diagnostic. Preserve the same minimum coverage and inflation sign.
    other = [g for g in growth if g != "AI Infrastructure"]
    if len(other) >= 3 and "Inflation" in scores:
        scores[EX_AI] = (sum(scores[g] for g in other) - scores["Inflation"]) / (len(other) + 1)
    return scores, {k: v for w in local.values() for k, v in w.items()}, rules


def calculate(
    events, meta, *, tier="A+B", lookback=60, smooth=1, cap=3, method="vol", example=None, seeds=None
):
    if not (12 <= lookback <= 120 and 1 <= smooth <= 12 and 1 <= cap <= 100):
        raise ValueError("Use 12–120 history months, 1–12 smoothing months and a cap from 1 to 100")
    seeds = {} if tier == "A" else (seeds or {})
    if tier == "A":
        events = events.loc[events.tier != "B"]
    end = pd.Timestamp(meta["end"])
    grid = pd.date_range("1995-01-01", end, freq="ME").union(pd.DatetimeIndex([end]))
    ledger, observed = {}, {}
    for k, rows in events.groupby("id", sort=False):
        freq = meta["series"][k]["freq"]
        frame = calculate_series(
            k, rows, freq, lookback, smooth, cap, inspect=(k == example), seed=seeds.get(k, ())
        )
        ledger[k] = frame
        # Preserve joint bulletin members in the ledger, then display the latest period once.
        x = frame.drop_duplicates("published", keep="last").copy()
        x.index = pd.to_datetime(x.published)
        age = {"Weekly": 28, "Quarterly": 125}.get(freq, 92)
        observed[k] = x.reindex(grid, method="ffill", tolerance=pd.Timedelta(days=age))
    series = list(
        dict.fromkeys([k for k in PARENT if k not in SUBS and k not in GROUPS] + ["Saving"] + list(ledger))
    )
    if example and example not in ledger:
        raise ValueError(
            f"No matched releases for {example}. Check the pull or choose a different DEBUG_SERIES."
        )

    def field(name):
        return pd.DataFrame({k: x[name] for k, x in observed.items()}, index=grid).reindex(columns=series)

    panel = field("score")
    risk = weight_volatility(panel, lookback)
    dates = grid[grid >= meta["start"]]
    monthly = [
        combine_month(row, vol, method)
        for row, vol in zip(panel.loc[dates].to_dict("records"), risk.loc[dates].to_dict("records"))
    ]
    levels, local, rules = [pd.DataFrame(list(x), index=dates) for x in zip(*monthly)]
    nodes = ["Overall", EX_AI, "Activity", *GROUPS, *SUBS]
    scores = pd.concat([levels.reindex(columns=nodes), panel.loc[dates]], axis=1)
    local = local.reindex(columns=list(PARENT))
    effective = local.copy()
    for g, branches in TREE.items():
        for s in branches:
            effective[s] = local[g] * local[s]
            for k in MEMBERS[s]:
                effective[k] = effective[s] * local[k]
    direction = {k: (-1 if k == "Inflation" else 1) for k in GROUPS}
    for g, branches in TREE.items():
        for s in branches:
            direction[s] = direction[g]
            for k in MEMBERS[s]:
                direction[k] = direction[g]
    impact = effective.mul(scores[effective.columns]).mul(pd.Series(direction))
    for keys in (GROUPS, list(SUBS), LEAVES):
        if not np.allclose(impact[keys].sum(axis=1, min_count=1), scores.Overall, equal_nan=True):
            raise ArithmeticError("Contribution reconciliation failed")
    if example:
        group_scores = scores[GROUPS].iloc[-1]
        latest_contributions = impact[LEAVES].iloc[-1]
        latest_core = scores.Overall.iloc[-1]
        selected_contribution = latest_contributions.get(example)
        print("4. Overall, selected contribution", latest_core, selected_contribution)  # DEBUG 4
    for keys in (GROUPS, list(SUBS), LEAVES):
        live = effective.loc[scores.Overall.notna(), keys]
        if not np.allclose(live.sum(axis=1), 1):
            raise ArithmeticError("Effective weights must add to one at each level")
    direct = field("uses_b").loc[dates, LEAVES].eq(True)
    calibration = field("cal_b").loc[dates, LEAVES].eq(True)
    b_share = effective[LEAVES].where(direct, 0).sum(axis=1).where(scores.Overall.notna())
    return dict(
        scores=scores,
        local=local,
        effective=effective,
        impact=impact,
        rules=rules,
        risk=risk.loc[dates],
        seeds=seeds,
        ledger=ledger,
        observed=observed,
        b_share=b_share,
        calibration=calibration,
        coverage=levels.reindex(columns=GROUPS).count(axis=1),
        lookback=lookback,
        smooth=smooth,
        cap=cap,
        tier=tier,
        method=method,
    )


def score_dynamics(scores):
    """Display only. Call after all weights, contributions and scores are final."""
    change = scores.diff()
    acceleration = change.diff()
    return change, acceleration
