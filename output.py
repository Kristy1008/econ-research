"""Presentation only. The monthly inputs and every score in the default view come from Python."""

import json
import tempfile
from pathlib import Path

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as col
from plotly.offline import get_plotlyjs

import key_calculations as kc

NAVY = "#122C40"
INK = "#18384B"
TEAL = "#007768"
LIGHT = "#E1F4EF"
PALE = "#F1F6F8"
GRAY = "#526978"
RUST = "#AB482A"
NUM = "+0.0000;-0.0000;0.0000"
PCT = "0.00%"
RAW = "0.00##"


# Show the default exclusions at the point where the user can reverse them.
ALTERNATIVES = {
    "NominalPCE": "Use real PCE growth for the same spending measure.",
    "PersIncome": "Use real income. Nominal income still supplies one leg.",
    "HourlyMoM": "Use real hourly pay. Nominal MoM still supplies one leg.",
    "PayYoY": "Prefer the real MoM proxy over nominal pay at either horizon.",
    "CPILFESL": "Use core CPI YoY instead of growth from the core CPI level.",
    "cpi_mom": "Use headline CPI YoY. MoM still deflates hourly pay.",
    "core_cpi_mom": "Use core CPI YoY.",
    "pce_mom": "Use headline PCE YoY. MoM still deflates personal income.",
    "core_pce_mom": "Use core PCE YoY.",
    "ADPUWKLY": "Short weekly history. The monthly ADP series is selected.",
    "LANG": "Historical series. The last dated observation in the review was in 2021.",
}
COMPARISONS = {
    "CFNAI": "Broad activity benchmark spanning several groups.",
    "LEImom": "Leading index benchmark with overlapping components.",
    "gdp_advance": "Quarterly benchmark for the whole economy.",
    "china_headline_pmi": "Chinese manufacturing survey outside the US basket.",
    "TIC": "International capital flows sit outside these six groups.",
    "Trade": "Net external demand sits outside these six groups.",
    "Saving": "A higher saving rate can reflect stronger income or weaker spending.",
    "MBA": "The purchase index isolates home buying. The market index also covers refinancing.",
}


def selection_reason(key, meta, result):
    m = meta["series"][key]
    if key in kc.LEAVES:
        if not valid(result["effective"][key].iloc[-1]):
            return "Selected but no effective weight at cutoff. See Coverage."
        if key in ("real_income_proxy", "real_wage_proxy"):
            return "Real growth proxy replaces nominal growth."
        if key in ("cpi_yoy", "core_cpi_yoy", "pce_yoy", "core_pce_yoy"):
            return "YoY preferred over MoM for the same price measure."
        if key in ("retail_mom", "RetailEx", "RetailNoAuto"):
            return "Distinct retail coverage. The three sales measures overlap."
        if key in ("Michigan", "MIEXP", "CONF", "ConsumerExp"):
            return "Survey headline and expectations overlap."
        if key in ("payroll_change", "PvtJobs", "USMMMNCH"):
            return "Total, private and manufacturing payrolls overlap."
        if key == "MBA_purchase":
            return "Purchase applications on the same-week MBA report date (B)."
        return "Included in the broad basket."
    if key in kc.CANDIDATES:
        return ALTERNATIVES.get(key, "Optional input.")
    if key in COMPARISONS:
        return COMPARISONS[key]
    return {
        "Daily": "Daily comparison series outside the release basket.",
        "Calendar": "Calendar link only. No approved dated input for this series.",
        "Unverified": "No approved date and value pairing in this pull.",
    }.get(m["cat"], "Outside the current composite.")


def valid(x):
    return x is not None and not pd.isna(x)


def clean(x):
    return None if not valid(x) else x.item() if isinstance(x, np.generic) else x


def title(meta, k):
    return meta["series"].get(k, {}).get("name", k)


# Release evidence and economic interpretation are independent.
# C is a reader-facing label only. No C events enter the score engine.
BASIS_GUIDE = [
    (
        "A",
        "First print",
        "Bloomberg provides the initial value and its actual release day. Joint reports retain their separate reference periods.",
    ),
    (
        "A-derived",
        "Calculated from A",
        "Two first prints for the same period are combined. The result is available when both inputs are public.",
    ),
    (
        "B",
        "Revised value",
        "Revised value on its own verified release date or on a matched parent report date. Earlier revisions may affect the result.",
    ),
    (
        "C",
        "Reference only",
        "No usable release day for scoring. No score or weight. C is a display label only. A missing or expired reading stays blank.",
    ),
]
PROXY_GUIDE = {
    # Kind, comparison target, specific difference from the target.
    "AWHAETP": (
        "Index comparison",
        "LEI · manufacturing hours",
        "Private-sector hours include services. The LEI hours component covers manufacturing.",
    ),
    "capex_mom": (
        "Index comparison",
        "LEI · core capital goods orders",
        "The input is the reported monthly growth rate. It does not replicate the LEI construction of the orders series.",
    ),
    "orders_mom": (
        "Index comparison",
        "LEI and CFNAI · selected orders",
        "Total factory orders include more products than the consumer goods and materials subset.",
    ),
    "CONF": (
        "Index comparison",
        "LEI · consumer expectations",
        "Headline confidence includes current conditions as well as expectations.",
    ),
    "ip_mom": (
        "Index comparison",
        "CEI and CFNAI · industrial output",
        "Reported monthly growth differs from the production index level and its transformation.",
    ),
    "payroll_change": (
        "Index comparison",
        "CEI and CFNAI · payroll employment",
        "The input is the monthly number of jobs added or lost. The source series for the benchmarks is the payroll count.",
    ),
    "FactoryProd": (
        "Index comparison",
        "CFNAI · manufacturing output",
        "The input is reported monthly growth. CFNAI transforms the manufacturing output index.",
    ),
    "TCU": (
        "Index comparison",
        "CFNAI · manufacturing utilization",
        "Total utilization also covers mining and utilities.",
    ),
    "durable_mom": (
        "Index comparison",
        "CFNAI · real durable orders",
        "The input is a nominal monthly change. The Chicago Fed series adjusts for prices.",
    ),
    "real_pce_mom": (
        "Index comparison",
        "CFNAI · real spending",
        "The input is published real spending growth. CFNAI takes log changes of the real spending level.",
    ),
    "TOTALSA": (
        "Index comparison",
        "CFNAI · real vehicle spending",
        "Annualized vehicle sales count units. Real spending also reflects the vehicle mix.",
    ),
    "retail_mom": (
        "Index comparison",
        "CFNAI · real retail sales",
        "Nominal retail sales growth includes price changes. The benchmark adjusts for prices.",
    ),
    "PvtJobs": (
        "Index comparison",
        "CFNAI · private employment",
        "Monthly job additions differ from the growth rate calculated from the private payroll count.",
    ),
    "JTSJOR": (
        "Index comparison",
        "CFNAI · job openings",
        "The openings rate uses a denominator. The benchmark uses openings data in count and ratio measures.",
    ),
    "real_income_proxy": (
        "Calculated",
        "Real personal income growth",
        "Nominal income MoM minus PCE inflation MoM, in percentage points. Require both releases on the same day.",
    ),
    "real_wage_proxy": (
        "Calculated",
        "Real hourly pay growth",
        "Hourly earnings MoM minus CPI inflation MoM, in percentage points. Use the later publication date.",
    ),
    "Chips": (
        "AI exposure",
        "AI hardware demand",
        "Chip production also serves consumer electronics, vehicles and other non-AI uses.",
    ),
    "Computers": (
        "AI exposure",
        "AI computing investment",
        "Computer production includes ordinary equipment purchases as well as server demand.",
    ),
    "DC": (
        "AI exposure",
        "AI data center investment",
        "Private data center construction includes conventional cloud capacity. It excludes purchases of chips and servers.",
    ),
}
PROXY_SOURCES = [
    (
        "Conference Board LEI and CEI components",
        "https://www.conference-board.org/pdf_free/press/US%20LEI%20Technical%20Notes-Mar%202026.pdf",
    ),
    (
        "Chicago Fed CFNAI inputs and transformations",
        "https://www.chicagofed.org/-/media/publications/cfnai/background/cfnai-indicators-list-pdf.pdf",
    ),
]


def write_basis_guide(w, sh, meta):
    """A shared reference page for the input and results workbooks."""
    sh.set_tab_color(TEAL)
    sh.hide_gridlines(2)
    sh.set_zoom(85)
    sh.freeze_panes(8, 1)
    sh.set_landscape()
    sh.fit_to_pages(1, 1)
    for i, width in enumerate((38, 18, 18, 35, 70)):
        sh.set_column(i, i, width)

    def form(bg, ink, bold=False, size=10):
        return w.add_format(
            dict(
                bg_color=bg,
                font_color=ink,
                bold=bold,
                font_size=size,
                text_wrap=True,
                indent=1,
                valign="vcenter",
            )
        )

    bar = form(NAVY, "white", True, 15)
    head = form(TEAL, "white", True)
    body = [form("white", INK), form(PALE, INK)]
    sh.set_row(0, 32)
    sh.merge_range("A1:E1", "Release basis and proxy guide    /    US economic conditions", bar)
    for i, (tier, name, note) in enumerate(BASIS_GUIDE, 1):
        sh.set_row(i, 28)
        sh.write(i, 0, tier + "   /   " + name, head)
        sh.merge_range(i, 1, i, 4, note, body[i % 2])
    sh.set_row(5, 32)
    sh.merge_range(
        "A6:E6",
        "Proxy means an indirect measure. The release basis describes the data. A series can be an A first print and a proxy for an index input. Proxy labels have no effect on weights.",
        body[1],
    )
    sh.set_row(6, 28)
    sh.merge_range(
        "A7:E7",
        "Index comparisons reflect the review workbook. Calculated measures and AI exposure are our own research choices. Default indicates initial basket selection.",
        body[0],
    )
    sh.set_row(7, 25)
    sh.write_row(
        7,
        0,
        ["Indicator", "Default", "Proxy type", "Target", "How it differs or how it is calculated"],
        head,
    )
    for i, (key, (kind, target, note)) in enumerate(PROXY_GUIDE.items(), 8):
        sh.set_row(i, 46)
        sh.write_row(
            i, 0, [title(meta, key), "On" if key in kc.LEAVES else "Off", kind, target, note], body[i % 2]
        )
    sh.autofilter(7, 0, 7 + len(PROXY_GUIDE), 4)
    for j, (name, url) in enumerate(PROXY_SOURCES, 9 + len(PROXY_GUIDE)):
        sh.merge_range(j, 0, j, 4, "", body[0])
        sh.write_url(j, 0, url, string=name)


def index_names(m):
    """Retain the qualifiers in Economic Indicator Review columns J to M."""
    names = []
    for field in ("lei", "ecs", "sur", "other"):
        note = (m.get(field) or "").strip()
        if note in {"", "No", "—", "Index itself", "N/A"}:
            continue
        if field == "ecs" and note.startswith("Yes"):
            names.append(note.replace("Yes", "Bloomberg US ECSU", 1).replace(" • ", " · "))
        elif field == "lei":
            names.append(note.replace(" • ", " · "))
        else:
            names.extend(v for v in note.split(" • ") if v != "Index itself")
    return list(dict.fromkeys(names))


def release_facts(meta, frames):
    """Identify first dates from dated events only. Keep parent dates and proxy starts separate."""
    info = {}
    for k, m in meta["series"].items():
        frame = frames.get(k)

        def first(tier):
            if frame is None:
                return None
            days = frame.loc[frame.tier == tier, "published"]
            return str(days.min()) if len(days) else None

        a, b, derived = first("A"), first("B"), first("A-derived")
        parent = None
        if b:
            key = frame.loc[frame.tier == "B", "parent"].iloc[0]
            parent = "Own revised print" if k == key else meta["series"][key]["name"]
        if a:
            date = "Own release date"
            initial = "Yes"
            if b:
                date += " + earlier parent dates" if k != key else " (includes revisions)"
                initial = "First prints on A dates only"
        elif derived:
            date = "Same-day inputs" if k == "real_income_proxy" else "Later input date"
            initial = "Derived from two first prints"
        elif b:
            date = "Parent date only"
            initial = "No matched first print"
        else:
            date = "No matched event"
            initial = "Unverified"
        info[k] = dict(
            indices=index_names(m),
            date=date,
            initial=initial,
            first=a,
            derived=derived,
            parent=parent,
            first_b=b,
            last_b=str(frame.loc[frame.tier == "B", "published"].max()) if b else None,
        )
    return info


def release_panels(events, raw):
    """Pair each release with PX_LAST for its own reference date, including joint reports."""
    dated = events.loc[events.tier.isin(["A", "B"])].sort_values(["published", "id", "reference"]).copy()
    # Align the newest period on the last row of each day. Earlier simultaneous
    # prints occupy extra rows above it. A missing PX_LAST keeps its own slot.
    dated["slot"] = -dated.groupby(["published", "id"]).cumcount(ascending=False)
    dates = raw.index.get_indexer(dated.reference)
    columns = raw.columns.get_indexer(dated.id)
    if (columns < 0).any():
        raise ValueError("Missing reference history column for a dated series")
    dated["last"] = np.nan
    known = dates >= 0
    dated.loc[known, "last"] = raw.to_numpy(copy=False)[dates[known], columns[known]]

    def wide(rows, field):
        panel = rows.pivot(index=["published", "slot"], columns="id", values=field).sort_index()
        panel.index = panel.index.get_level_values("published")
        return panel.reindex(columns=[k for k in raw if k in panel])

    return wide(dated.loc[dated.tier == "A"], "value"), wide(dated, "last")


def wide_excel(path, frame):
    """Write the same columns and numeric cells as Parquet, without filling gaps."""
    with xlsxwriter.Workbook(path, {"constant_memory": True}) as book:
        sheet = book.add_worksheet("Data")
        sheet.set_tab_color(TEAL)
        sheet.freeze_panes(1, 1)
        sheet.set_zoom(85)
        sheet.set_column(0, 0, 16)
        sheet.set_column(1, len(frame.columns) - 1, 25)
        sheet.set_row(0, 54)
        header = book.add_format(dict(bold=True, font_color="white", bg_color=TEAL,
                                      text_wrap=True, valign="vcenter", indent=1))
        day = book.add_format(dict(num_format="yyyy-mm-dd", bg_color=PALE, font_color=INK))
        number = book.add_format(dict(num_format="#,##0.00######", font_color=INK))
        for j, name in enumerate(frame.columns):
            sheet.write_string(0, j, name, header)
            sheet.write_comment(0, j, frame.attrs["notes"][name], {"width": 325, "height": 105})
        sheet.autofilter(0, 0, len(frame), len(frame.columns) - 1)
        values = frame.iloc[:, 1:].to_numpy(dtype=float)
        for i, stamp in enumerate(frame["Date"]):
            sheet.write_datetime(i + 1, 0, stamp.to_pydatetime(), day)
            for j in np.flatnonzero(~np.isnan(values[i])):
                sheet.write_number(i + 1, int(j) + 1, float(values[i, j]), number)


def export_histories(folder, meta, events, raw, benchmarks, benchmark_info):
    """Save reusable Bloomberg histories separately from the model's dated bundle."""
    first, latest = release_panels(events, raw)
    info = {**meta["series"], **benchmark_info}
    # raw contains a separate PX_LAST request for each release series. Other
    # columns retain their requested field, including several non-price estimates.
    period = pd.concat([
        raw[[k for k in raw if info[k]["cat"] == "Release" or info[k]["field"] == "PX_LAST"]],
        benchmarks[[k for k in benchmarks if info[k]["field"] == "PX_LAST"]],
    ], axis=1).sort_index().dropna(how="all")

    parents = {}
    inherited = events.loc[(events.tier == "B") & (events.id != events.parent)]
    for (k, parent), rows in inherited.groupby(["id", "parent"]):
        parents[k] = (f"Uses the {info[parent]['name']} release date for matched reference periods "
                      f"from {rows.reference.min()} through {rows.reference.max()}.")
    joint = "Repeated dates retain joint releases in reference order, newest on the last row."
    tables = [
        ("Actual_Release_Date_Initial_Value", first, "A only. Bloomberg ACTUAL_RELEASE. " + joint),
        ("Actual_Release_Date_PX_LAST", latest,
         "Current PX_LAST matched by reference period to the original announcement day. "
         "May include revisions made later and matched parent report dates. " + joint),
        ("Period_Date_PX_LAST", period,
         "Economic reference date or market observation day. PX_LAST may include subsequent revisions."),
    ]
    with tempfile.TemporaryDirectory(dir=folder) as tmp:
        for stem, panel, note in tables:
            labels = [info[k]["name"] for k in panel]
            if len({n.casefold() for n in ["Date", *labels]}) != len(labels) + 1:
                raise ValueError(f"Duplicate indicator name in {stem}")
            notes = {"Date": f"Through {meta['end']}. {note}"}
            for k, name in zip(panel, labels):
                field = "ACTUAL_RELEASE" if panel is first else "PX_LAST"
                text = f"{info[k]['symbol']} | {field} | {k}"
                if panel is latest and k in parents:
                    text += "\n" + parents[k]
                notes[name] = text
            frame = panel.set_axis(labels, axis=1).reset_index(drop=True)
            frame.insert(0, "Date", pd.to_datetime(panel.index).to_numpy())
            frame.attrs = {"notes": notes, "cutoff": meta["end"]}
            frame.to_parquet(Path(tmp) / (stem + ".parquet"), engine="pyarrow", index=False)
            wide_excel(Path(tmp) / (stem + ".xlsx"), frame)
        for path in sorted(Path(tmp).iterdir()):
            dest = folder / path.name
            try:
                path.replace(dest)
            except PermissionError as exc:
                raise PermissionError(f"Close {dest} and rerun pull_data.py to refresh all exports.") from exc
            print("Saved", dest)


def release_workbook(bundle, meta, events, raw):
    """Pull-stage audit file, independent of the score calculation."""
    frames = dict(list(events.groupby("id")))
    info = release_facts(meta, frames)
    order = kc.CANDIDATES
    with tempfile.TemporaryDirectory(dir=bundle) as tmp:
        source = Path(tmp) / "US_Release_Data.xlsx"
        with xlsxwriter.Workbook(source, {"strings_to_urls": False, "constant_memory": True}) as w:
            titlebar = w.add_format(
                dict(font_size=15, bold=True, bg_color=NAVY, font_color="white", valign="vcenter", indent=1)
            )
            heading = w.add_format(
                dict(
                    bold=True, bg_color=TEAL, font_color="white", text_wrap=True, valign="vcenter", indent=1
                )
            )
            note = w.add_format(
                dict(font_color=GRAY, bg_color=PALE, text_wrap=True, valign="vcenter", indent=1)
            )
            fmts = {}

            def sheet(name, caption, explain, widths, labels):
                sh = w.add_worksheet(name)
                sh.freeze_panes(3, 2)
                sh.hide_gridlines(2)
                sh.set_zoom(82)
                sh.set_tab_color(TEAL)
                for i, width in enumerate(widths):
                    sh.set_column(i, i, width)
                sh.set_row(0, 32)
                sh.merge_range(
                    0, 0, 0, min(6, len(labels) - 1), caption + "   /   " + meta["end"], titlebar
                )
                sh.set_row(1, 40)
                sh.merge_range(1, 0, 1, min(6, len(labels) - 1), explain, note)
                sh.set_row(2, 38)
                sh.write_row(2, 0, labels, heading)
                return sh

            def row(sh, i, values, dates=(), height=19):
                sh.set_row(i, height)
                for j, v in enumerate(values):
                    key = (i % 2, j in dates)
                    if key not in fmts:
                        fmts[key] = w.add_format(
                            dict(
                                bg_color=PALE if i % 2 else "#FFFFFF",
                                font_color=INK,
                                valign="vcenter",
                                text_wrap=True,
                                num_format="yyyy-mm-dd" if j in dates else "General",
                            )
                        )
                    if j in dates and v:
                        v = pd.Timestamp(v).to_pydatetime()
                    sh.write(i, j, v, fmts[key])

            write_basis_guide(w, w.add_worksheet("Basis and proxies"), meta)
            sh = sheet(
                "Basket",
                "US indicator selection",
                "Chg = current − previous. Pct = current / previous − 1. None = use the change as reported. Dates show the first match in this pull.",
                [22, 35, 13, 22, 20, 23, 28, 24, 18, 18, 38, 18, 18, 43, 26, 43],
                [
                    "ID",
                    "Indicator",
                    "Default",
                    "Group",
                    "Subgroup",
                    "Bloomberg ticker",
                    "Release date source",
                    "Initial value",
                    "First own release with initial value",
                    "First derived value",
                    "Parent report indicator",
                    "First B release",
                    "Last B release",
                    "Indicator Index Used",
                    "Input to z-score",
                    "Why off by default",
                ],
            )
            for i, k in enumerate(order, 3):
                f = info[k]
                m = meta["series"][k]
                sub = kc.PARENT[k]
                row(
                    sh,
                    i,
                    [
                        k,
                        m["name"],
                        "On" if k in kc.LEAVES else "Off",
                        kc.PARENT[sub],
                        sub,
                        m["symbol"],
                        f["date"],
                        f["initial"],
                        f["first"],
                        f["derived"],
                        f["parent"],
                        f["first_b"],
                        f["last_b"],
                        "\n".join(f["indices"]) or "Unverified",
                        kc.TRANSFORMS[k],
                        ALTERNATIVES.get(k) if k not in kc.LEAVES else None,
                    ],
                    (8, 9, 11, 12),
                    max(48, 19 * len(f["indices"]) + 14),
                )
            sh.autofilter(2, 0, i, 15)
            sh = sheet(
                "Releases",
                "Dated input values",
                "Filter by ID and keep reference periods in ascending order. Same-day releases keep each period. The parent date applies to B only. All inputs appear here, including the legs of derived measures.",
                [22, 38, 17, 17, 15, 19, 16, 46, 34, 26, 26],
                [
                    "ID",
                    "Indicator",
                    "Reference date",
                    "Release date used",
                    "Basis",
                    "Value",
                    "Units",
                    "Source",
                    "Parent or inputs",
                    "Bloomberg ticker",
                    "Input to z-score",
                ],
            )
            for i, t in enumerate(events.sort_values(["id", "reference"]).itertuples(), 3):
                m = meta["series"][t.id]
                row(
                    sh,
                    i,
                    [
                        t.id,
                        m["name"],
                        t.reference,
                        t.published,
                        t.tier,
                        t.value,
                        m["unit"],
                        t.source,
                        t.parent if t.tier != "A" else "",
                        m["symbol"],
                        kc.TRANSFORMS[t.id],
                    ],
                    (2, 3),
                    29,
                )
            sh.autofilter(2, 0, i, 10)
            sh = sheet(
                "Reference history",
                "Bloomberg observation history",
                "Economic observations only. PX_LAST may be revised. Reference dates are not announcement dates. The model can draw earlier inputs from these values for its historical mean and SD.",
                [24, 40, 19, 21, 22, 27, 21],
                ["ID", "Indicator", "Reference date", "Historical value", "Unit", "Ticker", "Field"],
            )
            i = 2
            for k in sorted(frames):
                if k not in raw:
                    continue
                m = meta["series"][k]
                for dt, v in raw[k].dropna().items():
                    i += 1
                    row(sh, i, [k, m["name"], dt, float(v), m["unit"], m["symbol"], "PX_LAST"], (2,), 26)
            sh.autofilter(2, 0, i, 6)
        dest = bundle / source.name
        try:
            source.replace(dest)
        except PermissionError:
            dest = bundle / ("US_Release_Data_" + pd.Timestamp.now().strftime("%H%M%S") + ".xlsx")
            source.replace(dest)
        print("Saved", dest)


def guide():
    return [
        (
            "Question",
            "How strong are the latest readings relative to their own history? A positive reading can reflect a smaller decline. Scores are dimensionless and do not predict GDP, earnings or returns.",
        ),
        (
            "Overall",
            "Average of the available growth groups and the negative of Inflation. At least three growth groups and Inflation are required. A higher price score signals stronger inflation pressure relative to its history. Activity excludes prices.",
        ),
        (
            "Overall ex AI",
            "Remove the AI Infrastructure group. Weight available groups equally and subtract Inflation. Require three non-AI activity groups and Inflation. Broad investment orders may still reflect some AI spending.",
        ),
        (
            "Reading the tree",
            "Expand the outline at the left. Local is the share of the immediate parent. Effective multiplies all weights up the tree. Impact includes the price sign. Sum only one depth at a time. A blank has no usable score or no parent allocation.",
        ),
        (
            "Allocation",
            "Equal top weights limit the effect of basket size. Industrial and Residential each receive half of Non-AI Investment. Hardware and Spending start at two shares each against one for their sibling. The two real Income measures split evenly. An unavailable branch releases its budget.",
        ),
        (
            "Within subgroups",
            "Use the inverse sample SD of prior monthly score changes and normalize to 100%. Cap each weight at 50% and redistribute the excess proportionally. Two eligible indicators each take 50%. One takes 100%.",
        ),
        (
            "Group guardrails",
            "Skip missing changes. A sample SD requires two prior changes and must be positive. Omit unavailable SDs when comparing inputs. A group needs two contributors unless only one is selected. Adjust branch budgets to keep any one indicator within 50% of a multi-input group.",
        ),
        (
            "Chart interpretation",
            "Score is the final reading. Change is this score minus the previous monthly reading. Acceleration is this change minus the previous change. Both are display statistics. Acceleration has no effect on any score or weight. A missing score leaves its adjacent comparisons blank.",
        ),
        (
            "Input rule",
            "A uses ACTUAL_RELEASE matched to its Bloomberg announcement. The period is distinct from the release day. Approved joint bulletins retain each period before evaluating the newest one on the common day. The oldest member can rely on the period view. Timestamps are day-level.",
        ),
        (
            "Revised warm-up",
            "By default A + B uses earlier revised inputs for the z-score mean and SD only. None needs one dated reading. Chg and Pct need two. No earlier history is used for AI. Later revisions can affect past scores and subsequent weights. Dated only omits this warm-up. A only excludes both B and warm-up.",
        ),
        (
            "Input transform",
            "Chg = current − previous, including PMI and claims. Pct = current / previous − 1, expressed as a fraction. None = use the reported change directly, including MoM growth and payroll additions. See Prints column S.",
        ),
        (
            "Standardization",
            "Subtract the mean of prior transformed inputs and divide by their sample SD. Exclude the current input. Weekly history uses four slots per month. Chg and Pct skip gaps. UNRATE retains the September to November 2025 comparison. A zero SD gives a blank.",
        ),
        (
            "Timing",
            "After applying the sign, average the selected number of recent valid scores within the smoothing window and cap at the displayed limit. Expire monthly observations after 92 days, weekly after 28 and quarterly after 125. Month-end history includes the latest cutoff.",
        ),
        (
            "A-derived",
            "Real income approximates nominal income growth less monthly PCE inflation from the same report. Real hourly pay subtracts monthly CPI inflation and uses the later release. Transfers can distort income. Both nominal series remain inputs only to the real proxies by default.",
        ),
        (
            "B sources",
            "B includes own dated revisions and PX_LAST on matched parent dates. Hardware inherits industrial production. Data centers inherit construction. Saving uses the same-period nominal spending date from Oct 2010. No parent means no score.",
        ),
        (
            "Housing and claims",
            "Sep 2013 new home sales and Sep 2025, Nov 2025 and Feb 2026 permits use dated B revisions. A only omits them. Continuing claims for Sep 19 to Nov 7, 2025 enter on Nov 20. MBA purchase levels use same-week market survey dates as B and are on by default.",
        ),
        (
            "History extensions",
            "Early ISM orders, consumer expectations and real PCE use PMI, confidence and core PCE dates, respectively. Real PCE B values are revised, with mean absolute revision 0.21 pp in the earlier 141-period audit. Past B can affect calibration and weights. A only excludes B before scoring.",
        ),
        (
            "Short history",
            "Only data centers can start with the smaller of 24 changes and the chosen target. The window grows to the target. This estimate is provisional. Chip and computer production include non-AI demand. Broad investment measures may contain tech spending. These proxies cannot isolate exact AI spending.",
        ),
        (
            "Limitations",
            "Two views from one vendor cannot rule out vendor corrections. The mix of groups can change as coverage grows. The B share measures current transform exposure. Compare the A-only history before drawing publication conclusions.",
        ),
        (
            "Reproduction",
            "Run pull_data.py to update data, then main.py to compute both reports. Parameters and membership are in main.py and key_calculations.py. This workbook records the run. Prints feeds Summary, Change, Acceleration and Impact. Local weights, eligible cells and alternative runs are fixed by Python. Rerun for a different basket.",
        ),
        (
            "Saving source",
            "BEA Personal Income and Outlays, October 2010. https://www.bea.gov/news/2010/personal-income-and-outlays-october-2010",
        ),
    ]


def workbook(path, meta, result, first, equal):
    w = xlsxwriter.Workbook(str(path), {"strings_to_urls": False})

    def fmt(bg="#FFFFFF", fg=INK, bold=False, num=None, size=10, align="left", wrap=False, **extra):
        return w.add_format(
            dict(
                font_name="Calibri",
                font_size=size,
                bg_color=bg,
                font_color=fg,
                bold=bold,
                num_format=num or "General",
                align=align,
                valign="vcenter",
                indent=extra.pop("indent", 1),
                text_wrap=wrap,
                **extra,
            )
        )

    titlebar = fmt(NAVY, "#FFFFFF", True, size=17)
    head = fmt("#244559", "#FFFFFF", True, wrap=True)
    band = fmt(TEAL, "#FFFFFF", True)
    tip = fmt(PALE, GRAY, wrap=True)
    link = fmt(LIGHT, TEAL, True, underline=1, align="center")
    styles = {}

    def style(level=0, form=None, **kw):
        ident = (level, form, tuple(kw.items()))
        if ident not in styles:
            bg = ["#FFFFFF", PALE, LIGHT, NAVY, "#FFF2E5"][level]
            fg = "#FAFEFF" if level == 3 else RUST if level == 4 else TEAL if level == 2 else INK
            styles[ident] = fmt(bg, fg, level >= 2, form, align="right" if form else "left", **kw)
        return styles[ident]

    sheets = {
        k: w.add_worksheet(k)
        for k in [
            "Summary",
            "Trend",
            "Selection",
            "Basis and proxies",
            "Charts",
            "Tree",
            "Change",
            "Acceleration",
            "Local",
            "Weights",
            "Impact",
            "A only",
            "Equal",
            "Prints",
            "Coverage",
            "Method",
        ]
    }

    def setup(tab, caption, widths, explain, headers=None, nf=1):
        sh = sheets[tab]
        sh.hide_gridlines(2)
        sh.set_zoom(83)
        sh.set_landscape()
        sh.set_margins(0.25, 0.25, 0.35, 0.35)
        sh.fit_to_pages(1, 0)
        sh.set_default_row(19)
        sh.set_tab_color(
            TEAL if tab in ["Summary", "Tree", "Charts", "Change", "Acceleration"] else "#7395A5"
        )
        for c, width in enumerate(widths):
            sh.set_column(c, c, width)
        n = min(len(widths), 10)
        sh.merge_range(0, 0, 0, n - 2, caption, titlebar)
        sh.set_row(0, 34)
        sh.write_url(
            0,
            n - 1,
            "internal:" + ("Charts" if tab == "Summary" else "Summary") + "!A1",
            link,
            "Charts ↗" if tab == "Summary" else "Summary",
        )
        sh.merge_range(1, 0, 1, n - 1, explain, tip)
        sh.set_row(1, 32)
        if headers:
            sh.write_row(3, 0, headers, head)
            sh.set_row(3, 34)
            sh.freeze_panes(4, nf)
        return sh

    write_basis_guide(w, sheets["Basis and proxies"], meta)
    facts = release_facts(meta, result["ledger"])
    scores = result["scores"]
    latest = scores.iloc[-1]
    group = kc.GROUPS
    treeorder = ["Overall"]
    for g, subs in kc.TREE.items():
        treeorder.append(g)
        for s in subs:
            treeorder.extend([s, *kc.MEMBERS[s]])
    order = treeorder + ["Activity", "Saving"]
    order.extend(k for k in scores if k not in order)
    lastdate = meta["end"]

    def write(sh, r, c, value, sty):
        sh.write(r, c, clean(value), sty)

    primary = ["Overall", kc.EX_AI, *group, *kc.SUBS, *kc.LEAVES]
    monitors = ["Activity"] + [k for k in order if k not in primary and k != "Activity"]
    date_cell = fmt(PALE, INK, True, "yyyy-mm-dd", align="center", indent=0)
    change, acceleration = result["change"], result["acceleration"]
    chart_rows = {k: 5 + 15 * i for i, k in enumerate(primary)}
    end = len(scores) + 3
    bright = fmt("#244559", "#FFFFFF", True, underline=1, wrap=True)
    slate = fmt("#46677D", "#FFFFFF", True)

    def section(k):
        if k in ("Overall", kc.EX_AI):
            return "Composite"
        if k in group:
            return "Groups"
        if k in kc.SUBS:
            return "Subgroups   /   " + kc.PARENT[k]
        if k in kc.LEAVES:
            return "Inputs   /   " + kc.PARENT[k]
        return "Other series   /   outside the basket"

    # Locate each monthly reading in Prints by reference, including joint reports.
    ledger_rows = {}
    cursor = 5
    for k in order:
        if k in result["ledger"]:
            cursor += len(result["seeds"].get(k, []))
            refs = result["ledger"][k].reference
            ledger_rows[k] = dict(zip(refs, range(cursor, cursor + len(refs))))
            cursor += len(refs)
    score_cols = {k: col(i) for i, k in enumerate(primary + monitors, 1)}
    weight_cols = {k: col(i) for i, k in enumerate(primary[2:], 1)}
    ref_panel = {k: frame.reference.loc[scores.index].tolist() for k, frame in result["observed"].items()}

    def report_formula(tab, k, n):
        c = score_cols[k]
        if tab in ("Change", "Acceleration"):
            source = "Summary" if tab == "Change" else "Change"
            return f"={source}!{c}{n}-{source}!{c}{n-1}"
        if tab == "Summary":
            if k == "Overall":
                return f"=SUM(Impact!B{n}:G{n})"
            if k == kc.EX_AI:
                return f"=(SUM(E{n}:H{n})-I{n})/COUNT(E{n}:I{n})"
            if k == "Activity":
                return f"=AVERAGE(D{n}:H{n})"
            if k in group or k in kc.SUBS:
                kids = list(kc.TREE[k]) if k in group else kc.MEMBERS[k]
                a, b = kids[0], kids[-1]
                values = f"{score_cols[a]}{n}:{score_cols[b]}{n}"
                weights = f"Local!{weight_cols[a]}{n}:{weight_cols[b]}{n}"
                return f"=SUMPRODUCT({values},{weights})"
            ref = ref_panel[k][n - 5]
            return f"=Prints!P{ledger_rows[k][ref]}"
        if tab == "Weights":
            parent = kc.PARENT[k]
            path = "" if parent == "Overall" else f"*{weight_cols[parent]}{n}"
            return f"=Local!{weight_cols[k]}{n}{path}"
        if tab == "Impact":
            g = k
            while g not in group:
                g = kc.PARENT[g]
            sign = "-" if g == "Inflation" else ""
            return f"={sign}Summary!{c}{n}*Weights!{weight_cols[k]}{n}"

    for tab, df, caption, explain in [
        (
            "Summary",
            scores,
            "US economic conditions    /    Monthly scores",
            "Overall ex AI equally weights eligible groups after removing AI Infrastructure. Inflation enters both scores negatively. See Trend for 3-month averages and sign changes.",
        ),
        (
            "Change",
            change,
            "Monthly change    /    Score points",
            "Current score minus the previous monthly score. The last observation compares the cutoff with the previous month-end. Acceleration is for display only.",
        ),
        (
            "Acceleration",
            acceleration,
            "Acceleration    /    Change in the monthly move",
            "This month's score change minus last month's change. A rising score can have negative acceleration. Used only for charts and interpretation.",
        ),
        (
            "Local",
            result["local"],
            "Local weights    /    Share of immediate parent",
            "Inverse SD weights have a 50% indicator cap. A sole eligible input gets 100%. Summary multiplies each score by its local weight. See Tree for the prior SD.",
        ),
        (
            "Weights",
            result["effective"],
            "Effective weight    /    Share of Overall",
            "Multiply local shares along a branch. Each level totals 100% separately. Blanks denote no allocation.",
        ),
        (
            "Impact",
            result["impact"],
            "Signed contributions    /    Points in Overall",
            "Each level sums to Overall separately. Inflation and its descendants contribute with the opposite sign.",
        ),
        (
            "A only",
            first["scores"],
            "First-print comparison    /    No B history",
            "The same hierarchy after excluding revised observations before calculation. AI has no first-print version.",
        ),
        (
            "Equal",
            equal["scores"],
            "Equal weights within subgroups    /    A + B",
            "Only the bottom layer uses equal shares. Subgroup budgets and top-level weights follow the default rules.",
        ),
    ]:
        names = [k for k in primary + monitors if k in df]
        if tab in ("Local", "Weights", "Impact"):
            names = [k for k in names if k in primary]
        sh = setup(tab, caption + "     ·     " + lastdate, [16] + [21] * len(names), explain)
        sh.set_row(2, 24)
        sh.set_row(3, 49)
        sh.write_url(2, 0, "internal:Tree!A1", link, "Weight tree ↗")
        sh.write(3, 0, "As of", head)
        sh.freeze_panes(4, 3 if names[0] == "Overall" else 1)
        sh.repeat_rows(0, 3)
        sh.repeat_columns(0, 0)
        sh.set_column(1, len(names), 21)
        j = 1
        while j <= len(names):
            label = section(names[j - 1])
            last = j
            while last < len(names) and section(names[last]) == label:
                last += 1
            st = band if j <= 2 or label.startswith("Inputs") else slate
            if j == last:
                sh.write(2, j, label, st)
            else:
                sh.merge_range(2, j, 2, last, label, st)
            j = last + 1
        for j, k in enumerate(names, 1):
            if k in chart_rows and tab in ("Summary", "Change", "Acceleration"):
                sh.write_url(3, j, "internal:Charts!A" + str(chart_rows[k] + 1), bright, title(meta, k))
            else:
                sh.write(3, j, title(meta, k), head)
        for ix, (dt, values) in enumerate(df[names].iterrows(), 4):
            sh.write_datetime(ix, 0, dt.to_pydatetime(), date_cell)
            for j, value in enumerate(values, 1):
                rank = 3 if names[j - 1] in ("Overall", kc.EX_AI) else 2 if ix == end else ix % 2
                sty = style(rank, PCT if tab in ("Local", "Weights") else NUM)
                expr = report_formula(tab, names[j - 1], ix + 1) if valid(value) else None
                if expr:
                    sh.write_formula(ix, j, expr, sty, float(value))
                else:
                    write(sh, ix, j, value, sty)
        sh.autofilter(3, 0, end, len(names))
        sh.print_area(0, 0, end, min(7, len(names)))
        if tab == "Summary":
            sh.activate()
            sh.set_first_sheet()
            sh.set_selection(end, 2, end, 2)
            sh.freeze_panes(4, 2, max(4, end - 20), 2)

    sh = setup(
        "Charts",
        "Score and acceleration    /    Monthly history",
        [11] * 16,
        "Left shows the score. Right shows its monthly change as a line and acceleration as bars. Both use score points. The last month may be partial.",
    )
    sh.set_zoom(80)
    sh.freeze_panes(4, 0)
    sh.merge_range(
        "K1:P1",
        "A + B     /     "
        + lastdate
        + ("   ·   partial month" if not scores.index[-1].is_month_end else ""),
        titlebar,
    )
    sh.merge_range("K2:P2", "Click a group below, or use the column headings in Summary.", tip)
    for n, k in enumerate(["Overall", *group, "Tree"]):
        sh.merge_range(2, 2 * n, 2, 2 * n + 1, "", link)
        dest = "Tree!A1" if k == "Tree" else "Charts!A" + str(chart_rows[k] + 1)
        sh.write_url(2, 2 * n, "internal:" + dest, link, k)
    sh.set_row(2, 23)
    # Use sheet-local names so timestamped and renamed workbooks keep working.
    sh.set_row(3, 27)
    years = sorted(set(scores.index.year))
    first_year = min(max(2015, years[0]), years[-1])
    start = scores.index.searchsorted(pd.Timestamp(first_year, 1, 1))
    sh.merge_range("A4:B4", "Start year", head)
    selector = fmt("#FFF1BD", NAVY, True, size=12, align="center", border=1, border_color=TEAL)
    sh.write_number("C4", first_year, selector)
    sh.data_validation("C4", {
        "validate": "list", "source": [str(year) for year in years],
        "input_title": "Start year", "input_message": "Choose the first year shown on all charts.",
        "error_message": "Choose a year from the list.",
    })
    w.define_name("Charts!PlotFirst",
                  f'=MIN({len(scores)},1+COUNTIF(Summary!$A$5:$A${end+1},"<"&DATE(Charts!$C$4,1,1)))')

    def chart_range(name, tab, column):
        letter = "$" + col(column)
        last = letter + "$" + str(end + 1)
        w.define_name(f"Charts!{name}", f"=INDEX({tab}!{letter}$5:{last},Charts!PlotFirst):{tab}!{last}")
        return "Charts!" + name

    chart_dates = chart_range("PlotDates", "Summary", 0)
    cached_dates = (scores.index[start:] - pd.Timestamp("1899-12-30")).days.tolist()
    sh.merge_range("D4:H4", "", band)
    sh.write_formula("D4", '=TEXT(INDEX(Charts!PlotDates,1),"yyyy-mm")&"  –  "&TEXT(MAX(Charts!PlotDates),"yyyy-mm-dd")',
                     band, f"{scores.index[start]:%Y-%m}  –  {scores.index[-1]:%Y-%m-%d}")
    sh.merge_range("I4:P4", "Change C4 to update all charts. Scores and rolling windows stay fixed.", tip)
    chart_panels = {"Summary": scores, "Change": change, "Acceleration": acceleration,
                    "Trend": scores[["Overall", kc.EX_AI]].rolling(3).mean()}

    def chart_source(tab, key, column):
        return dict(categories=chart_dates, categories_data=cached_dates,
                    values=chart_range(f"Plot_{tab}_{column}", tab, column),
                    values_data=[float(v) if valid(v) else None for v in chart_panels[tab][key].iloc[start:]])

    sh.repeat_rows(0, 3)
    sh.set_paper(9)
    sh.set_landscape()
    sh.fit_to_pages(1, 0)
    sh.set_h_pagebreaks([chart_rows[k] for k in primary[1:]])
    for j, k in enumerate(primary, 1):
        row = chart_rows[k]
        sh.set_row(row, 26)
        path = [title(meta, k)]
        parent = kc.PARENT.get(k)
        while parent and parent != "Overall":
            path.insert(0, parent)
            parent = kc.PARENT.get(parent)
        sh.merge_range(row, 0, row, 7, "   /   ".join(path), band)
        for a, b, label, val in [
            (8, 9, "Score", latest[k]),
            (10, 12, "1m change", change[k].iloc[-1]),
            (13, 15, "Acceleration", acceleration[k].iloc[-1]),
        ]:
            card = label + "   " + (f"{val:+.4f}" if valid(val) else "—")
            sh.merge_range(row, a, row, b, card, head)
            if valid(val):
                src = "Summary" if label == "Score" else "Change" if label == "1m change" else "Acceleration"
                expr = f'="{label}   "&TEXT({src}!{score_cols[k]}{end+1},"+0.0000;-0.0000;0.0000")'
                sh.write_formula(row, a, expr, head, card)
        for offset in (0, 8):
            chart = w.add_chart({"type": "column" if offset else "line"})

            def add(ch, tab, name, bar=False):
                args = dict(name=name, **chart_source(tab, k, j))
                if bar:
                    args.update(
                        fill={"color": "#7BBFB6"},
                        border={"none": True},
                        gap=40,
                        invert_if_negative=True,
                        invert_if_negative_color="#E29476",
                    )
                else:
                    args["line"] = {"color": NAVY if offset else TEAL, "width": 1.8 if offset else 2.2}
                ch.add_series(args)

            if offset:
                add(chart, "Acceleration", "Acceleration", True)
                line = w.add_chart({"type": "line"})
                add(line, "Change", "1m change")
                chart.combine(line)
                chart.set_legend({"position": "top", "font": {"size": 10}})
            else:
                if k in ("Overall", kc.EX_AI):
                    add(chart, "Summary", k)
                    chart.add_series(dict(name="3-month mean", **chart_source("Trend", k, j + 2),
                                          line={"color": RUST, "width": 2.2}))
                    chart.set_legend({"position": "top", "font": {"size": 10}})
                else:
                    add(chart, "Summary", "Score")
                    chart.set_title({"name": "Score", "name_font": {"size": 11, "color": INK}})
                    chart.set_legend({"none": True})
            chart.set_y_axis(
                {
                    "major_gridlines": {"visible": True, "line": {"color": "#DFE9EB"}},
                    "num_format": "0.0#",
                    "num_font": {"color": GRAY, "size": 9},
                }
            )
            chart.set_x_axis(
                {
                    "text_axis": True,
                    "interval_unit": 12,
                    "major_tick_mark": "none",
                    "num_format": "yyyy",
                    "label_position": "low",
                    "num_font": {"size": 9, "color": GRAY},
                    "line": {"color": "#8CA3AF"},
                }
            )
            chart.set_chartarea({"border": {"none": True}})
            chart.set_size({"width": 640, "height": 316})
            sh.insert_chart(row + 1, offset, chart, {"x_offset": 4, "y_offset": 4})
    sh.print_area(0, 0, max(chart_rows.values()) + 14, 15)

    sh = setup(
        "Trend", "Overall and Overall ex AI    /    Stability",
        [16, 17, 18, 17, 18, 15, 15, 15, 15, 17],
        "Three-month means use consecutive scores and include the cutoff. Flip = 1 when adjacent scores have opposite signs. Blank comparisons are excluded. The trend is for display only.",
        ["As of", "Overall", "Overall ex AI", "Overall 3m", "Ex AI 3m", "Flip overall",
         "Flip ex AI", "Flip overall 3m", "Flip ex AI 3m", "AI active"],
    )
    series = scores[["Overall", kc.EX_AI]]
    smooth = chart_panels["Trend"]
    panel = pd.concat([series, smooth], axis=1)
    flips = (panel * panel.shift() < 0).astype(float).where(panel.notna() & panel.shift().notna())
    for ix, (dt, values) in enumerate(panel.iterrows(), 4):
        n = ix + 1
        sh.write_datetime(ix, 0, dt.to_pydatetime(), date_cell)
        for j, val in enumerate(values, 1):
            if valid(val):
                c = col(j if j <= 2 else j - 2)
                expr = f"=Summary!{c}{n}" if j <= 2 else f"=AVERAGE({c}{n-2}:{c}{n})"
                sh.write_formula(ix, j, expr, style(2 if j > 2 else ix % 2, NUM), float(val))
            flip = flips.iat[ix - 4, j - 1]
            if valid(flip):
                c = col(j)
                sh.write_formula(ix, j + 4, f"=IF({c}{n}*{c}{n-1}<0,1,0)", style(ix % 2,"0"), float(flip))
        sh.write(ix, 9, "Yes" if valid(scores.at[dt, "AI Infrastructure"]) else "No", style(ix % 2))
    sh.merge_range(2, 0, 2, 4, "Sign reversal rate   /   Filter rows to compare time periods", band)
    for j, v in enumerate(flips.mean(), 5):
        if valid(v):
            sh.write_formula(2, j, f'=IFERROR(SUBTOTAL(101,{col(j)}5:{col(j)}{end+1}),"")',
                             style(3, PCT), float(v))
    sh.autofilter(3, 0, end, 9)
    sh.set_selection(end, 1, end, 1)

    def input_formula(k, n):
        if not kc.needs_previous(k):
            return f"=F{n}"
        if kc.TRANSFORMS[k] == "Pct":
            return f"=F{n}/G{n}-1"
        return f"=F{n}-G{n}"

    sh = setup(
        "Prints",
        "Release ledger    /    A + B",
        [16, 48, 16, 18, 17, 13, 13, 13, 10, 14, 14, 13, 10, 13, 13, 13, 35, 16, 28],
        "Warm-up rows are revised reference values for estimating historical mean and SD only. No scores or dates are assigned to them. S shows the rule for H. Chg = difference. Pct = fractional growth. None = reported change.",
        [
            "ID",
            "Name",
            "Reference",
            "Release day",
            "Tier",
            "Value",
            "Previous",
            "Z input",
            "Prior n",
            "Mean",
            "Sample SD",
            "Raw z",
            "Sign",
            "Signed z",
            "Smooth",
            "Score",
            "Date source or inputs",
            "Warm-up n",
            "Input rule",
        ],
        nf=2,
    )
    first_row = {}
    last_row = {}
    rr = 4
    for k in [k for k in order if k in result["ledger"]]:
        frame = result["ledger"][k]
        meta_k = meta["series"][k]
        seed = result["seeds"].get(k, [])
        warm = kc.warm_inputs(k, seed)
        for index, (ref, value) in enumerate(seed):
            sh.write(rr, 0, k, style(1))
            sh.write(rr, 1, meta_k["name"], style(1))
            sh.write(rr, 2, ref, style(4))
            sh.write(rr, 4, "Warm-up", style(4))
            sh.write(rr, 5, value, style(4, RAW))
            sh.write(rr, 16, "Revised history only", style(4))
            sh.write(rr, 18, kc.TRANSFORMS[k], style(4))
            if index:
                sh.write_formula(rr, 6, f"=F{rr}", style(4, RAW), seed[index - 1][1])
            if ref in warm:
                sh.write_formula(rr, 7, input_formula(k, rr + 1), style(4, NUM), float(warm[ref]))
            rr += 1
        first_row[k] = rr + 1
        for i, t in enumerate(frame.itertuples()):
            n = rr + 1
            sh.write(rr, 0, k, style(1))
            sh.write(rr, 1, meta_k["name"], style(1))
            for j, v in enumerate([t.reference, t.published, t.tier, t.value], 2):
                sh.write(rr, j, v, style(4 if t.tier == "B" else 0, RAW if j == 5 else None))
            sign = -1 if k in kc.NEGATIVE else 1
            sh.write(rr, 12, sign, style(1, "0"))
            note = t.source if t.tier == "B" and t.parent == k else t.parent
            if t.gap:
                note = "Gap in reference periods"
            if k == "UNRATE" and t.reference.startswith("2025-11"):
                note = "Sep to Nov 2025, no Oct survey"
            sh.write(rr, 16, note, style(1))
            sh.write(rr, 18, kc.TRANSFORMS[k], style(1))
            sh.write(rr, 17, t.warm_n, style(4 if t.warm_n else 1, "0"))
            if i:
                sh.write_formula(rr, 6, f"=F{n-1}", style(0, RAW), frame.value.iloc[i - 1])
            if valid(t.signal):
                sh.write_formula(rr, 7, input_formula(k, n), style(0, NUM), t.signal)
            # Each range includes the last n valid transformed observations.
            rg = f"H{n-t.history_rows}:H{n-1}"
            if t.n:
                sh.write_formula(rr, 8, "=COUNT(" + rg + ")", style(1, "0"), t.n)
            else:
                sh.write(rr, 8, 0, style(1, "0"))
            if valid(t.sd):
                sh.write_formula(rr, 9, "=AVERAGE(" + rg + ")", style(0, NUM), t.mean)
                sh.write_formula(rr, 10, "=STDEV(" + rg + ")", style(0, NUM), t.sd)
            if valid(t.z):
                slots = (
                    4 * result["smooth"]
                    if meta_k["freq"] == "Weekly"
                    else 1 if meta_k["freq"] == "Quarterly" else result["smooth"]
                )
                a = max(first_row[k], n - slots + 1)
                for j, formula, v in [
                    (11, f"=(H{n}-J{n})/K{n}", t.z),
                    (13, f"=L{n}*M{n}", t.signed),
                    (14, f"=AVERAGE(N{a}:N{n})", t.smooth),
                    (15, f'=MEDIAN(-{result["cap"]},O{n},{result["cap"]})', t.score),
                ]:
                    sh.write_formula(rr, j, formula, style(2 if j == 15 else 0, NUM), v)
            rr += 1
        last_row[k] = rr
    sh.autofilter(3, 0, rr - 1, 18)
    sh = setup(
        "Tree",
        "Attribution    /    overall to individual",
        [45, 14, 12, 12, 13, 13, 14, 13, 13, 17, 16, 21, 18, 18],
        "Click an indicator for its input and z-score. Local weight refers to its parent. Only the Inflation branch has a reversed impact. Use the outline at left to collapse rows.",
        [
            "Measure",
            "Score",
            "1m Δ",
            "Acceleration",
            "Local weight",
            "Effective weight",
            "Impact on overall",
            "A only",
            "Equal",
            "Date used",
            "Tier",
            "Weight rule",
            "To parent",
            "Prior Δ SD",
        ],
    )
    sh.outline_settings(True, False, True, False)
    sh.set_landscape()
    sh.set_paper(8)
    idx = {key: i + 5 for i, key in enumerate(treeorder)}
    for k, n in idx.items():
        level = 0 if k == "Overall" else 1 if k in group else 2 if k in kc.SUBS else 3
        b = 3 - level
        row = n - 1
        sh.set_row(row, 27 if level < 2 else 21, None, {"level": level})
        parent = kc.PARENT.get(k)
        if k in last_row:
            sh.write_url(
                row,
                0,
                "internal:Prints!A" + str(last_row[k]),
                fmt("#FFFFFF", TEAL, indent=3, underline=1),
                title(meta, k),
            )
            event = result["observed"][k].iloc[-1]
            write(sh, row, 9, event.published, style(0))
            write(sh, row, 10, event.tier, style(4 if event.tier == "B" else 0))
            write(sh, row, 13, result["risk"][k].iloc[-1], style(0, RAW))
        else:
            sh.write_url(row, 0, "internal:Charts!A" + str(chart_rows[k] + 1), style(b), "   " * level + k)

        def formula(c, f, v, form=NUM):
            if valid(v):
                sh.write_formula(row, c, "=" + f, style(b, form), float(v))
            else:
                sh.write_blank(row, c, None, style(b, form))

        if level == 3:
            expr = f"Prints!P{last_row[k]}" if k in last_row else ""
        else:
            children = group if level == 0 else kc.TREE[k] if level == 1 else kc.MEMBERS[k]
            expr = "SUM(" + ",".join("M" + str(idx[ch]) for ch in children) + ")"
        formula(1, expr, latest[k])
        for j, v in [
            (2, change[k].iloc[-1]),
            (3, acceleration[k].iloc[-1]),
            (7, first["scores"][k].iloc[-1]),
            (8, equal["scores"][k].iloc[-1]),
        ]:
            src = {2: "Change", 3: "Acceleration", 7: "'A only'", 8: "Equal"}[j]
            formula(j, f"{src}!{score_cols[k]}{end+1}", v)
        rule = (
            "Equal by group"
            if not level
            else "Budget" if level == 1 else result["rules"].iloc[-1].get(k) if level == 2 else ""
        )
        write(sh, row, 11, rule, style(b))
        if not level:
            sh.write(row, 5, 1, style(b, PCT))
            formula(6, "B5", latest[k])
        else:
            loc = result["local"][k].iloc[-1]
            formula(4, f"Local!{weight_cols[k]}{end+1}", loc, PCT)
            formula(5, f"E{n}*F{idx[parent]}", result["effective"][k].iloc[-1], PCT)
            invert = k == "Inflation" or parent == "Inflation" or kc.PARENT.get(parent) == "Inflation"
            formula(6, ("-" if invert else "") + f"B{n}*F{n}", result["impact"][k].iloc[-1])
            formula(
                12,
                ("-" if k == "Inflation" else "") + f"B{n}*E{n}",
                latest[k] * loc * (-1 if k == "Inflation" else 1),
            )
    sh.print_area(0, 0, len(treeorder) + 3, 13)
    sh.repeat_rows(0, 3)
    # One line per reviewed ID, including the external reference and the US additions.
    stage = meta.get("stage_selection", {})
    external = meta.get("external_review", {})
    roles = {}
    for k in meta["series"]:
        if k in kc.LEAVES:
            roles[k] = "Selected"
        elif k in kc.CANDIDATES:
            roles[k] = "Optional"
        else:
            roles[k] = "Monitor" if k in result["ledger"] else "Reference"
    sh = setup(
        "Selection",
        f"Indicator review    /    {len(kc.LEAVES)} selected out of {len(kc.CANDIDATES)} candidates",
        [34, 16, 19, 18, 21, 22, 49, 17, 24, 22],
        f"{meta['review_count']} Bloomberg definitions from the review. Stage 1 shows the original Include vote. "
        "Use Role to filter current defaults, options, dated comparisons and raw references. See Coverage for dates.",
        ["Indicator", "Role", "Source", "Stage 1 include", "Group", "Subgroup", "Selection rationale",
         "Raw rows", "Bloomberg ticker or legs", "ID"], nf=2,
    )
    sh.set_row(1, 41)
    sh.set_tab_color(TEAL)
    sh.repeat_rows(0, 3)
    keys = sorted(roles, key=lambda k: ["Selected", "Optional", "Monitor", "Reference"].index(roles[k]))
    for i, k in enumerate(keys, 4):
        m = meta["series"][k]
        sub = kc.PARENT.get(k)
        source = {"Existing": "Original 75", "New": "Review addition"}.get(
            m.get("origin"), "Derived" if m["cat"] == "Derived" else "US addition"
        )
        values = [m["name"], roles[k], source, stage.get(k, "—"), kc.PARENT.get(sub), sub,
                  selection_reason(k, meta, result), meta["counts"].get(k), m["symbol"], k]
        sh.set_row(i, 46)
        for j, value in enumerate(values):
            fill = (2 if roles[k] == "Selected" else 4) if j == 1 else i % 2
            write(sh, i, j, value, style(fill, wrap=True))
    for i, (k, name) in enumerate(external.items(), len(keys) + 4):
        sh.set_row(i, 46)
        sh.write_row(i, 0, [name, "Excluded", "External", "—", None, None,
                     "External reference excluded from Bloomberg requests.", None, None, k], style(4, wrap=True))
    sh.autofilter(3, 0, len(keys) + len(external) + 3, 9)

    sh = setup(
        "Coverage",
        "Coverage    /    selected, optional and reference",
        [40, 23, 22, 21, 18, 16, 14, 16, 16, 16, 18, 16, 17, 19, 15, 15, 15, 15, 15, 15, 15, 22],
        "Click an indicator to inspect Prints. Columns O to V show how many prior inputs enter the mean and sample SD at the cutoff. The current input is excluded. Only data centers can use a shorter window.",
        [
            "Series",
            "ID",
            "Group",
            "Subgroup",
            "Role",
            "Frequency",
            "Raw count",
            "First date used",
            "Last date used",
            "Latest tier",
            "First score",
            "Latest score",
            "B in z window",
            "Ticker",
            "Target inputs",
            "Minimum inputs",
            "Prior inputs in window",
            "Inputs used for mean & SD",
            "Of which extra revised",
            "Prior mean",
            "Prior sample SD",
            "Status at cutoff",
            "Indicator Index Used",
            "Release date source",
            "Initial value",
            "First own release with initial value",
            "First derived value",
            "B parent indicator",
            "First B date",
            "Last B date",
            "Input rule",
        ],
    )
    sh.set_row(3, 56)
    sh.set_column(13, 13, 42)
    sh.set_column(22, 22, 44)
    sh.set_column(23, 30, 26)
    allkeys = [k for k in order if k in meta["series"]] + [k for k in meta["series"] if k not in order]
    for i, k in enumerate(allkeys, 4):
        m = meta["series"][k]
        par = kc.PARENT.get(k)
        f = result["ledger"].get(k)
        dates = scores[k].dropna() if k in scores else None
        role = roles[k]
        sh.set_row(i, 30)
        if f is not None:
            sh.write_url(
                i,
                0,
                "internal:Prints!A" + str(last_row[k]),
                fmt(LIGHT, TEAL, wrap=True, underline=1),
                m["name"],
            )
        else:
            sh.write(i, 0, m["name"], style(i % 2, wrap=True))
        values = [
            k,
            kc.PARENT.get(par),
            par,
            role,
            m["freq"],
            meta["counts"].get(k),
            f.published.iloc[0] if f is not None else None,
            f.published.iloc[-1] if f is not None else None,
            f.tier.iloc[-1] if f is not None else None,
            str(dates.index[0].date()) if dates is not None and len(dates) else None,
            latest.get(k),
            ("Yes" if f.cal_b.iloc[-1] else "No") if f is not None else None,
            m["symbol"],
        ]
        if f is not None:
            target, minimum = kc.history_requirements(k, m["freq"], result["lookback"])
            t = result["observed"][k].iloc[-1]
            ready = valid(t["mean"]) and valid(t.sd)
            if not valid(t.published):
                status = "No current release"
            elif t.gap:
                status = "Missing prior period"
            elif not valid(t.signal):
                status = "Need two releases"
            elif t.n < minimum:
                status = f"Need {minimum-int(t.n)} more"
            elif not valid(t.z):
                status = "Zero SD"
            else:
                status = "Provisional" if t.n < target else "Full window"
            values.extend(
                [
                    target,
                    minimum,
                    t.n,
                    t.n if ready else None,
                    t.warm_n if ready else None,
                    t["mean"],
                    t.sd,
                    status,
                ]
            )
        if f is not None:
            info = facts[k]
            sh.set_row(i, max(45, 19 * len(info["indices"]) + 14))
            values.extend(
                [
                    "\n".join(info["indices"]) or "Unverified",
                    info["date"],
                    info["initial"],
                    info["first"],
                    info["derived"],
                    info["parent"],
                    info["first_b"],
                    info["last_b"],
                    kc.TRANSFORMS[k],
                ]
            )
        for j, v in enumerate(values, 1):
            write(sh, i, j, v, style(i % 2, NUM if j in (11, 19, 20) else None, wrap=True))
    sh.autofilter(3, 0, len(allkeys) + 3, 30)
    sh = setup(
        "Method",
        "Construction notes",
        [28, 40, 40, 40],
        f"History uses {result['lookback']} monthly or {4 * result['lookback']} weekly inputs. Weight SD uses {result['lookback']} prior months. Indicator weight cap {kc.INDICATOR_WEIGHT_CAP:.0%}. Smooth {result['smooth']} mo. Score cap ±{result['cap']}.",
    )
    for i, (rule, note) in enumerate(guide(), 3):
        sh.set_row(i, 56)
        sh.write(i, 0, rule, style(2, wrap=True))
        sh.merge_range(i, 1, i, 3, note, style(i % 2, wrap=True))
    w.close()


HTML = r"""<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>US economic conditions</title><style>
:root{--ink:#132f43;--mut:#526c7d;--sea:#007565;--rule:#d9e3e6;--up:#007565;--down:#b4472c;--tint:#e6f5f1}
*{box-sizing:border-box}body{margin:0;background:#f3f6f7;color:var(--ink);font:14px/1.45 'Segoe UI',Arial,sans-serif;font-variant-numeric:tabular-nums}
main,.inside{max-width:1550px;margin:auto;padding:0 clamp(15px,3vw,55px)}header{background:#102e42;color:white}.row,nav,.toolbar,.crumbs{display:flex;align-items:center;gap:12px;flex-wrap:wrap}.between{justify-content:space-between}
header .row{padding:22px 0 16px}h1,h2,h3,p{margin:0}h1{font-size:29px;font-weight:600;letter-spacing:-.6px}h2{font-size:19px;letter-spacing:-.25px}h3{font-size:15px}
small,.tag{font-size:11px;letter-spacing:1px;text-transform:uppercase;color:var(--mut);font-weight:600}header small{color:#7ee2d3}header .tag{color:#dfeff5;border:1px solid #426273;padding:8px 14px;border-radius:6px}
button,input,select{color:inherit;font:inherit;cursor:pointer}select,input,button{background:white;border:1px solid #c4d5dc;border-radius:6px;padding:7px 11px}button:hover{border-color:var(--sea);color:var(--sea)}button.link,nav button,.crumbs button{border:0;padding:0;color:var(--sea);font-weight:600;background:transparent;text-align:left}
button.link:hover,.crumbs button:hover{text-decoration:underline}nav{gap:25px}nav button{padding:10px 1px 12px;border-bottom:3px solid transparent;border-radius:0;color:#b5cfdd}nav button:hover,nav .active{color:white;border-color:#56d7be}
.toolbar{padding:15px 0;align-items:end}.toolbar label{display:grid;gap:4px}.toolbar input[type=number]{width:88px}.grow{flex:1}input[type=checkbox]{accent-color:var(--sea)}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.card,.box{border:1px solid var(--rule);background:white;border-radius:10px;min-width:0}.card{display:grid;text-align:left;border-top:3px solid var(--c);padding:14px 18px;gap:3px}
.card strong{font-size:30px;font-weight:600;letter-spacing:-1px;color:var(--c)}.card span,p,.muted{color:var(--mut);font-size:13px}.box{margin-top:14px;padding:19px 20px}.note{padding:12px 16px;background:#e5f3f0;color:#20584f;border-left:3px solid #168e7d;margin-top:14px}
.grid{display:grid;grid-template-columns:minmax(0,1.55fr) minmax(340px,1fr);gap:14px}.scroll{overflow:auto;max-height:530px;margin-top:13px}table{border-collapse:separate;border-spacing:0;width:100%;font-size:13px}
td,th{padding:10px 12px;text-align:right;white-space:nowrap;border-bottom:1px solid #e6ecee}th{text-align:right;position:sticky;top:0;background:#eaf0f3;font-weight:600;z-index:1;font-size:12px}
td:first-child,th:first-child{text-align:left}td.wrap{white-space:normal;min-width:290px;text-align:left}tr:hover td{background:#f4faf9}.up{color:var(--up)}.down{color:var(--down)}
.crumbs{margin:16px 0 4px;color:var(--mut)}.plot{height:345px}.half{height:282px}#choose{max-width:100%}.selected{background:var(--tint)}
.tile{flex:1;min-width:110px;background:#f4f8f9;padding:12px}.tile b{display:block;font-size:19px;margin-top:4px}
#flash{font-size:12px;color:#6f5227;background:#ffeed5;padding:5px 10px;border-radius:4px}details{margin-bottom:18px}summary{cursor:pointer;font-weight:600}.docs{display:grid;grid-template-columns:175px 1fr;gap:14px;margin-top:17px}.docs p{font-size:14px}
footer{padding:20px 0 40px;color:var(--mut);font-size:12px}
@media(max-width:1010px){.grid{grid-template-columns:1fr;gap:0}.cards{grid-template-columns:1fr 1fr}.docs{grid-template-columns:1fr}nav{gap:15px}.box{padding:14px}.card strong{font-size:24px}}
.drill{display:grid;grid-template-columns:1fr 1fr 1.65fr auto;gap:14px;align-items:end;margin-top:0;padding:12px 16px}
.drill label{min-width:0;display:grid;gap:4px}.drill select{width:100%;font-weight:600;min-width:0}.drill button{background:var(--tint);color:var(--sea);border-color:transparent}
.path{margin:12px 0;gap:6px}.path .crumbs{margin:0;font-size:15px}.scorepair{grid-template-columns:repeat(2,minmax(0,1fr))}.scorepair .box{padding:14px 17px 4px}.scorepair .between{min-height:36px}
.key{font-size:12px;gap:4px}.key b{color:#214e71;margin-right:7px}.key i,.key em{color:#50a89b;font-size:18px;font-style:normal}.key em{color:#e18562}#compare{max-width:205px;font-size:13px}
@media(max-width:1010px){.scorepair{grid-template-columns:1fr}.drill{grid-template-columns:1fr 1fr}}
@media(max-width:600px){.drill{grid-template-columns:1fr}.card{padding:10px 12px}.card strong{font-size:22px}.toolbar{gap:8px}.toolbar label{min-width:0}nav{gap:7px}nav button{font-size:12px}}
.basketGuide p{margin-top:6px}.basket .scroll{max-height:650px}
.basket table{table-layout:fixed;min-width:1180px}
.basket td,.basket th{padding:10px 6px;white-space:normal;vertical-align:middle;font-size:12px}
.basket :is(th,td):nth-child(-n+7){text-align:left;overflow-wrap:anywhere}
.basket button.link{font-size:13px;overflow-wrap:anywhere}
.basket :is(th,td):first-child{width:4%;text-align:center}
.basket :is(th,td):nth-child(2){width:8%}
.basket :is(th,td):nth-child(3){width:15%}
.basket :is(th,td):nth-child(4){width:18%}
.basket :is(th,td):nth-child(5){width:11%}
.basket :is(th,td):nth-child(6){width:10%}
.basket :is(th,td):nth-child(7){width:10%}
.basket :is(th,td):nth-child(8){width:7%}
.basket td p{font-size:11px;margin-top:3px;color:#546b78}
.basket .sourceLine+.sourceLine{margin-top:4px}
.basket td:nth-child(7){font-weight:600}.basket td p{font-weight:400}
.basisCards{display:grid;grid-template-columns:repeat(auto-fit,minmax(235px,1fr));gap:10px;margin:12px 0}
.basisCards article{padding:12px 14px;background:#f0f5f7;border-radius:6px}
.basisCards strong,.proxyBadge{background:#d8eee8;color:#006858;padding:3px 7px;border-radius:4px;margin-right:5px;font-size:12px}
.proxyBadge{margin-top:5px;font-size:11px;border:none;cursor:pointer}
.basketGuide details{margin:12px 0;padding:10px 12px;background:#f4f8fa;border-radius:5px}
.basketGuide details summary{color:var(--sea)}
.basketGuide :is(td,th){white-space:normal;text-align:left}
.basketGuide table{min-width:860px}
.basketGuide :is(td,th):nth-child(1){width:22%}
.basketGuide :is(td,th):nth-child(4){width:23%}
.basketGuide :is(td,th):nth-child(5){width:38%}
</style></head><body><header><div class=inside><div class="row between"><div><small>US research &nbsp; / &nbsp; Release tracker</small><h1>Economic conditions</h1></div><span class=tag id=source></span></div>
<nav id=nav></nav></div></header>
<main><div class=toolbar>
<label><small>Release basis</small><select id=tier><option value=both>A + B · revised warm-up</option><option value=dated>A + B · dated only</option><option value=a>A only · first prints</option></select></label>
<label><small>Indicator weights</small><select id=method><option value=vol>Inverse SD · 50% cap</option><option value=equal>Equal comparison</option></select></label>
<label><small>History · mo</small><input title="History sets both the z-score and weight windows. Volatility always uses monthly score changes." type=number id=window min=12 max=120></label>
<label><small>Smooth · mo</small><input type=number id=smooth min=1 max=12></label>
<label><small>Cap · ± z</small><input type=number id=cap min=1 max=100></label>
<label><small>Chart start</small><input id=from type=date title="Display only. Change History to adjust the rolling window."></label>
<label><small>As of</small><select id=asof title="Move the cutoff for releases and weights. History sets the window length."></select></label><span class=grow></span>
<button onclick="downloadCSV()">Save CSV</button><button onclick="location.reload()">Reset</button>
</div><p id=windowNote style="margin-bottom:12px" aria-live="polite"></p><div id=content></div><details class=box><summary>How to read the scores &nbsp; / &nbsp; data limits</summary><div id=docs class=docs></div></details>
<footer>Internal research &nbsp; · &nbsp; Bloomberg Desktop &nbsp; · &nbsp; The latest month may be incomplete. Dashboard edits stay in this browser session.</footer></main>
<script>__PLOT__</script><script>
const P=__PAYLOAD__, $=id=>document.getElementById(id),put=(id,html)=>$(id).innerHTML=html;
const names=P.meta, dates=P.dates, groups=Object.keys(P.tree), subs=groups.flatMap(g=>Object.keys(P.tree[g])), parents={},defaults={},pool={},budget={};
const exAI='Overall ex AI',nonAI=groups.filter(g=>g!=='AI Infrastructure');
let viewMonths=1;
let active={},page='Overview',focus='Overall',compare=exAI,moves={},accel={},series={},weights={},effective={},impact={},risk={},rules={},ledger={},datesIdx={},coverage=[],bShare=[],hist,smoothing,limit,first,asof,chartStart;
const teal='#007768',navy='#214e71',orange='#bc572f',violet='#7655ae';
for(const g of groups){parents[g]='Overall';for(const [s,[b,on,off]] of Object.entries(P.tree[g])){
 parents[s]=g;budget[s]=b;defaults[s]=on.split(' ');pool[s]=(on+' '+off).trim().split(' ');
 for(const k of pool[s])parents[k]=s;active[s]=[...defaults[s]]
}}
const finite=Number.isFinite, num=(x,n=3)=>finite(x)?x.toFixed(n):'—',fmt=(x,n=3)=>finite(x)?(x>0?'+':'')+x.toFixed(n):'—',pct=x=>finite(x)?num(x*100,2)+'%':'—',
esc=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;'),label=k=>names[k]?.name||k,
mean=a=>a.length?a.reduce((u,v)=>u+v,0)/a.length:null,sub=(a,b)=>finite(a)&&finite(b)?a-b:null,cls=x=>finite(x)?(x>=0?'up':'down'):'',
latest=k=>series[k]?.[asof],dateNum=s=>Date.parse(s)/86400000,
opt=(v,l,sel)=>'<option value="'+esc(v)+'" '+(sel===v?'selected':'')+'>'+esc(l)+'</option>',
button=(k,txt=label(k))=>'<button class=link onclick="jump(\''+k+'\')">'+esc(txt)+'</button>',
table=(heads,rows)=>'<div class=scroll><table><thead><tr>'+heads.map(x=>'<th>'+x+'</th>').join('')+'</tr></thead><tbody>'+rows.join('')+'</tbody></table></div>',
cell=(x,n=3)=>'<td class="'+cls(x)+'">'+fmt(x,n)+'</td>',cards=values=>'<div class=cards>'+values.map(([k,v,color,note,link])=>'<button class=card style="--c:'+color+'" onclick="jump(\''+link+'\')"><small>'+esc(k)+'</small><strong>'+v+'</strong><span>'+note+'</span></button>').join('')+'</div>',
metrics=vals=>'<div class=row style="margin-top:14px">'+vals.map(([k,v])=>'<div class=tile><small>'+k+'</small><b>'+v+'</b></div>').join('')+'</div>',
entry=(k,i=asof)=>ledger[k]?.[datesIdx[k]?.[i]], plotConfig={displaylogo:false,responsive:true,displayModeBar:'hover'};
function stats(array,minimum){
 let vals=array.filter(finite);if(vals.length<minimum)return [null,null];let m=mean(vals);
 return [m,Math.sqrt(vals.reduce((a,b)=>a+(b-m)**2,0)/(vals.length-1))]
}
function sampleRule(key){
 const weekly=names[key].freq==='Weekly',quarter=names[key].freq==='Quarterly';
 const window=weekly?hist*4:quarter?Math.max(4,Math.floor(hist/3)):hist;
 return {weekly,quarter,window,minimum:key==='DC'?Math.min(24,window):window}
}
function isGap(key,previous,ref,weekly,quarter){
 if(!previous)return false;
 if(key==='UNRATE'&&previous.startsWith('2025-09')&&ref.startsWith('2025-11'))return false;
 if(weekly)return dateNum(ref)-dateNum(previous)!==7;
 const month=d=>12*Number(d.slice(0,4))+Number(d.slice(5,7))-1;
 const size=quarter?3:1;
 return Math.floor(month(ref)/size)-Math.floor(month(previous)/size)!==1
}
const riskCounts={};
function weightNote(){
 if($('method').value==='equal')return 'Equal weights across selected indicators with valid scores in each eligible subgroup.';
 return 'Inverse SD uses valid monthly score changes in the prior '+hist+' months. Each weight is capped at '+pct(P.weightCap)+' and any excess is redistributed proportionally. One eligible indicator receives 100%. A missing or zero SD cannot be used to compare indicators.'
}
function calculateLeaf(key,rows){
 const {weekly,quarter,window,minimum}=sampleRule(key),span=weekly?smoothing*4:quarter?1:smoothing;
 const seed=$('tier').value==='both'?(P.seeds[key]||[]):[];
 const rule=P.transforms[key],paired=rule!=='None';
 let changes=seed.slice(),signed=[],log=[],last=null;
 const refs=seed.length?P.seedDates[key].slice():[];
 for(const [day,ref,x,tier,parent] of rows){
 if(first&&tier==='B')continue;
 const gap=paired&&isGap(key,log.at(-1)?.ref,ref,weekly,quarter);
 const d=gap?null:!paired?x:rule==='Pct'?(last>0?x/last-1:null):sub(x,last);
 const sample=changes.slice(-window),[mu,sd]=finite(d)?stats(sample,minimum):[null,null],z=finite(d)&&sd>1e-10?(d-mu)/sd:null;
 const warmN=Math.min(seed.length,Math.max(0,window-(changes.length-seed.length)));
 signed.push(finite(z)?z*(P.negative.includes(key)?-1:1):null);
 const sm=finite(z)?mean(signed.slice(-span).filter(finite)):null;
 let score=finite(sm)?Math.min(limit,Math.max(-limit,sm)):null;
 const n=sample.length,range=n?refs.at(-n)+' – '+refs.at(-1):'—';
 log.push({day,ref,x,tier,parent,last,gap,d,mu,sd,z,sm,score,n,range,warmN,b:tier==='B'||log.slice(Math.max(0,log.length-span+1-Number(paired))).some(a=>a.tier==='B')});if(finite(d)){changes.push(d);refs.push(ref)}last=x
 }
 ledger[key]=log;let j=-1,age=weekly?28:quarter?125:92;
 datesIdx[key]=dates.map(t=>{while(j+1<log.length&&log[j+1].day<=t)j++;return j>=0&&dateNum(t)-dateNum(log[j].day)<=age?j:-1});
 let vals=datesIdx[key].map(i=>log[i]?.score??null);series[key]=vals;
 let moves=vals.map((v,i)=>sub(v,vals[i-1]));
 riskCounts[key]=[];
 risk[key]=vals.map((_,i)=>{
  const sample=moves.slice(Math.max(0,i-hist),i).filter(finite);
  riskCounts[key][i]=sample.length;
  return stats(sample,2)[1]
 });
}
function allocate(keys,i){
 const equal=$('method').value==='equal';
 if(keys.length===1)return {[keys[0]]:1};
 const raw={};
 for(const k of keys){
  if(equal)raw[k]=1;
  else if(finite(risk[k][i])&&risk[k][i]>1e-10)raw[k]=1/risk[k][i]
 }
 const valid=Object.keys(raw);
 if(!valid.length)return {};
 const total=valid.reduce((v,k)=>v+raw[k],0);
 const w=Object.fromEntries(valid.map(k=>[k,raw[k]/total]));
 const largest=valid.reduce((a,b)=>raw[b]>raw[a]?b:a);
 if(valid.length>1&&w[largest]>=P.weightCap){
  const others=valid.filter(k=>k!==largest).reduce((v,k)=>v+raw[k],0);
  for(const k of valid)w[k]=k===largest?P.weightCap:(1-P.weightCap)*(raw[k]/others)
 }
 return w
}
function compute(){
 hist=+$('window').value;smoothing=+$('smooth').value;limit=+$('cap').value;first=$('tier').value==='a';
 series={};weights={};risk={};effective={};impact={};rules={};
 for(let [k,v] of Object.entries(P.events))calculateLeaf(k,v);
 let blank=()=>Array(dates.length).fill(null);
 for(let k of [...groups,...subs,'Overall',exAI,'Activity']){series[k]=blank();rules[k]=blank()}
 for(let k in parents){weights[k]=blank();effective[k]=blank();impact[k]=blank()}
 for(let i=0;i<dates.length;i++){
 let at=k=>series[k]?.[i], ok=k=>finite(at(k)),within={};
 for(let s of subs){
 const w=allocate(active[s].filter(ok),i),keys=Object.keys(w);
 if(!keys.length)continue;
 rules[s][i]=$('method').value==='equal'?'Equal':'Inverse SD';
 within[s]=keys;
 series[s][i]=keys.reduce((v,k)=>{weights[k][i]=w[k];return v+at(k)*w[k]},0)
 }
 for(let g of groups){
 const branches=Object.keys(P.tree[g]),ss=branches.filter(ok);
 const n=ss.reduce((u,s)=>u+within[s].length,0);
 const selected=branches.reduce((u,s)=>u+active[s].length,0);
 if(!ss.length||n<Math.min(2,selected))continue;
 const [a,b]=ss;
 let x=1;
 if(b){
  const peak=s=>Math.max(...within[s].map(k=>weights[k][i]));
  const lower=1-P.weightCap/peak(b),upper=P.weightCap/peak(a);
  x=Math.max(lower,Math.min(upper,budget[a]/(budget[a]+budget[b])));
 }
 weights[a][i]=x;if(b)weights[b][i]=1-x;
 series[g][i]=ss.reduce((v,k)=>v+at(k)*weights[k][i],0)
 }
 let avail=groups.filter(ok),growth=avail.filter(k=>k!=='Inflation');coverage[i]=avail.length;bShare[i]=null;
 if(growth.length>=3)series.Activity[i]=mean(growth.map(at));
 if(growth.length>=3&&ok('Inflation')){
 let total=0;bShare[i]=0;
 for(let g of avail){
 let sign=g==='Inflation'?-1:1;
 weights[g][i]=effective[g][i]=1/avail.length;
 impact[g][i]=at(g)*sign/avail.length;total+=impact[g][i];
 for(let s in P.tree[g]){
 if(!finite(weights[s][i]))continue;
 effective[s][i]=effective[g][i]*weights[s][i];impact[s][i]=at(s)*sign*effective[s][i];
 for(let k of active[s]){
 if(!finite(weights[k][i]))continue;
 effective[k][i]=effective[s][i]*weights[k][i];impact[k][i]=at(k)*sign*effective[k][i];
 if(entry(k,i)?.b)bShare[i]+=effective[k][i]
 }
 }
 }
 series.Overall[i]=total;
 const other=nonAI.filter(ok);
 if(other.length>=4)series[exAI][i]=mean(other.map(g=>g==='Inflation'?-at(g):at(g)))
 }
 }
 // Chart series only. Weights and final scores are already fixed here.
 moves={};accel={};
 for(const [key,v] of Object.entries(series)){
   moves[key]=v.map((x,i)=>i>P.begin?sub(x,v[i-1]):null);
   accel[key]=moves[key].map((x,i)=>sub(x,moves[key][i-1]))
 }
}
function timeAxis(){
 const pad=(str,n)=>new Date(Date.parse(str)+n*86400000).toISOString().slice(0,10);
 return {type:'date',showgrid:false,range:[pad(chartStart,-15),pad(dates[asof],15)]}
}
function plot(id,lines,colors=[teal,navy,orange,violet,'#ba8c26','#6386ae'],height=340){
 let traces=lines.filter(a=>a[1]).map(([name,y,x=dates],j)=>{
 let first=x.findIndex(d=>d>=chartStart),last=x.findLastIndex(d=>d<=dates[asof])+1;
 if(x===dates&&first>=0)first=Math.max(first,P.begin);
 if(first<0)first=x.length;
 return {x:x.slice(first,last),y:y.slice(first,last),name,type:'scatter',mode:'lines',line:{width:j?1.65:2.4,color:colors[j%colors.length]},connectgaps:false,hovertemplate:'%{y:.4f}<extra>'+esc(name)+'</extra>'}
 });
 Plotly.newPlot(id,traces,{height,margin:{l:46,r:14,t:14,b:46},showlegend:traces.length>1,legend:{orientation:'h',y:-.17},hovermode:'x unified',font:{family:'Segoe UI, Arial',size:11,color:'#486174'},xaxis:timeAxis(),yaxis:{gridcolor:'#e4ecef',zerolinecolor:'#a1b5c0',automargin:true}},plotConfig)
}
function lineKeys(keys){return keys.map(k=>[label(k),series[k]])}
function jump(k){
 focus=k; page='Overview';compare=k==='Overall'?exAI:k===exAI?'Overall':'';render();window.scrollTo(0,0)
}
const allKeys=['Overall',exAI,...groups,...subs,'Activity',...Object.keys(P.events).sort((a,b)=>label(a).localeCompare(label(b)))];
const monitors=allKeys.filter(k=>k!=='Overall'&&k!==exAI&&!parents[k]);
function picker(selected,handler,empty=false){
 return '<select id="compare" onchange="'+handler+'">'+(empty?'<option value="">No comparison</option>':'')+allKeys.filter(k=>k!==focus).map(k=>opt(k,label(k),selected)).join('')+'</select>'
}
function hierarchy(k){
 const monitor=monitors.includes(k);
 const s=subs.includes(k)?k:subs.includes(parents[k])?parents[k]:null;
 const g=s?parents[s]:groups.includes(k)?k:null;
 const menu=(id,heading,options,disabled=false)=>'<label><small>'+heading+'</small><select id="'+id+'" onchange="jump(this.value)" '+(disabled?'disabled':'')+'>'+options+'</select></label>';
 const choices=['Overall',exAI,...groups].map(v=>opt(v,v,k===exAI?k:g||(!monitor?'Overall':''))).join('')+opt('Activity','Other series',monitor?'Activity':'');
 const branch=g?opt(g,'Group score',k)+Object.keys(P.tree[g]).map(v=>opt(v,v,s)).join(''):opt('','Select a group','');
 const indicator=monitor?monitors.map(v=>opt(v,label(v),k)).join(''):s?opt(s,'Subgroup score',k)+pool[s].map(v=>opt(v,label(v)+(active[s].includes(v)?'':' · off'),k)).join(''):opt('','Select a subgroup','');
 return '<div class="drill box">'+menu('groupSelect','1  /  Overall or group',choices)+menu('subSelect','2  /  Subgroup',branch,!g)+menu('leafSelect',monitor?'3  /  Other series':'3  /  Indicator',indicator,!s&&!monitor)+'<button onclick="jump(\'Overall\')">Back to Overall</button></div>'
}
function linkrow(keys,exclude=false){
 return table(['Measure','Score','1m change','Acceleration','Local wt',exclude?'Ex AI wt':'Overall wt','Impact','Inputs / tier'],keys.map(k=>{
 let ev=entry(k),note=groups.includes(k)?Object.keys(P.tree[k]).filter(s=>finite(latest(s))).length+' of 2 branches':subs.includes(k)?rules[k][asof]||'Insufficient':ev?.tier||'—';
 if(exclude){
   const weight=finite(latest(exAI))&&finite(latest(k))?1/keys.filter(g=>finite(latest(g))).length:null;
   const point=finite(weight)?weight*latest(k)*(k==='Inflation'?-1:1):null;
   return '<tr><td>'+button(k)+'</td>'+cell(latest(k),4)+cell(moves[k]?.[asof],4)+cell(accel[k]?.[asof],4)+'<td>'+pct(weight)+'</td><td>'+pct(weight)+'</td>'+cell(point,4)+'<td>'+note+'</td></tr>'
 }
 return '<tr><td>'+button(k)+'</td>'+cell(latest(k),4)+cell(moves[k]?.[asof],4)+cell(accel[k]?.[asof],4)+'<td>'+pct(weights[k]?.[asof])+'</td><td>'+pct(effective[k]?.[asof])+'</td>'+cell(impact[k]?.[asof],4)+'<td>'+note+'</td></tr>'
 }))
}
function crumb(k){
 let path=[];while(k){path.unshift(button(k));k=parents[k]}
 if(!path.includes(button('Overall')))path.unshift(button('Overall'));
 return '<div class=crumbs>'+path.join(' <span>›</span> ')+'</div>'
}
function describe(d,a){
 if(!finite(d)||!finite(a))return 'Three consecutive scores required';
 if(Math.abs(d)<1e-10)return 'Score unchanged';
 if(Math.abs(a)<1e-10)return 'Pace unchanged';
 if(d>0)return a>0?(d-a<0?'Turned upward':'Rising faster'):'Rising more slowly';
 return a<0?(d-a>0?'Turned downward':'Falling faster'):'Falling more slowly'
}
function movementChart(k){
 let start=dates.findIndex(t=>t>=chartStart),range=v=>v.slice(Math.max(P.begin,start),asof+1);
 let x=range(dates),a=range(accel[k]),d=range(moves[k]);
 let bars={x,y:a,type:'bar',name:'Acceleration',marker:{color:a.map(v=>v>=0?'#50a89b':'#e18562')},hovertemplate:'%{y:+.4f}<extra>Acceleration</extra>'};
 let line={x,y:d,type:'scatter',mode:'lines',line:{width:2,color:navy},name:'1m change',connectgaps:false,hovertemplate:'%{y:+.4f}<extra>1m change</extra>'};
 Plotly.newPlot('movement',[bars,line],{
  height:292,margin:{l:48,r:18,t:10,b:40},showlegend:false,hovermode:'x unified',
  font:{family:'Segoe UI, Arial',size:11,color:'#486174'},xaxis:timeAxis(),yaxis:{gridcolor:'#e4ecef',zerolinecolor:'#748d9a',zerolinewidth:1.4,automargin:true,rangemode:'tozero'}
 },plotConfig)
}
function plotRange(k,start,end){
 $('from').value=dates[start];$('asof').value=String(end);jump(k)
}
function spans(k,mask){
 let chunks=[],start=-1;
 for(let i=P.begin;i<=asof+1;i++){
  if(mask[i]){if(start<0)start=i;continue}
  if(start<0)continue;
  let last=i-1, span=dates[start].slice(0,7)+(start===last?'':' – '+dates[last].slice(0,7));
  chunks.push('<button class=link onclick="plotRange(\''+k+'\','+start+','+last+')">'+span+'</button>');start=-1
 }
 return chunks.length?chunks.join('<br>'):'—'
}
function historyStatus(k,t){
 if(!t)return first&&P.events[k]?.length&&P.events[k].every(x=>x[3]==='B')?'B excluded':'No current release';
 if(t.gap)return 'Missing prior period';
 if(!finite(t.d))return 'Need two releases';
 const {window,minimum}=sampleRule(k);
 if(t.n<minimum)return 'Need '+(minimum-t.n)+' more';
 if(!(t.sd>1e-10))return 'Zero SD';
 return t.n<window?'Provisional':'Full window'
}
function historyRanges(keys){
 const counts={};
 for(const k of keys){
  const t=entry(k);
  if(!finite(t?.score))continue;
  const name=t.n+' '+names[k].freq.toLowerCase();
  counts[name]=(counts[name]||0)+1
 }
 return Object.entries(counts).map(([key,n])=>n+' × '+key).join('<br>')||'—'
}
function historyDetail(){
 let rows=[];
 for(const g of groups){
  const members=Object.keys(P.tree[g]).flatMap(s=>active[s]);
  if(!members.length)continue;
  for(const k of members){
   const t=entry(k), {window,minimum}=sampleRule(k);
   const used=finite(t?.mu)&&finite(t?.sd);
   const range=used?t.range:'—';
   const status=historyStatus(k,t);
   rows.push('<tr><td>'+button(k)+'</td><td>'+g+'</td><td>'+names[k].freq+'</td><td>'+window+'</td><td>'+minimum+'</td><td>'+(t?.n??'—')+'</td><td class="selected">'+(used?t.n:'—')+'</td><td>'+range+'</td><td>'+(used?t.warmN:'—')+'</td><td>'+num(t?.mu,4)+'</td><td>'+num(t?.sd,4)+'</td><td>'+fmt(t?.z,4)+'</td><td>'+num(risk[k][asof],4)+'</td><td>'+pct(weights[k][asof])+'</td><td>'+status+'</td></tr>')
  }
 }
 const dc=entry('DC'),rule=sampleRule('DC');
 let dcText='Data centers need '+rule.minimum+' prior monthly changes';
 if(rule.minimum<rule.window)dcText+=' and use each additional change up to '+rule.window;
 dcText+='. '+(dc?'Currently '+dc.n+' are available in the window. ':'')+'Chips and computers each need '+hist+'. AI uses no extra revised history.';
 return '<section class=box id=historyDetail><div class="row between"><h2>Mean and standard deviation by indicator</h2><span class=muted>As of '+dates[asof]+'</span></div>'+
 '<p>Each indicator uses its own prior transformed inputs. The current input is excluded. Groups combine indicator scores without another z-score.</p>'+
 '<div class=note><b>AI infrastructure</b> &nbsp; '+dcText+'</div>'+
 '<p style="margin-top:10px"><b>Minimum history</b> &nbsp; Other monthly indicators need '+hist+' inputs and weekly indicators need '+hist*4+'. None needs one dated reading. Chg and Pct need two. Below the minimum or with zero SD, the indicator has no score. Eligible peers split the weight if subgroup coverage is sufficient.</p>'+
 table(['Indicator','Group','Frequency','Target','Minimum','In window','Used','Input periods','Revised¹','Input mean','Input SD','Raw z','Score change SD','Local weight','Status'],rows)+
 '<p style="margin-top:10px">Counts refer to inputs. Input periods show the first and last reference periods used. Gaps are possible. Input mean and SD use transformed units. Score change SD is the volatility used for inverse weighting.</p>'+
 '<p style="margin-top:6px">¹ Revised counts extra older inputs used only for the mean and SD. B observations are tracked separately. If earlier history is allowed, an indicator can qualify with fewer dated releases. '+weightNote()+'</p></section>'
}
function coverageTable(){
 let items=['Overall',exAI,...groups];
 let rows=items.map(k=>{
   let top=k==='Overall'||k===exAI,branches=k===exAI?nonAI:top?groups:Object.keys(P.tree[k]);
   let buckets=top?branches.flatMap(g=>Object.keys(P.tree[g])):branches;
   let selected=buckets.flatMap(s=>active[s]),any=[],both=[],full=[];
   let now=[],rev=[];
   for(let i=P.begin;i<=asof;i++){
    let live=finite(series[k][i]);
    let used=live?buckets.filter(s=>finite(weights[s]?.[i])).flatMap(s=>active[s].filter(v=>finite(weights[v]?.[i]))):[];
    let revised=used.filter(v=>entry(v,i)?.b);
    any[i]=live;
    both[i]=live&&branches.every(b=>finite(series[b]?.[i]));
    full[i]=both[i]&&used.length===selected.length;
    if(i===asof){now=used;rev=revised}
   }
   let status=now.length+' / '+selected.length;
   let tag=now.length?rev.length:'—';
   return '<tr><td>'+button(k)+'</td><td>'+spans(k,any)+'</td><td>'+any.filter(Boolean).length+'</td><td>'+spans(k,both)+'</td><td>'+spans(k,full)+'</td><td>'+status+'</td><td class=selected>'+historyRanges(now)+'</td><td>'+tag+'</td></tr>'
 });
 let top=groups.filter(g=>finite(latest(g)));
 let note=finite(latest('Overall'))?top.length+' groups at '+pct(1/top.length)+' each.':'Overall requires inflation and at least three activity groups.';
 let ai=['Computers','Chips','DC'].map(k=>{
   let ids=series[k].findIndex((v,i)=>i>=P.begin&&i<=asof&&finite(v));
   return esc(label(k))+' · '+(ids===-1?'no score':dates[ids].slice(0,7))
 });
 return '<section class=box id=coverage><div class="row between"><h2>Score history and coverage</h2><button onclick="fullHistory()">Show full history</button></div>'+
 '<p>'+P.start+' to '+dates[asof]+'. Select any date range to plot it. This table uses the current basket and as-of date, regardless of chart start. '+note+'</p>'+
 table(['Measure','Any score','Months','All branches','All selected inputs','Live / selected','Mean & SD · inputs × observations','B inputs'],rows)+
 '<div class=note><b>How to compare dates</b> &nbsp; All branches means six groups for Overall, five for Overall ex AI and both subgroups for each group. All selected inputs is a separate test requiring every selected indicator to contribute. A break indicates missing coverage.</div>'+
 '<p style="margin-top:12px">The shaded column shows how many active indicators use each history length. For example, 2 × 60 monthly means two indicators each use 60 previous monthly inputs. B inputs use revised data on own or parent dates. The last month may be incomplete.</p>'+
 '<p style="margin-top:9px"><b>AI infrastructure</b> &nbsp; '+ai.join(' &nbsp; / &nbsp; ')+'. These are the first available component scores. Two active inputs are required when multiple indicators are selected. All three are B proxies. Data centers can start with '+Math.min(hist,24)+' prior changes. Missing groups receive no allocation.</p></section>'+historyDetail()
}
function fullHistory(){
 $('from').value=P.start;$('asof').value=String(dates.length-1);render()
}
function displayed(values,months){
 if(months===1)return values;
 return values.map((_,i)=>{
  if(i<P.begin+months-1)return null;
  const sample=values.slice(i-months+1,i+1);
  return sample.every(finite)?mean(sample):null
 })
}
function stability(){
 const start=Math.max(P.begin,dates.findIndex(t=>t>=chartStart));
 const rows=[1,3].map(n=>{
  const a=displayed(series.Overall,n),b=displayed(series[exAI],n);
  let total=0,fa=0,fb=0;
  for(let i=start+1;i<=asof;i++){
   if(![a[i-1],a[i],b[i-1],b[i]].every(finite))continue;
   total++;fa+=a[i]*a[i-1]<0;fb+=b[i]*b[i-1]<0
  }
  return '<tr><td>'+(n===1?'Monthly score':'3-month mean')+'</td>'+cell(a[asof],4)+cell(b[asof],4)+'<td>'+pct(total?fa/total:null)+'</td><td>'+pct(total?fb/total:null)+'</td><td>'+total+'</td></tr>'
 });
 return '<div class=box><h2>How often does the score change sign?</h2><p>Same adjacent months in the chart range. A flip means crossing zero. The trailing mean uses three consecutive readings. Both measures include the selected cutoff.</p>'+
 table(['Measure','Overall','Overall ex AI','Overall flip rate','Ex AI flip rate','Pairs'],rows)+'</div>'
}
function overview(){
 const k=focus,exclude=k===exAI,overall=k==='Overall'||exclude,individual=Object.hasOwn(ledger,k),context=monitors.includes(k);
 const child=exclude?nonAI:overall?groups:groups.includes(k)?Object.keys(P.tree[k]):active[k]||[];
 const d=moves[k]?.[asof],a=accel[k]?.[asof],previous=moves[k]?.[asof-1];
 const msg=exclude?'AI Infrastructure removed. Inflation enters negatively. '+nonAI.filter(g=>finite(latest(g))).length+' of 5 groups available.':overall?'Each available group has equal weight. Inflation enters with a minus sign. '+coverage[asof]+' of 6 groups have scores. B exposure '+pct(bShare[asof])+'.':P.help[k]||'';
 const status=individual?(context?'Outside the composite. ':active[parents[k]]?.includes(k)?'':'Excluded from the current basket. '):'';
 const inactive=finite(latest(k))?'':'No score at this date for the selected settings. ';
 const panel=cards([
 [overall?k:'Score',fmt(latest(k),4),teal,'As of '+dates[asof]+(asof===dates.length-1&&P.partial?' · partial month':''),k],
 ...(overall?[[exclude?'Overall':exAI,fmt(latest(exclude?'Overall':exAI),4),orange,'Open comparison',exclude?'Overall':exAI]]:[]),
 ['1m change',fmt(d,4),navy,'Prior move '+fmt(previous,4)+' pts',k],
 ['Acceleration',fmt(a,4),violet,describe(d,a),k],
 ...(overall?[]:[
 context?['Prior score',fmt(series[k]?.[asof-1],4),navy,'For comparison only',k]:
 ['Impact on Overall',fmt(impact[k]?.[asof],4),orange,'Overall weight '+pct(effective[k]?.[asof]),k]])]);
 let children=child.length?'<div class=box><div class="row between"><h2>'+(exclude?'Five groups excluding AI':overall?'Six economic groups':groups.includes(k)?'Subgroups':'Selected indicators')+'</h2><span class=muted>Choose a name to open its scores and charts</span></div>'+linkrow(child,exclude)+'</div>':'';
 const raw=individual?'<div class=box><h2>Reported values</h2><p>'+esc(names[k].symbol)+' · '+esc(names[k].unit)+' · '+esc(names[k].freq)+'</p><div id=raw></div></div><div class=box id=details></div>':'';
 const trendToggle=overall?'<select id=trendView aria-label="Score chart display" onchange="viewMonths=+this.value;overview()">'+opt(1,'Monthly score',viewMonths)+opt(3,'3-month mean',viewMonths)+'</select>':'';
 const chart='<div class=box><div class="row between"><h2>Score</h2>'+trendToggle+'<label class="row muted">Compare '+picker(compare,"compare=this.value;overview()",true)+'</label></div><p>'+(overall&&viewMonths===3?'Trailing average on this chart only. Cards and changes use monthly scores.':'Monthly score points')+'</p><div id=chart></div></div>';
 const motion='<div class=box><div class="row between"><h2>Change and acceleration</h2><span class="row key"><b>━ 1m change</b><i>▮</i><em>▮</em> Acceleration</span></div><p>Bars show this month’s move minus the prior move. Display only.</p><div id=movement></div></div>';
 const note=[inactive,status,msg].join('').trim();
 put('content',hierarchy(k)+'<div class="row between path">'+crumb(k)+'<span class=muted>'+esc(note)+'</span></div>'+panel+'<div class="grid scorepair">'+chart+motion+'</div>'+(overall?stability():'')+children+raw+(overall?coverageTable():''));
 const lines=lineKeys([k,compare].filter((v,i,arr)=>v&&arr.indexOf(v)===i));
 plot('chart',lines.map(([label,v])=>[label,displayed(v,overall?viewMonths:1)]),[teal,orange],292);
 movementChart(k);
 if(individual)detail(k)
}
function detail(k){
 let items=ledger[k].filter(r=>r.day<=dates[asof]),t=items.at(-1);
 plot('raw',[[label(k),items.map(r=>r.x),items.map(r=>r.day)]],[navy],318);
 if(!t){put('details','No eligible release for this basis and date.');return}
 let notes=(t.tier==='B'?(t.parent===k?'B · Revised value on its own release date. ':'B · Revised observation with a parent date from '+label(t.parent)+'. '):t.tier==='A-derived'?'Derived from two same-period first prints. ':'A · Bloomberg dated print. ')+(entry(k)?'':'The most recent observation has expired. ');
 put('details','<h2>'+esc(names[k].symbol)+' &nbsp; / &nbsp; '+t.day+'</h2><p>'+esc(notes)+' Mean and SD require '+(sampleRule(k).minimum===sampleRule(k).window?sampleRule(k).window:sampleRule(k).minimum+' to '+sampleRule(k).window)+' prior '+names[k].freq.toLowerCase()+' inputs. '+(finite(t.mu)?'Used '+t.n+' inputs from '+t.range+'. ':'')+historyStatus(k,entry(k))+'.</p>'+
 metrics([['Reading',num(t.x)],['Prior',num(t.last)],['Z input · '+P.transforms[k],fmt(t.d,5)],['Prior inputs',t.n],['Extra revised',t.warmN],['Past mean',num(t.mu,5)],['Past SD',num(t.sd,5)],['Raw z',fmt(t.z,4)],['Sign',P.negative.includes(k)?'−1':'+1'],['Capped',fmt(t.score,4)],['Prior changes',riskCounts[k][asof]],['Score change SD',num(risk[k][asof],5)],['Local weight',pct(weights[k]?.[asof])]])+
 table(['Release day','Period','Tier','Value','Previous','Z input','Prior n','Extra revised','Mean','SD','Raw z','Smooth','Score'],items.slice().reverse().map(u=>'<tr><td>'+u.day+'</td><td>'+u.ref+'</td><td>'+u.tier+'</td>'+[u.x,u.last,u.d,u.n,u.warmN,u.mu,u.sd,u.z,u.sm,u.score].map(v=>'<td>'+num(v,4)+'</td>').join('')+'</tr>')))
}
function tree(){
 let keys=groups.flatMap(g=>[g,...Object.keys(P.tree[g]).flatMap(s=>[s,...active[s]])]);
 put('content','<div class=box><h2>Attribution at '+dates[asof]+'</h2><p>Local weights apply to the immediate parent. Each depth sums to the same Overall impact. B means a revised observation with its own or its parent release date.</p><p>'+weightNote()+'</p>'+table(['Measure','Score','1m change','Acceleration','Local wt','Overall wt','Impact','Date used','Basis','Weight rule'],keys.map(k=>{
 let g=groups.includes(k),s=subs.includes(k),x=entry(k);
 return '<tr style="background:'+(g?'#d4ede9':s?'#edf4f5':'white')+'"><td style="padding-left:'+(g?12:s?30:55)+'px">'+button(k)+'</td>'+cell(latest(k),4)+cell(moves[k]?.[asof],4)+cell(accel[k]?.[asof],4)+'<td>'+pct(weights[k]?.[asof])+'</td><td>'+pct(effective[k]?.[asof])+'</td>'+cell(impact[k]?.[asof],5)+'<td>'+(x?.day||'')+'</td><td>'+(x?.tier||'')+'</td><td>'+(g?'Group budget':s?rules[k]?.[asof]||'—':num(risk[k]?.[asof])+' Δ SD')+'</td></tr>'
 })).replace('max-height:530px','')+'</div>')
}
function toggle(s,k,v){
 active[s]=pool[s].filter(u=>u===k?v:active[s].includes(u));
 compute();render()
}
let proxyOpen=false;
function basisGuide(){
 const cards=P.basisGuide.map(([code,name,note])=>'<article><h3><strong>'+esc(code)+'</strong> '+esc(name)+'</h3><p>'+esc(note)+'</p></article>').join('');
 const entries=Object.entries(P.proxies).filter(([k])=>parents[k]);
 const chosen=k=>active[parents[k]].includes(k);
 const rows=entries.map(([k,[kind,target,why]])=>'<tr><td>'+button(k)+'</td><td>'+(chosen(k)?'On':'Off')+'</td><td>'+esc(kind)+'</td><td>'+esc(target)+'</td><td>'+esc(why)+'</td></tr>');
 const sources=P.proxySources.map(([name,url])=>'<a href="'+url+'" target="_blank" rel="noopener noreferrer">'+esc(name)+'</a>').join(' &nbsp; · &nbsp; ');
 return '<section class="box basketGuide"><h2>Release basis</h2><div class=basisCards>'+cards+'</div>'+
 '<p><b>Proxy means an indirect measure.</b> For example, private-sector hours include services. The LEI uses manufacturing hours. The private-sector series can have a verified A release and still be a proxy for the LEI input. This label does not change its weight.</p>'+
 '<details id=proxyList '+(proxyOpen?'open':'')+' ontoggle="if(this.isConnected)proxyOpen=this.open"><summary>Proxy guide · '+entries.length+' indicators · '+entries.filter(([k])=>chosen(k)).length+' selected</summary>'+
 table(['Indicator','Use','Proxy type','Target','Difference or calculation'],rows)+'<p>'+sources+'</p></details>'+
 '<p>Index uses follow Economic Indicator Review. Bloomberg US ECSU is the US Economic Surprise Index. LEI and CEI are Conference Board indexes. CFNAI is the Chicago Fed National Activity Index. Unverified means membership is unconfirmed.</p>'+
 '<p>First release dates cover the pull through '+P.end+'. Basis and scores use the selected date. Changing the basket updates Overview and Attribution. Reset or reload restores the defaults.</p></section>'
}
function proxyBadge(k){
 const proxy=P.proxies[k];
 return proxy?'<button class=proxyBadge title="'+esc(proxy[1])+'" onclick="const d=document.getElementById(\'proxyList\');d.open=true;d.scrollIntoView({block:\'start\'})">'+esc(proxy[0])+' proxy</button>':''
}
function evidence(k){
 const f=P.facts[k];
 const items=f.indices.length?f.indices.map(s=>'<div class="sourceLine">'+esc(s)+'</div>').join(''):'<span class="muted">Unverified</span>';
 let clock=esc(f.date),vintage=esc(f.initial),start=f.first||'—';
 if(f.first_b){
  clock+='<p>B · '+esc(f.parent)+'</p>';
  vintage+='<p>Revised B<br>From '+f.first_b+'<br>To '+f.last_b+'</p>'
 }
 if(f.derived)start+='<p>Derived since<br>'+f.derived+'</p>';
 return '<td>'+items+'</td><td>'+clock+'</td><td>'+vintage+'</td><td>'+start+'</td>'
}
function basket(){
 let content=groups.map(g=>'<div class="box basket"><div class="row between"><h2>'+button(g)+'</h2><strong>'+fmt(latest(g))+'</strong></div>'+
 table(['Use','Subgroup','Indicator / ticker','Indicator Index Used','Actual release date','Initial value','First own release<br>with initial value','Basis','Score','Local wt','Impact'],Object.keys(P.tree[g]).flatMap(s=>pool[s].map(k=>{
 const t=entry(k);
 return '<tr><td><input aria-label="'+esc(label(k))+'" type=checkbox onchange="toggle(\''+s+'\',\''+k+'\',this.checked)" '+(active[s].includes(k)?'checked':'')+'></td><td>'+button(s)+'<p>'+esc(!active[s].includes(k)?'Not selected':!finite(latest(k))?'No score':!finite(weights[k]?.[asof])?'SD unavailable':rules[s][asof])+'</p></td><td>'+button(k)+'<p>'+esc(names[k].symbol)+'</p><p>'+P.transforms[k]+'</p>'+(P.alternatives[k]&&!defaults[s].includes(k)?'<p><b>Default off.</b> '+esc(P.alternatives[k])+'</p>':'')+proxyBadge(k)+'</td>'+evidence(k)+'<td>'+(t?.tier||'—')+(t?'<p>'+t.day+'</p>':'')+'</td>'+cell(latest(k))+'<td>'+pct(weights[k]?.[asof])+'<p title="Valid adjacent monthly score changes in the prior window">'+riskCounts[k][asof]+'/'+hist+' changes</p></td>'+cell(impact[k]?.[asof],4)+'</tr>'
 })) )+'</div>').join('');
 const total=subs.flatMap(s=>pool[s]).length,selected=subs.flatMap(s=>active[s]);
 const used=selected.filter(k=>finite(effective[k]?.[asof])).length;
 put('content','<div class=note><b>'+selected.length+' of '+total+' selected · '+used+' contributing</b><p>Defaults favor real measures, then YoY over MoM. Headline and core prices are separate. Manual selections may overlap.</p><p>'+weightNote()+'</p></div>'+basisGuide()+'<p><b>Chg</b> = current − previous &nbsp; · &nbsp; <b>Pct</b> = current / previous − 1 &nbsp; · &nbsp; <b>None</b> = use the reported change directly</p>'+content)
}
function render(){
 asof=+$('asof').value;chartStart=$('from').value||P.start;if(chartStart<P.start)$('from').value=chartStart=P.start;
 if(chartStart>=dates[asof]){$('from').value=chartStart=dates[Math.max(P.begin,asof-59)]}
 const period=dates[Math.max(0,asof-hist)].slice(0,7)+' to '+dates[asof-1].slice(0,7);
 const weightInfo=$('method').value==='equal'?'Equal weight comparison':'Weight SD uses monthly score changes from '+period;
 $('windowNote').textContent='As of '+dates[asof]+' · '+hist+' months of history · '+weightInfo+' · Chart start affects the display only.';
 const edits=subs.reduce((n,s)=>n+pool[s].filter(k=>active[s].includes(k)!==defaults[s].includes(k)).length,0);
 put('source','Inputs through '+P.end+(P.partial?' · partial month':'')+(edits?' · Custom basket ('+edits+(edits===1?' edit)':' edits)'):''));
 put('nav',['Overview','Attribution','Basket editor','Score history'].map(n=>'<button class="'+(n===page?'active':'')+'" onclick="navigate(\''+n+'\')">'+n+'</button>').join(''))
 if(page==='Overview')overview();else if(page==='Attribution')tree();else if(page==='Score history')put('content',coverageTable());else basket();
}
function navigate(n){
 page=n;if(n==='Overview'){focus='Overall';compare=exAI}
 render()
}
function downloadCSV(){
 const keys=allKeys.filter(k=>series[k]);
 let matrix=[['Date','Basis','History','Smooth','Cap','Weight method',...keys,...keys.map(k=>k+' 1m change'),...keys.map(k=>k+' acceleration'),...Object.keys(impact).map(k=>k+' impact')]];
 for(let i=P.begin;i<=asof;i++)if(dates[i]>=chartStart)matrix.push([dates[i],$('tier').selectedOptions[0].text,hist,smoothing,limit,$('method').value,...keys.map(k=>series[k][i]),...keys.map(k=>moves[k][i]),...keys.map(k=>accel[k][i]),...Object.keys(impact).map(k=>impact[k][i])]);
 let u=URL.createObjectURL(new Blob([matrix.map(r=>r.join(',')).join('\r\n')],{type:'text/csv'})),a=document.createElement('a');a.href=u;a.download='US_conditions_'+dates[asof]+'.csv';a.click();setTimeout(()=>URL.revokeObjectURL(u),1500)
}
for(let [id,x] of Object.entries(P.controls))$(id).value=x;
for(let id of ['method','tier','window','smooth','cap'])$(id).onchange=()=>{
 let t=$(id);if(t.type==='number')t.value=Math.min(+t.max,Math.max(+t.min,Math.round(+t.value)));compute();render()
};
$('from').min=P.start;$('from').max=P.end;$('from').value=dates[Math.max(P.begin,dates.length-60)];
put('asof',dates.map((d,i)=>i<P.begin?'':opt(i,d,dates.length-1)).reverse().join(''));
$('from').onchange=render;$('asof').onchange=render;
put('docs',P.guide.map(([a,b])=>'<b>'+esc(a)+'</b><p>'+esc(b)+'</p>').join(''));
compute();render()
</script></body></html>"""


def dashboard(path, meta, result):
    grid = next(iter(result["observed"].values())).index
    events = {
        k: frame[["published", "reference", "value", "tier", "parent"]].values.tolist()
        for k, frame in result["ledger"].items()
    }
    for key in [*kc.PARENT, "Saving"]:
        if key in meta["series"]:
            events.setdefault(key, [])
    help_text = {
        "AI Infrastructure": "B only. Semiconductor and computer production are broad hardware proxies. Only data centers can start with a shorter window. See Score history for actual counts.",
        "Non-AI Investment": "Industrial and residential each start at 50%. Building permits, starts and housing demand live under Residential. Broad capital goods may include some technology investment.",
        "Inflation": "Headline and core CPI and PCE use YoY rates by default. Higher price pressure subtracts from Overall.",
        "Income": "Real personal income and real hourly pay each have half the default income budget. Transfers affect income.",
        "Wages": "The default real wage proxy subtracts CPI MoM from private hourly earnings MoM. Both nominal horizons are optional.",
        "Saving": "A higher saving-rate score indicates a larger increase in saving. It is shown for reference only.",
    }
    historical = {k: kc.warm_inputs(k, seed) for k, seed in result["seeds"].items()}
    payload = dict(
        dates=grid.strftime("%Y-%m-%d").tolist(),
        begin=int(grid.searchsorted(meta["start"])),
        partial=not grid[-1].is_month_end,
        start=meta["start"],
        end=meta["end"],
        events=events,
        facts=release_facts(meta, result["ledger"]),
        basisGuide=BASIS_GUIDE,
        proxies=PROXY_GUIDE,
        proxySources=PROXY_SOURCES,
        transforms=kc.TRANSFORMS,
        alternatives=ALTERNATIVES,
        seedDates={k: values.index.tolist() for k, values in historical.items()},
        seeds={k: values.tolist() for k, values in historical.items()},
        meta={key: meta["series"][key] for key in events},
        tree=kc.TREE,
        negative=sorted(kc.NEGATIVE),
        weightCap=kc.INDICATOR_WEIGHT_CAP,
        help=help_text,
        guide=guide(),
        controls=dict(window=result["lookback"], smooth=result["smooth"], cap=result["cap"]),
    )
    data = json.dumps(payload, ensure_ascii=False, allow_nan=False, separators=(",", ":")).replace(
        "</", "<\\/"
    )
    path.write_text(HTML.replace("__PAYLOAD__", data).replace("__PLOT__", get_plotlyjs()), encoding="utf8")


def write_reports(root, bundle, meta, result, first, equal):
    with tempfile.TemporaryDirectory(dir=bundle) as scratch:
        stem = Path(scratch) / "US_Composite"
        dashboard(stem.with_suffix(".html"), meta, result)
        workbook(stem.with_suffix(".xlsx"), meta, result, first, equal)
        for ext in (".xlsx", ".html"):
            src = stem.with_suffix(ext)
            dest = root / src.name
            try:
                src.replace(dest)
            except PermissionError:
                dest = root / ("US_Composite_" + pd.Timestamp.now().strftime("%Y%m%d_%H%M%S") + ext)
                src.replace(dest)
            print("Saved", dest)
