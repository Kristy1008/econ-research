# US economic conditions · four levels

Use Python 3.12 on Windows, install requirements.txt and Bloomberg's Python SDK in the IDE interpreter, and sign in to Bloomberg Desktop. Keep the files together. A local browser and Excel can open the reports without a Bloomberg session.

1. Run pullPY.py. It reads the review workbook when present, otherwise review_catalog.json supplies the same Bloomberg definitions. It uses the existing pull_data.py adapter. Every Bloomberg row is requested or read from cache regardless of selection. The external ChatGPT series is excluded. Saved histories are reused. The cutoff defaults to the prior weekday and config.yml controls the date range. To replace same-day cached observations explicitly use python pullPY.py --refresh.
2. Run or debug main.py. It reads the last completed local bundle and never connects to Bloomberg. It creates US_Composite.html and US_Composite.xlsx next to main.py. If a report is open and locked, main.py saves a timestamped copy and prints its path.
3. In Excel, open Summary. Column A contains actual as-of dates. B is Overall, C through H show the six groups and I through T show the 12 subgroups. The 32 selected indicators follow in basket order. Other series appear last for comparison. Click an underlined heading for the two charts or open Tree for the weights. Change and Acceleration match the Summary columns. These tabs contain Excel formulas with saved results. Weights and Impact show allocations at each depth. A only excludes revised B history, and Equal changes the bottom-level weight rule.
4. In the HTML Overview, select a group, a subgroup and an indicator. The left plot shows the score and an optional comparison. The right plot shows the monthly change as a line and acceleration as bars. The same controls work at all four levels. Use Other series to inspect additional readings. Basket editor updates Overview and Attribution immediately. The header shows how many selections differ from the default basket. Reloading the HTML or choosing Reset restores the defaults. The Excel snapshot stays unchanged.

## Release basis and proxies

Open Basis and proxies in either workbook, or expand Proxy guide in Basket editor. The basis describes when the value became usable. A uses the indicator's own first print. A-derived uses two dated first prints. B uses revised history on the same report's parent date. C is a display term for reference-only observations without an eligible date. There are no C records in the score engine. An expired or missing observation stays blank.

Proxy describes what the indicator represents. Index comparisons mark differences in definition or transformation and do not imply direct membership. The two calculated purchasing-power proxies subtract inflation in percentage points. Three AI proxies include demand beyond AI. These annotations carry no additional weight and do not substitute a different time series. See the [Conference Board technical notes](https://www.conference-board.org/pdf_free/press/US%20LEI%20Technical%20Notes-Mar%202026.pdf) and [Chicago Fed indicator list](https://www.chicagofed.org/-/media/publications/cfnai/background/cfnai-indicators-list-pdf.pdf) for benchmark definitions.

## Input rules

The ID list in `key_calculations.TRANSFORMS` assigns one rule per dated series. The input workbook lists the rule on Basket and Releases. The HTML displays it for each candidate in Basket editor.

| Input rule | Examples | Number to standardize |
| --- | --- | --- |
| As reported | Retail sales growth, hourly earnings growth, payroll additions, real income and wage growth | Current reported or derived change |
| Index level | ISM new orders, ISM prices paid, regional Fed surveys, confidence | Current index reading relative to its own history |
| Percent change | Permits, housing starts, claims, vehicle sales, computer output, data center spending | `100*(current/previous-1)` |
| Percentage point change | Unemployment, labor force participation, saving rate | Current rate minus prior rate, in points |
| Absolute change | Hours, trade balance, net capital inflows | Current minus prior in native units |

For example, hourly earnings growth of 0.4% after 0.2% enters as 0.4. A fall in unemployment from 4.3% to 4.1% enters as −0.2 percentage points. Reverse unemployment and claims signs after standardization. A positive survey score means above its own rolling mean, which can differ from the economic expansion threshold.

## Excel calculation path

- **Prints** column E holds the value. G applies the rule in R. I and J use the preceding window for mean and sample SD. K through O calculate z, sign, signed z, smoothing and the capped score.
- **Local** contains Python's allocation to each child after availability, inverse volatility and caps. **Summary** links each eligible observation to Prints and uses SUMPRODUCT for groups and subgroups. **Weights** multiplies local shares down the tree. **Impact** multiplies each score by its effective share and applies the inflation sign. Summary B sums the six group impacts.
- **Change** subtracts consecutive Summary readings. **Acceleration** subtracts consecutive Change readings. Missing comparisons stay blank.
- Python fixes the eligible dates, windows, local weights, coverage and comparison runs. Use the formulas to audit this snapshot. Rerun Python after changing history or membership. Keep the original row order in Prints when filtering.

## Verify a release before scoring

The pull saves US_Release_Data.xlsx under the configured data folder in us_activity/YYYY-MM-DD. Basket covers every selected and optional indicator. Index references come from columns J to M of Economic Indicator Review. The fallback catalog carries the same labels. A proxy describes a related series. Historical studies retain their publication dates. Unverified means the workbook supplies no confirmed link.

First own release with initial value reports the earliest direct match in the pulled history. It does not promise uninterrupted coverage. A-derived uses two matched legs. B uses a revised observation and a parent date. Approved joint releases keep both periods when the later observation matches the separate announcement-date query. See Releases for the individual records. Reference history contains revised observations and must not be used as an event calendar.

For a manual check, filter Releases by PERMIT and copy the last 62 values from column F in chronological order to A1 through A62 on a blank sheet. In B2 enter `=100*(A2/A1-1)` and fill down to B62. Compute `=(B62-AVERAGE(B2:B61))/STDEV(B2:B61)`. Clip the result to ±3 with the default settings. Check the latest PERMIT score in Prints and the Overview indicator chart. For initial claims use 240 earlier percentage changes per z-score, reverse the sign, average four consecutive signed z-scores and then clip.

## Score history

Select Score history or scroll below Overall in Overview. A clickable date range opens that score chart. Each gap creates a separate range. The current basket, release basis, lookback, smoothing and as-of date determine coverage. Chart start controls the plot only.

* Any score gives the available observations under the regular eligibility rules. Months counts monthly snapshots, including the final partial month when present.
* All branches requires all six groups for Overall, or both subgroups for an individual group. The shaded column shows active input counts by history length. The table below gives target, minimum, available and used inputs, reference periods, mean and sample SD for each selection. These are coverage checks, not evidence that a series predicted the economy.
* All selected inputs separately checks that every selected member has a weight and all branches are present. B inputs count contributing indicators with a B reading in the current transform. Coverage columns O to V in Excel contain the indicator statistics at the run cutoff.
* A missing growth group has no contribution. The remaining eligible groups share the weight equally. Overall needs inflation and at least three growth groups. Before AI data became available the mix was different. Hardware is a broad proxy. Its first two components can form AI before data centers start contributing.

## Minimum history

The mean and sample SD use only earlier transformed inputs. With the default 60 setting, monthly indicators need 60 prior inputs and weekly indicators need 240. Only data center construction can start after 24 prior monthly changes. Its window grows to the target. If the target is below 24 the smaller target applies. Without earlier revised history, 24 prior changes plus the current change require 26 readings. Insufficient history or a zero SD leaves the score blank. An eligible subgroup redistributes the weight among its remaining active members. The 36-change minimum for inverse-volatility weights is separate.

## Choosing the history basis

The default uses A + B with revised warm-up. The workbook lists additional revised records as Warm-up in Prints, with blank publication dates and scores. Only contiguous earlier reference periods contribute to the warm-up. Apply the same input rule to both histories. A direct reading can score on its first publication if the historical window is ready. Changes require two dated observations. Never compare the first dated observation with a revised warm-up value. Each new input replaces one older input once the window is full. Earlier history for real wages and real income uses the same nominal and price legs as the dated series. AI and saving retain their separate publication limits. No earlier revised records are inserted for these proxies.

Revised values can reflect information unavailable at the time. Their effect on the historical scores can also affect the trailing ten-year weight calculation. Use A + B dated only to reproduce the previous model, including the approved B extensions. Use A only for a first-print comparison. A only excludes AI. The two comparisons remain separate from the default extended history.

## What the charts measure

* Monthly change is the current score minus its previous monthly reading. Acceleration is the current monthly change minus the previous change. Both use signed score points. A score of 0.2, 0.5 and 0.6 rises by 0.3 and then 0.1, so acceleration is −0.2. A missing reading breaks these comparisons. The latest partial month compares the cutoff with the prior month-end.
* The three model runs finish before main.py calls score_dynamics. Acceleration is a chart statistic with no effect on membership, inputs, standardization, weights or scores. The existing inverse-volatility rule still uses past first differences of indicator scores.
* A history setting of 60 uses 60 prior monthly or 240 prior weekly inputs. These are observation counts. Gaps can change the calendar span.

## Check one calculation

In main.py the default debug series is PERMIT. Other examples are ism_orders, ICSA, payroll_change and DC. The four lines containing # DEBUG in key_calculations.py run once for the selected series. Set breakpoints on those lines. In main.py set another breakpoint on # STOP BEFORE OUTPUT. Use Debug Python File on main.py and Continue to step between stops. CALCULATIONS_ONLY = True skips both reports.

At the last stop, trace shows the group, subgroup and indicator on one path. Its columns give the score, monthly change, acceleration, immediate weight, overall weight, signed impact and historical monthly volatility. Inspect group_scores, subgroup_scores, indicator_calculation, indicator_weights, indicator_contributions, overall and comparison. In Excel, compare the Tree rows for Non-AI Investment, Residential and Residential building permits. Click the permit name to open the last ledger record. The Excel formula for raw z uses the sample SD of prior inputs. The recent table shows the last three Overall readings and their chart statistics. Tree and Prints include formula checks.

## Decisions to review

* The six groups start with equal budgets. Higher inflation means hotter prices. It enters Overall with a minus sign. Activity shows the growth groups alone. Coverage can change over time.
* Non-AI Investment splits Industrial and Residential evenly. Orders are broad proxies and may include tech activity. Consumption combines Spending and Confidence. Income has its own group. Saving appears among the additional series.
* Within a subgroup, weights use the inverse SD of prior monthly score changes. The trailing window is 120 months and requires 36 changes. Before that use equal weights. See Method for limits, group caps, publication timing and short histories.
* A is a dated Bloomberg first release or a measure derived from two dated releases. B uses a same-period parent release and revised values. AI is B-only. Data centers use a provisional minimum of 24 prior changes because separate coverage starts in 2024. No score is imputed for absent periods.

The group definitions are in TREE at the top of key_calculations.py. Each tuple contains a relative budget, selected IDs and optional IDs. The HTML Basket editor is a temporary membership sandbox. The model output code is in output.py. Keep data and rendered files internal.
