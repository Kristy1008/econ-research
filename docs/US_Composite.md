# US economic conditions · four levels

Use Python 3.12 on Windows, install requirements.txt and Bloomberg's Python SDK in the IDE interpreter, and sign in to Bloomberg Desktop. Keep the files together. A local browser and Excel can open the reports without a Bloomberg session.

1. Run pull_data.py. It reads the Bloomberg definitions from Economic_Indicator_Review.xlsx. Every Bloomberg row is requested or read from cache regardless of selection. The external ChatGPT series is excluded. Saved histories are reused. The cutoff defaults to the prior weekday and config.yml controls the date range. To replace same-day cached observations explicitly use python pull_data.py --refresh.
2. Run or debug main.py. It reads the last completed local bundle and never connects to Bloomberg. It creates US_Composite.html and US_Composite.xlsx next to main.py. If a report is open and locked, main.py saves a timestamped copy and prints its path.
3. Run dashboard.py to compare the saved scores and market series in data/Indicator_Explorer.html.
4. In Excel, open Summary. Column A contains actual as-of dates. B is Overall, C is Overall ex AI, D through I show the six groups and J through U show the 12 subgroups. The selected indicators follow in basket order. Selection compares the original review to the current basket, including optional inputs and reference series. Other series appear last for comparison. Click an underlined heading for the two charts or open Tree for the weights. Change and Acceleration match the Summary columns. These tabs contain Excel formulas with saved results. Weights and Impact show allocations at each depth. A only excludes revised B history, and Equal changes the bottom-level weight rule.
5. In the HTML Overview, select a group, a subgroup and an indicator. The left plot shows the score and an optional comparison. The right plot shows the monthly change as a line and acceleration as bars. The same controls work at all four levels. Use Other series to inspect additional readings. Basket editor updates Overview and Attribution immediately. The header shows how many selections differ from the default basket. Reloading the HTML or choosing Reset restores the defaults. The Excel snapshot stays unchanged.

## Excel chart history

**Charts!C4** sets the start year for every score, three-month mean, change and acceleration chart. The default is January 2015 or the nearest available year. Select another year in the yellow cell to update all charts in desktop Excel with automatic calculation enabled. Earlier observations still feed the statistics and remain in Summary. Shorter series start when data become available.

## Checking a rolling window in HTML

- **As of** moves the cutoff. The dashboard computes each dated snapshot when it loads and when the settings change. A release can remain current across several snapshots. Its z-score only changes when the input or the settings change.
- **History · mo** changes both calculations. For example, changing 60 to 36 uses 36 previous monthly inputs or 144 weekly inputs for each z-score. It rebuilds the score histories, then estimates weight volatility from valid monthly score changes in the preceding 36 months, excluding the cutoff month.
- **Chart start** limits the displayed date range and chart statistics. It never shortens the estimation sample.
- **Score history** shows the input mean, input SD, raw z, SD of monthly score changes and local weight together. A rolling estimate can change while a capped weight stays the same. The Excel report retains its original settings.

## Comparing the two totals

Overall ex AI excludes the entire AI Infrastructure branch. It preserves the other subgroup and indicator weights. With full coverage, add Non-AI Investment, Consumption, Income and Employment, subtract Inflation, and divide by five. With missing activity groups, divide by the number present including Inflation. Require Inflation and at least three remaining activity groups. The comparison still has indirect exposure to AI through broad investment and other series.

Overview opens with both totals. Select Overall ex AI for its own group weights and contributions. The **3-month mean** option changes the score chart only. The toolbar smoothing control changes the model inputs. Excel **Trend** includes both monthly scores, their trailing three-snapshot means and indicators for opposite signs in adjacent observations. A zero is not a sign reversal. A gap breaks the comparison. The last observation may be a partial month. The Excel rate uses visible rows after filtering. The HTML compares pairs within the selected chart range. Tree, Weights and Impact retain the original Overall denominator.

## Default selection

The broad basket selects 62 of 73 candidates. The review workbook remains the source of pull definitions. Its Stage 1 Include votes record the earlier research proposal. The current defaults are the first ID string for each subgroup in TREE. Excel Selection compares the two. Monitor rows have dated scores for comparison. Reference rows have no eligible composite input. One external series stays outside Bloomberg requests.

| Group | Selected | Default treatment |
| --- | ---: | --- |
| AI Infrastructure | 3 | Two output series and data center construction, all B |
| Non-AI Investment | 24 | All 17 industrial and 7 residential candidates |
| Consumption | 11 | Real PCE, retail, vehicle sales, credit and surveys |
| Income | 2 | Real personal income and real hourly pay proxies, half each |
| Employment | 13 | Hiring, hours and slack, including openings and quits |
| Inflation | 9 | Headline and core CPI and PCE YoY, plus five upstream price measures |

Choose real growth over nominal growth first. Within the same measure and price basis prefer YoY to MoM. Real hourly pay is available here as a MoM proxy, so both nominal pay horizons are optional. Monthly CPI, PCE prices, income and wages still enter the real proxies. The model standardizes reported growth directly. Langer is historical and the weekly ADP series lacks enough history in the original pull. Both remain available for manual review.

Headline and core prices have different coverage. The same applies to the three retail sales definitions, payroll subsets and survey expectations versus overall sentiment. These series overlap. Inverse volatility does not remove their common exposure. Short histories can produce less stable estimates of volatility. The Equal worksheet is a separate comparison. Check Tree for the rule and Coverage for dated inputs.

## Release basis and proxies

Open Basis and proxies in either workbook, or expand Proxy guide in Basket editor. The basis describes when the value became usable. A uses the indicator's own first print. A-derived uses two dated first prints. B uses revised history on a verified own or parent release date. C is a display term for reference-only observations without an eligible date. There are no C records in the score engine. An expired or missing observation stays blank.

Proxy describes what the indicator represents. Index comparisons mark differences in definition or transformation and do not imply direct membership. The two calculated purchasing-power proxies subtract inflation in percentage points. Three AI proxies include demand beyond AI. These annotations carry no additional weight and do not substitute a different time series. See the [Conference Board technical notes](https://www.conference-board.org/pdf_free/press/US%20LEI%20Technical%20Notes-Mar%202026.pdf) and [Chicago Fed indicator list](https://www.chicagofed.org/-/media/publications/cfnai/background/cfnai-indicators-list-pdf.pdf) for benchmark definitions.

## Input rules

The ID list in `key_calculations.TRANSFORMS` assigns one rule per dated series. The input workbook lists the rule on Basket and Releases. The HTML displays it for each candidate in Basket editor.

| Input rule | Examples | Number to standardize |
| --- | --- | --- |
| Chg | ISM new orders, confidence, claims, unemployment, hours | Current − previous |
| Pct | Permits, housing starts, vehicle sales, computer output, data center spending | `current/previous-1` |
| None | Retail sales MoM, capex MoM, wage growth, payroll additions, real income growth | Use the supplied value |

Use one transform per series. ISM new orders moving from 50 to 53 gives +3. A quantity rising from 100 to 103 gives 0.03. A published MoM increase of 0.4% enters as 0.4 in Bloomberg percent units even if the previous release was 0.2%. Each input is standardized against its own history in the same units. Claims and unemployment signs reverse after standardization. Chg uses adjacent releases at the native frequency, including weekly claims. The separate four-release smoothing of weekly z-scores is unchanged.

## Excel calculation path

- **Prints** keeps the indicator ID and full name in columns A and B. F holds the value. H applies the rule in S. J and K use the preceding window for mean and sample SD. L through P calculate z, sign, signed z, smoothing and the capped score.
- **Local** contains Python's allocation to each child after availability, inverse volatility and caps. **Summary** links each eligible observation to Prints and uses SUMPRODUCT for groups and subgroups. **Weights** multiplies local shares down the tree. **Impact** multiplies each score by its effective share and applies the inflation sign. Summary B sums the six group impacts.
- **Change** subtracts consecutive Summary readings. **Acceleration** subtracts consecutive Change readings. Missing comparisons stay blank.
- Python fixes the eligible dates, windows, local weights, coverage and comparison runs. Use the formulas to audit this snapshot. Rerun Python after changing history or membership. Keep the original row order in Prints when filtering.

## Verify a release before scoring

The pull saves US_Release_Data.xlsx under the configured data folder in us_activity/YYYY-MM-DD. Basket covers every selected and optional indicator. Index references come from columns J to M of Economic Indicator Review. A proxy describes a related series. Historical studies retain their publication dates. Unverified means the workbook supplies no confirmed link.

First own release with initial value reports the earliest direct match in the pulled history. It does not promise uninterrupted coverage. A-derived uses two matched legs. B uses a revised observation dated from its own or its parent report. Approved joint releases keep both periods when the later observation matches the separate announcement-date query. See Releases for the individual records. Reference history contains revised observations and must not be used as an event calendar.

For a manual check, filter Releases by PERMIT and copy the last 62 values from column F in chronological order to A1 through A62 on a blank sheet. In B2 enter `=A2/A1-1` and fill down to B62. Compute `=(B62-AVERAGE(B2:B61))/STDEV(B2:B61)`. Clip the result to ±3 with the default settings. Check the latest PERMIT score in Prints and the Overview indicator chart. For initial claims use 240 earlier differences per z-score, reverse the sign, average four consecutive signed z-scores and then clip.

## AI infrastructure availability

These are the first reference months accepted under the matching published classifications. Older SIC series and different industry definitions existed. None of the three revised series is a first print. A date is usable only when the same reference month is present in the parent ledger.

| Child / Bloomberg identifier | Parent | First accepted month | Published | Evidence |
| --- | --- | --- | --- | --- |
| Computers / IPNECOMP | ip_mom | Nov 2002 | Dec 17, 2002 | The [prior SIC table](https://www.federalreserve.gov/releases/g17/20021115/table5.txt) used 357. The [December G.17 table](https://www.federalreserve.gov/releases/g17/20021217/table5.txt) reports NAICS 3341 separately. |
| Chips and components / IPCUSOES | ip_mom | Jul 2015 | Aug 14, 2015 | [July table](https://www.federalreserve.gov/releases/g17/20150715/table5.htm) used the narrower 334412–9. [August table](https://www.federalreserve.gov/releases/g17/20150814/table5.htm) shows 3344. |
| Private data centers / CNSTPRDA | construction_mom | May 2024 | Jul 1, 2024 | The [Census release notice](https://www.census.gov/construction/c30/pdf/news.pdf) announced a separate line and a backfill to January 2014. The backfill is excluded. |

## Joint releases and gaps

Use separate Bloomberg reference rows and require a matching announcement-day value for the latest period. When Chg or Pct lacks an adjacent reference period after release-basis filtering, leave the input and score blank. Resume with the next valid pair. Statistics use earlier valid inputs. Keep the September to November 2025 UNRATE comparison because [BLS did not collect October household survey data](https://www.bls.gov/cps/methods/2025-federal-government-shutdown-impact-cps.htm).

- [Permits for September and October 2013](https://www.census.gov/construction/nrc/pdf/newresconst_201310.pdf) were reported on November 26. [New home sales](https://www.census.gov/construction/nrs/pdf/newressales_201310.pdf) were reported on December 4. The latter labels September revised, so that observation is B.
- The [January](https://www.census.gov/construction/nrc/pdf/newresconst_202510.pdf), [February](https://www.census.gov/construction/nrc/pdf/newresconst_202512.pdf) and [April 2026](https://www.census.gov/construction/nrc/pdf/newresconst_202603.pdf) reports identify prior permit months as revised. Admit those months as B only when default and preliminary stage events match the same day for the two adjacent months. The A-only calculation leaves the affected changes blank.
- [November 20 claims bulletin](https://www.dol.gov/sites/dolgov/files/OPA/newsreleases/ui-claims/20251509.pdf). Bloomberg groups eight CCSA weeks ending September 19 through November 7, 2025 on that date. ICSA covers September 26 through November 14. Earlier weekly records rely on the Bloomberg period view. There is no separate confirmation for each vintage.
- The [MBA purchase index](https://www.mba.org/news-and-research/newsroom/news/2026/12/16/mortgage-applications-decrease-in-latest-mba-weekly-survey) uses MBAVPRCH levels with same-week MBAVCHNG announcement dates as B. It is on by default. The market change is retained separately for reference. TIC and the trade balance use the published flow directly.

- [BLS employment release on December 16, 2025](https://www.bls.gov/news.release/archives/empsit_12162025.htm) covers October and November payrolls. October household unemployment remains absent.
- [BEA release on January 22, 2026](https://www.bea.gov/news/2026/personal-income-and-outlays-october-and-november-2025) covers October and November income and spending. Other exceptions include [March 2019](https://www.bea.gov/news/2019/personal-income-and-outlays-december-2018-personal-income-january-2019) and [April 2019](https://www.bea.gov/news/2019/personal-income-and-outlays-march-2019).
- [Fed December 23, 2025](https://www.federalreserve.gov/releases/g17/20251223/) covers October and November production. [Census notices](https://www.census.gov/construction/c30/pdf/news.pdf) confirm September and October construction on January 21, November and December on February 27 and February and March on May 7, 2026.

## Score history

Select Score history or scroll below Overall in Overview. A clickable date range opens that score chart. Each gap creates a separate range. The current basket, release basis, lookback, smoothing and as-of date determine coverage. Chart start controls the plot and sign comparison.

* Any score gives the available observations under the regular eligibility rules. Months counts monthly snapshots, including the final partial month when present.
* All branches requires six groups for Overall, five for Overall ex AI or both subgroups for an individual group. The shaded column shows active input counts by history length. The table below gives target, minimum, available and used inputs, reference periods, mean and sample SD for each selection. These are coverage checks, not evidence that a series predicted the economy.
* All selected inputs separately checks that every selected member has a weight and all branches are present. B inputs count contributing indicators with a B reading in the current transform. Coverage columns O to V in Excel contain the indicator statistics at the run cutoff.
* A missing growth group has no contribution. The remaining eligible groups share the weight equally. Overall needs inflation and at least three growth groups. Before AI data became available the mix was different. Hardware is a broad proxy. Its first two components can form AI before data centers start contributing.

## Minimum history

The mean and sample SD use only earlier transformed inputs. With the default 60 setting, monthly indicators need 60 prior inputs and weekly indicators need 240. Only data center construction can start after 24 prior monthly changes. Its window grows to the target. If the target is below 24 the smaller target applies. Without earlier revised history, 24 prior changes plus the current change require 26 readings. Insufficient history or a zero SD leaves the score blank. An eligible subgroup redistributes the weight among its remaining active members. Weight estimation uses the available monthly score changes in the chosen window.

## Choosing the history basis

The default uses A + B with revised warm-up. The workbook lists additional revised records as Warm-up in Prints, with blank publication dates and scores. Only contiguous earlier reference periods contribute to the warm-up. Apply the same input rule to both histories. A direct reading can score on its first publication if the historical window is ready. Changes require two dated observations. Never compare the first dated observation with a revised warm-up value. Each new input replaces one older input once the window is full. Earlier history for real wages and real income uses the same nominal and price legs as the dated series. AI and saving retain their separate publication limits. No earlier revised records are inserted for these proxies.

Revised values can reflect information unavailable at the time. Their effect on the historical scores can also affect the trailing weight calculation. Use A + B dated only to reproduce the previous model, including the approved B extensions. Use A only for a first-print comparison. A only excludes AI. The two comparisons remain separate from the default extended history.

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
* Within a subgroup, normalize the reciprocals of the sample SDs of monthly score changes. Use only prior changes within the selected calendar window. Skip gaps and never bridge missing months. A missing score removes both adjacent changes. For example, a 24-month window can supply 22 usable changes. There is no switch to equal weighting when a series has a short history.
* One scored input receives 100% of the subgroup. When comparing inputs, require a positive SD estimated from at least two changes. Omit an input with unavailable or zero SD and normalize over those eligible. If none qualify the subgroup is blank. A sole eligible input receives 100%.
* The indicator cap is 50%. If a raw share exceeds it, allocate 50% to that input and split the rest in proportion to the other inverse SDs. Two eligible inputs therefore receive 50% each. For example, uncapped shares of 60%, 30% and 10% become 50%, 37.5% and 12.5%. The score cap in the toolbar is separate.
* A group with multiple selections requires at least two contributing inputs. With only one selected in the entire group, it can receive 100%. Keep subgroup budgets whenever possible, adjusting them to keep each indicator within 50% of its multi-input group. Adding or removing an indicator recomputes weights for each month. Chart start changes the display only.
* A is a dated Bloomberg first release or a measure derived from two dated releases. B uses revised values on same-period report dates. AI is B-only. Data centers use a provisional minimum of 24 prior changes because separate coverage starts in 2024. No score is imputed for absent periods.

The group definitions are in TREE at the top of key_calculations.py. Each tuple contains a relative budget, selected IDs and optional IDs. The HTML Basket editor is a temporary membership sandbox. The model output code is in output.py. Keep data and rendered files internal.
