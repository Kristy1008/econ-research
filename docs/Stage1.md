# Six US conditions scores

The selection is fixed before reviewing historical episodes. The main view uses A + B across six groups. Five also have an A-only comparison. The reporting window starts in January 2006. Older observations can supply calibration history. The final incomplete month is selectable in the monitor and excluded from coverage and quarterly checks.

| Group | Core components | Interpretation |
| --- | --- | --- |
| AI Infrastructure | Semiconductor and component output, computer output, private data center spending | B only. Hardware and construction are broad proxies for AI-related demand. |
| Other Investment | Core capital goods orders, ISM manufacturing new orders, housing starts | Business orders and residential starts contribute to a common score. Broad orders can include technology. |
| Consumption | Conference Board consumer expectations, annualized vehicle sales, real PCE growth, retail sales excluding autos and fuel | Sentiment and spending momentum. Retail sales are nominal. |
| Income | Real income proxy, real wage proxy, hourly earnings growth | Nominal personal income remains a source only by default. The wage measures share a nominal input. |
| Employment | Initial claims (−), private weekly hours, payroll change and unemployment (−) | Fewer claims and falling unemployment support a higher score. |
| Inflation | ISM prices paid, core CPI and core PCE price growth | Higher values indicate greater price pressure. |

## What could be known on a date

A uses Bloomberg ACTUAL_RELEASE by reference period with ECO_RELEASE_DT, checked against a separate RELEASE_DATE_OVERRIDE query. An A-derived real personal income estimate subtracts headline PCE monthly price growth on the same BEA report. The real hourly pay proxy subtracts CPI-U monthly growth from hourly earnings growth for the same period and uses the later release date. Both are differences in percentage points.

For CGNOXAI% Index the preliminary stage begins with October 2015 in this pull. Omitting RELEASE_STAGE_OVERRIDE returned 64 earlier observations from June 2010 through September 2015 that match the durable goods advance dates. The [June 2010 Census advance report, table 1](https://www.census.gov/manufacturing/m3/historical_data/pressreleases/adv/2010/jun10adv.pdf) shows +0.6% on July 28. The two stages differed in value for 102 of 133 overlapping months in the December 2026 check. Keep the preliminary stage from October 2015 onward.

B takes a revised PX_LAST history and inherits the date of a matched A parent in the same reference month. The ranges below are eligibility limits in this dataset. They do not establish the agency's first publication. Missing parents and holes within A coverage stay blank. For AI we use the first regular monthly release with comparable table definitions as the eligibility floor. Only A-only scores avoid all B exposure.

| B component | A parent | Eligible reference periods | B rows | Common A periods with different values |
| --- | --- | --- | ---: | ---: |
| ISM manufacturing new orders | ISM manufacturing PMI | Oct 1996 – Dec 2015 | 231 | 116 / 131 |
| Consumer expectations | Conference Board consumer confidence | Feb 1997 – Dec 2016 | 239 | 116 / 119 |
| Real PCE growth | Core PCE price growth | May 2005 – Jan 2015 | 117 | 112 / 141 |

The December 16, 2026 snapshot had zero parent date conflicts on these overlaps. Differences above 0.000001 can include rounding, seasonal adjustments and revisions. Earlier dates are inherited from parents. Direct verification of every historical child value is unavailable. Real PCE B values are revised. Mean absolute revision was 0.21 pp over 141 overlaps. See B extensions for current checks and B events for each inherited date.

## AI infrastructure availability

These are the first reference months accepted under the matching published classifications. Older SIC series and different industry definitions existed. None of the three revised series is a first print. A date is usable only when the same reference month is present in the parent ledger.

| Child / Bloomberg identifier | Parent | First accepted month | Published | Evidence |
| --- | --- | --- | --- | --- |
| Computers / IPNECOMP | ip_mom | Nov 2002 | Dec 17, 2002 | The [prior SIC table](https://www.federalreserve.gov/releases/g17/20021115/table5.txt) used 357. The [December G.17 table](https://www.federalreserve.gov/releases/g17/20021217/table5.txt) reports NAICS 3341 separately. |
| Chips and components / IPCUSOES | ip_mom | Jul 2015 | Aug 14, 2015 | [July table](https://www.federalreserve.gov/releases/g17/20150715/table5.htm) used the narrower 334412–9. [August table](https://www.federalreserve.gov/releases/g17/20150814/table5.htm) shows 3344. |
| Private data centers / CNSTPRDA | construction_mom | May 2024 | Jul 1, 2024 | The [Census release notice](https://www.census.gov/construction/c30/pdf/news.pdf) announced a separate line and a backfill to January 2014. The backfill is excluded. |

[Current G.17 table 5](https://www.federalreserve.gov/releases/g17/20261216/table5.htm) matches Bloomberg's latest two industrial series within published precision. Each child uses three-month symmetric growth. Data centers have too few eligible observations for standardization in November 2026. Only chips and computers are active, each with 50%. There is no A-only AI score. Earlier history reflects the hardware cycle. Census M3 orders remain a future research item.

## Joint publication

Retain one record per series and period. For approved batches, Bloomberg must show the same release date for all expected periods and the event query must agree with the newest period. Older members rely on the period query and confirmed bulletin structure. The legacy LEI exception remains separate. Transform the full native-frequency sequence before selecting the newest period. Do not backdate announcements or insert a zero for an unpublished observation.

- [BLS employment release on December 16, 2025](https://www.bls.gov/news.release/archives/empsit_12162025.htm) covers October and November payrolls. October household unemployment remains absent.
- [BEA release on January 22, 2026](https://www.bea.gov/news/2026/personal-income-and-outlays-october-and-november-2025) covers October and November income and spending. Other exceptions include [March 2019](https://www.bea.gov/news/2019/personal-income-and-outlays-december-2018-personal-income-january-2019) and [April 2019](https://www.bea.gov/news/2019/personal-income-and-outlays-march-2019).
- Housing starts follow the [2013 Census notes](https://www.census.gov/construction/nrc/pdf/newresconst_201310_notes.pdf) and [2026 calendar](https://www.census.gov/economic-indicators/calendar-listview-2026.html). The [November 20, 2025 claims bulletin](https://www.dol.gov/newsroom/releases/eta/eta20251120) anchors the claims restart. The ledger uses Bloomberg period labels.

- [Fed December 23, 2025](https://www.federalreserve.gov/releases/g17/20251223/) covers October and November production. [Census notices](https://www.census.gov/construction/c30/pdf/news.pdf) confirm September and October construction on January 21, November and December on February 27 and February and March on May 7, 2026.

## Calculation

1. Transform each series in its own reporting frequency. The core uses three-month averages for monthly rates, payroll changes and surveys, three-month endpoint changes for hours and unemployment, symmetric three-month growth for housing and vehicle levels and a four-week claims average. Missing periods break the window. A released print remains eligible for 14 days for weekly, 50 for monthly and 115 for quarterly data.
2. Standardize against at least 36 valid observations in the prior 120 monthly slots. Bound the calibration history at the median plus or minus four times 1.4826 MAD. Fall back to IQR / 1.349 if needed. Compute a mean and sample SD on this bounded history. Skip degenerate scales and clip current z to ±3. Apply the direction before aggregation.
3. Require at least two inputs and at least 60% of the selected basket. If any active series has fewer than 36 prior adjacent monthly z changes, weight the whole active basket equally and mark Equal | warm-up. This can recur when a new component joins. A zero risk scale triggers a separate equal-weight fallback.
4. Otherwise invert the sample SD of monthly z changes over the prior 120 slots. Normalize, cap any weight at 40% and repeatedly redistribute excess among uncapped inputs in proportion to raw weights. With only two active inputs use 50% each and mark the exception. Controls are equal weights and the ratio of long to short signal SD (120 / 36 slots, at least 24 recent readings). This adapts [Conference Board volatility normalization](https://www.conference-board.org/pdf_free/economics/bci/BCI-Handbook.pdf) to a signed score.
5. Review the quarterly means and monthly extremes for 2008, 2020 and 2022 only after scoring. No episode enters indicator selection or weighting. The B share measures live transforms using any B value. Separate calibration and risk flags identify historical exposure, even after direct B values roll off. The investment bars share the full group's weights. Missing inputs add no points.

The 2020 income check reflects [government relief payments](https://www.bea.gov/news/2020/personal-income-and-outlays-april-2020). The dashboard defaults to A + B for longer context. Choose A only for a first-print view. Spreadsheet controls apply to both. Browser changes apply to the currently selected group and history. A first reported month in January 2006 may reflect the reporting boundary.
