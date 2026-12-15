# Are the historical dates release dates?

[Current export](../README.md) · [Active configuration](../config.yml) · [Earlier audit](release-date-audit.md)

**Review window** 15 December 2024 through 14 December 2026. The unit of comparison is one nonempty value for one reference period. All calendar dates are expressed in New York time. This check concerns dates, irrespective of whether the Bloomberg value agrees with the first print.

## Current decision

The collector applies the one-day test to **each observation** without requiring a minimum match rate. Of the 40 review items defined below, 8 have some qualifying rows. The other 32 are absent from the active configuration. The 41 dual-checked releases and 27 daily observations were reviewed separately.

| Variable | Bloomberg dates | Kept | Excluded | Date assigned |
|---|---|---:|---:|---|
| WALCL | Wednesday | 98 | 6 | Fed H.4.1 issue |
| WRESBAL | Wednesday | 98 | 6 | Fed H.4.1 issue |
| new_export_orders_chinese_pmi | Month end | 22 | 2 | China NBS announcement in New York time |
| ism_inventories | Month end | 13 | 11 | ISM manufacturing report |
| PAYEMS | Month end | 1 | 23 | [1 August 2025](https://www.bls.gov/news.release/archives/empsit_08012025.htm) |
| TEMPHELPS | Month end | 1 | 23 | 1 August 2025 |
| AHETPI | Month end | 1 | 23 | 1 August 2025 |
| DFF | Effective business day | 386 | 113 | Next New York Fed business day, only if one calendar day later |

The first seven rows contribute 234 observations. DFF contributes 386 more. The [NY Fed publication policy](https://www.newyorkfed.org/markets/reference-rates/additional-information-about-reference-rates) specifies the following business day. Dates were reconstructed using the [official effective-day history](https://markets.newyorkfed.org/api/rates/unsecured/effr/search.json?startDate=2024-12-12&endDate=2026-12-14) and [holiday calendar](https://www.newyorkfed.org/aboutthefed/holiday_schedule). This is calendar evidence. Individual posting timestamps were not measured. Friday-to-Monday observations fail the tolerance.

**Vintage warning.** Five of the 13 qualifying ISM inventory values differed from the original tables. The three labor levels have only one accepted month each and no independent first-print value check. The filter retains the Bloomberg value when its date qualifies. These levels should not be interpreted as a point-in-time backtest dataset.

## Findings for the 35 economic series

Of 1,500 observations across 35 correctly mapped economic series, **234** were within one calendar day, **1,249** were more than one day apart and **17** had insufficient timing evidence. **No series passed on every row**. Only one row had exactly the same date in New York. It was a Chinese release after the US close. The three closest series account for 218 of the 234 matches.

| Series | Within one day | Exceptions | Evidence |
|---|---:|---:|---|
| WALCL, WRESBAL | 98 of 104 each | 6 each | The [Fed H.4.1](https://www.federalreserve.gov/releases/h41/) generally appears at 16:30 ET. The [24 December 2025 reference period](https://www.federalreserve.gov/releases/h41/20251229/) appeared on 29 December. |
| new_export_orders_chinese_pmi | 22 of 24 | 2 | The [January 2025 release](https://www.stats.gov.cn/sj/zxfb/202501/t20250127_1958493.html) appeared on 26 January ET. The [February 2026 release](https://www.stats.gov.cn/sj/zxfbhjd/202603/t20260304_1962699.html) appeared on 3 March ET. |

The tolerance test is `abs(evidence_date_ET - Bloomberg_date) <= 1` in calendar days. A gap of −5 fails. A one-sided comparison would incorrectly count every negative gap. This tolerance measures proximity. It cannot authorize a trade before publication. The collector uses exact dates when both Bloomberg histories confirm them.

## Evidence by variable

Positive lags indicate publication or supporting evidence **after** the Bloomberg row. Negative lags indicate earlier evidence. Open rows are excluded from the lag range. Each link gives one sample of the source type used for that series. A zero in the Within column means the variable is excluded. All seven positive counts enter the export only for those specific periods.

| Variable | Bloomberg security | Rows | Within ±1 | Outside ±1 | Open | Lag in days | Sample evidence |
|---|---|---:|---:|---:|---:|---|---|
| `WALCL` | `FARBAST Index` | 104 | 98 | 6 | 0 | 1 to 5 | [Federal Reserve H.4.1](https://www.federalreserve.gov/releases/h41/20241219/) |
| `WRESBAL` | `FARBRBFB Index` | 104 | 98 | 6 | 0 | 1 to 5 | [Federal Reserve H.4.1](https://www.federalreserve.gov/releases/h41/20241219/) |
| `new_export_orders_chinese_pmi` | `CPMINEXO Index` | 24 | 22 | 2 | 0 | -5 to 3 | [China NBS](https://www.stats.gov.cn/sj/zxfb/202412/t20241231_1958118.html) |
| `ism_inventories` | `NAPMINV Index` | 24 | 13 | 11 | 0 | 1 to 5 | [ISM manufacturing](https://www.prnewswire.com/news-releases/manufacturing-pmi-at-49-3-december-2024-manufacturing-ism-report-on-business-302341381.html) |
| `AHETPI` | `USHE TOT Index` | 24 | 1 | 23 | 0 | 1 to 51 | [BLS employment report](https://www.bls.gov/news.release/archives/empsit_01102025.htm) |
| `PAYEMS` | `NFP T Index` | 24 | 1 | 23 | 0 | 1 to 51 | [BLS employment report](https://www.bls.gov/news.release/archives/empsit_01102025.htm) |
| `TEMPHELPS` | `USESTEMP Index` | 24 | 1 | 23 | 0 | 1 to 51 | [BLS employment report](https://www.bls.gov/news.release/archives/empsit_01102025.htm) |
| `CORESTICKM159SFRBATL` | `SCPICS12 Index` | 24 | 0 | 23 | 1 | 10 to 24 | [Atlanta Fed sticky CPI underlying calendar](https://www.bls.gov/news.release/archives/cpi_01152025.htm) |
| `DSPIC96` | `PIDSDCWT Index` | 23 | 0 | 23 | 0 | 25 to 83 | [BEA income and outlays](https://www.bea.gov/news/2025/personal-income-and-outlays-december-2024) |
| `PCEC96` | `PCE CONC Index` | 23 | 0 | 23 | 0 | 25 to 83 | [BEA income and outlays](https://www.bea.gov/news/2025/personal-income-and-outlays-december-2024) |
| `PCEPI` | `PCE DEF Index` | 23 | 0 | 23 | 0 | 25 to 83 | [BEA income and outlays](https://www.bea.gov/news/2025/personal-income-and-outlays-december-2024) |
| `PCEPILFE` | `PCE CORE Index` | 23 | 0 | 23 | 0 | 25 to 83 | [BEA income and outlays](https://www.bea.gov/news/2025/personal-income-and-outlays-december-2024) |
| `PSAVERT` | `PIDSDPS Index` | 23 | 0 | 23 | 0 | 25 to 83 | [BEA income and outlays](https://www.bea.gov/news/2025/personal-income-and-outlays-december-2024) |
| `personal_income` | `PITL Index` | 23 | 0 | 23 | 0 | 25 to 83 | [BEA income and outlays](https://www.bea.gov/news/2025/personal-income-and-outlays-december-2024) |
| `HTRUCKSSAAR` | `USASHVTK Index` | 24 | 0 | 22 | 2 | 2 to 31 | [BEA motor vehicles archive](https://alfred.stlouisfed.org/release?rd=2025-01-31&rid=93) |
| `CPIAUCSL` | `CPI INDX Index` | 23 | 0 | 23 | 0 | 10 to 24 | [BLS consumer prices](https://www.bls.gov/news.release/archives/cpi_01152025.htm) |
| `PPIACO` | `PCAC Index` | 23 | 0 | 23 | 0 | 10 to 75 | [BLS producer prices](https://www.bls.gov/news.release/archives/ppi_01142025.htm) |
| `PCETRIM12M159SFRBDAL` | `MPCEPCEY Index` | 23 | 0 | 23 | 0 | 25 to 83 | [Dallas Fed trimmed PCE underlying calendar](https://www.bea.gov/news/2025/personal-income-and-outlays-december-2024) |
| `DRCCLACBS` | `USDECRED Index` | 8 | 0 | 8 | 0 | 49 to 62 | [Fed loan delinquencies archive](https://alfred.stlouisfed.org/release?rd=2025-02-18&rid=231) |
| `INDPRO` | `IP Index` | 23 | 0 | 23 | 0 | 14 to 64 | [Federal Reserve G.17](https://www.federalreserve.gov/releases/g17/20250117/) |
| `IPMAN` | `IPMG Index` | 23 | 0 | 23 | 0 | 14 to 64 | [Federal Reserve G.17](https://www.federalreserve.gov/releases/g17/20250117/) |
| `IPUTIL` | `IPMUUTIL Index` | 23 | 0 | 23 | 0 | 14 to 64 | [Federal Reserve G.17](https://www.federalreserve.gov/releases/g17/20250117/) |
| `M2SL` | `M2 Index` | 23 | 0 | 23 | 0 | 22 to 28 | [Federal Reserve H.6](https://www.federalreserve.gov/releases/h6/20250128/) |
| `BUSLOANS` | `ALCBC&IL Index` | 103 | 0 | 103 | 0 | 8 to 12 | [Federal Reserve H.8](https://www.federalreserve.gov/releases/h8/20241227/) |
| `CLSACBW027SBOG` | `ALCBLLCN Index` | 103 | 0 | 103 | 0 | 8 to 12 | [Federal Reserve H.8](https://www.federalreserve.gov/releases/h8/20241227/) |
| `DPSACBW027SBOG` | `ALCLDEPO Index` | 103 | 0 | 103 | 0 | 8 to 12 | [Federal Reserve H.8](https://www.federalreserve.gov/releases/h8/20241227/) |
| `REALLN` | `ALCBRLES Index` | 103 | 0 | 103 | 0 | 8 to 12 | [Federal Reserve H.8](https://www.federalreserve.gov/releases/h8/20241227/) |
| `TOTLL` | `ALCBLOAN Index` | 103 | 0 | 103 | 0 | 8 to 12 | [Federal Reserve H.8](https://www.federalreserve.gov/releases/h8/20241227/) |
| `us_credit_standards` | `SLDETIGT Index` | 8 | 0 | 8 | 0 | 2 to 12 | [Federal Reserve SLOOS](https://www.federalreserve.gov/data/sloos/sloos-202501-table-1.htm) |
| `AMTMNO` | `TMNOTOT Index` | 23 | 0 | 23 | 0 | 32 to 79 | [US Census Bureau calendar](https://www.census.gov/economic-indicators/calendar-listview-2025.html) |
| `DGORDER` | `DGNOTOT Index` | 23 | 0 | 23 | 0 | 24 to 57 | [US Census Bureau calendar](https://www.census.gov/economic-indicators/calendar-listview-2025.html) |
| `RSAFS` | `RSTATOTL Index` | 23 | 0 | 23 | 0 | 14 to 56 | [US Census Bureau calendar](https://www.census.gov/economic-indicators/calendar-listview-2025.html) |
| `TTLCONS` | `CNSTTOTA Index` | 23 | 0 | 23 | 0 | 31 to 113 | [US Census Bureau calendar](https://www.census.gov/economic-indicators/calendar-listview-2025.html) |
| `COVEMP` | `INJCCEMP Index` | 100 | 0 | 93 | 7 | 19 to 20 | [US Labor weekly claims archive](https://alfred.stlouisfed.org/release?rd=2025-01-08&rid=180) |
| `IURSA` | `INJCRATE Index` | 102 | 0 | 95 | 7 | 12 to 13 | [US Labor weekly claims archive](https://alfred.stlouisfed.org/release?rd=2025-01-02&rid=180) |

### Evidence strength

| Evidence | Rows | What the comparison establishes |
|---|---:|---|
| Dated publisher table | 955 | A release document for the period and a numerical comparison. |
| Dated publisher issue | 172 | A dated report covers the reference period. |
| Agency calendar | 92 | A listed date for the corresponding report. |
| Public release archive | 218 | Earliest reviewed issue listing the period as the latest observation. An archive can lag initial availability. |
| Linked release schedule | 46 | Underlying CPI or PCE date only. The regional Fed posting time is unconfirmed. |
| No dated issue | 17 | Seven rows each for COVEMP and IURSA, two for HTRUCKSSAAR and one for CORESTICKM159SFRBATL. See the [Labor Department suspension notice](https://www.dol.gov/sites/dolgov/files/OPA/newsreleases/ui-claims/20251509.pdf#page=1) and [BLS revised calendar](https://www.bls.gov/bls/2025-lapse-revised-release-dates.htm). |

The comparison using related indicators specified a peer for 21 of 23 series. PPIACO and HTRUCKSSAAR had no peer in that list. Among 489 rows for the 21 series, 454 matched a verified peer for the same month. Those dates agreed with the evidence dates. The remaining 35 rows lacked a matched peer. Peer dates never populate missing release dates.

A current history can contain revisions. Of the 955 numerical comparisons, 260 agreed within the published precision and 695 differed. Rounding, seasonal adjustment, rebasing and differences in definition can also matter. The other 545 values were not tested. The date rule operates independently of this value comparison.

## Reconciling the scope

The historical list of 38 securities contains the 35 series above, one unrelated security and two monthly Citi indices. Adding DFF and the local Baa monthly calculation accounts for 40 review items. The two dependent economic calculations are shown separately so the count is transparent. They have no direct Bloomberg security of their own.

| Variable | Security or input | Classification | Reason |
|---|---|---|---|
| `DRSDCILM` | USDEC&IL Index | Wrong mapping | The security describes C&I loan delinquency. The research definition is loan demand. |
| `CitiInflation` | CSIIUSD Index | Unknown | 24 month-end labels. No issuer history confirming first availability. |
| `citi_inflation_surprise_global` | CSIIGL Index | Unknown | 24 month-end labels. No issuer history confirming first availability. |
| `DFF` | FEDL01 Index | Effective date | 499 observations match New York Fed effective dates. Publication follows on the next business day. |
| `baa_spreads_monthly` | Local average | No publication | An average computed from daily spreads has no independent release. |
| `ism_neworders_over_inventories` | Local ratio | Missing input date | Inventory levels have no matching Bloomberg release history. |
| `us_real_personal_income` | Local deflation | Missing input dates | Neither personal income nor the PCE price level has a verified Bloomberg date here. |

The [New York Fed](https://www.newyorkfed.org/markets/reference-rates/effr) publishes the prior business day's rate. A business day may span multiple calendar days. The [Fed delinquency table](https://www.federalreserve.gov/releases/chargeoff/delallsa.htm) identifies the distinction between delinquency and loan demand.

The review uses public notices and archives as evidence. No external values replace Bloomberg data. The private row-level evidence and exports remain under the local data directory.

## Maintaining the calendar

[issuer_dates.csv](../issuer_dates.csv) contains public dates and evidence links only. A line records the report, exact Bloomberg tickers separated by `|`, reference label, New York release date and supporting URL. Multiple tickers share a line only for the same report and period. The file also records rejected dates so that holiday exceptions can be inspected. Its coverage is the reviewed two-year period. Unlisted periods cannot enter this group.

When extending coverage, verify the specific issue and reference period against the publisher, convert the announcement to the New York calendar day, append the line and run the collector. Include delayed issues even when they will fail. Never substitute a fixed lag or a neighboring release. For EFFR, verify the official effective date and next publication business day. The script reports the last date available for each group. Ordinary daily and dual-checked Bloomberg streams continue to update beyond this calendar.
