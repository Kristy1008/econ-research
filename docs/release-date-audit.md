# Historical audit of the earlier 82-column panel

> **Archived snapshot.** For the current 76-variable export, see the [active configuration](../config.yml) and [final date decisions](date-comparison.md). The counts and collector behavior below describe the earlier audit.

**Review date** 15 December 2026 · **Observation window** 15 December 2024 through 14 December 2026 · **US equity research**

The revised files contain **82 variables across 529 dates**, with 16,100 nonempty cells. Of 147 definitions, 41 are direct economic releases, 11 inherit dates from verified releases and 30 are daily observations or calculations. The other 65 are excluded. Missing values stay blank.

The local workbook `data/review/2026-12-15/Release_Date_Audit.xlsx` contains the full evidence log. Filter **All factors** by decision or use **Release evidence** to open the source for a specific print. **Stage corrections** records each changed mapping. **Period tests** covers all 36 previously undated series.

## What changed

| Series | Finding | Current treatment |
|---|---|---|
| `PERMIT` | The default often corresponds to a revised report. [Census publishes separate preliminary and revised schedules](https://www.census.gov/construction/bps/schedule.html). | 21 preliminary releases retained. Three months without a separate preliminary print stay blank. |
| `durable_mom` and `capex_mom` | The two default histories matched the full manufacturers’ report. The [Census advance and full calendars](https://www.census.gov/economic-indicators/calendar-listview-2025.html) differ. | 24 preliminary prints retained per series. `orders_mom` keeps the full report, the relevant release for total orders. |
| `DFF` | All 499 available Bloomberg dates and rates matched the [New York Fed effective-day data](https://markets.newyorkfed.org/api/rates/unsecured/effr/search.json?startDate=2024-12-12&endDate=2026-12-14). The [published rate covers the previous business day](https://www.newyorkfed.org/markets/reference-rates/effr). | Removed. A new mapping would need the actual publication calendar. |
| `citi_inflation_surprise_global`, `CitiInflation` | Each had 24 month-end stamps. No historical event record established first availability. | Removed pending evidence. The daily Citi economic surprise index remains. |
| `baa_spreads_monthly` | This local average has a month-end label and no publication of its own. | Removed from the release and daily observation panel. The daily input remains. |
| `DRSDCILM` | The configured ticker `USDEC&IL Index` measures C&I delinquency. The intended series measures loan demand. See the [Federal Reserve delinquency table](https://www.federalreserve.gov/releases/chargeoff/delallsa.htm). | The old mapping was already outside the export. It is now disabled for future pulls. |

The three preliminary mappings use `RELEASE_STAGE_OVERRIDE=P` on both Bloomberg requests. GDP retains its advance override `A`. Across the three corrected series, 69 preliminary records replaced later observations and 46 also changed value. The collector never moves a later value to an earlier day.

## How strong is the evidence?

Each of the 1,054 retained direct observations matched two Bloomberg views by date and value. Each date also matched an external source. The external comparison checks the release date only. It cannot independently certify every numerical vintage or the time when the value was available on a specific terminal.

| External evidence for direct releases | Observations | Interpretation |
|---|---:|---|
| Original publisher notice or dated release archive | 409 | Examples include [BLS](https://www.bls.gov/bls/news-release/home.htm), [BEA](https://www.bea.gov/news/archive), Dallas Fed and Labor Department releases. |
| Publisher issue date | 44 | [Federal Reserve G.17](https://www.federalreserve.gov/releases/g17/) issue dates for industrial production and capacity utilization. |
| Official release calendar | 194 | [Census](https://www.census.gov/economic-indicators/calendar-listview-2026.html) and [China NBS](https://www.stats.gov.cn/english/PressRelease/ReleaseCalendar/index.html). Schedules alone cannot prove the precise publication time. |
| Secondary histories or contemporaneous coverage | 407 | Economic calendars with reported results, including [MQL5](https://www.mql5.com/en/economic-calendar/united-states) and [ArabicTrader](https://www.arabictrader.com/en/economic-calendar/122/134920), plus contemporary reporting. These have lower assurance than original releases. |

The comparisons used programmatic matching of public archives and calendars with individual checks of discrepancies. The **Primary** count includes agency calendars and issue dates. The **Secondary** count identifies the remaining records. Source links appear in the local workbook. The two-year evidence snapshot does not automatically validate later dates.

- The [NFIB October 2025 survey](https://www.nfib.com/news/press-release/new-nfib-survey-small-business-optimism-takes-a-small-step-back-as-uncertainty-eases-in-october-3/) was published on November 11. Its original release resolves a conflicting secondary date.
- For the September 2025 ISM Services reading, [the contemporaneous PNC report](https://www.pnc.com/content/dam/pnc-com/pdf/aboutpnc/EconomicReports/EconomicUpdates/2025/PNC_EconomicUpdate_ISMServices_10032025.pdf) supports October 3.
- The [February 2026 China PMI report](https://www.stats.gov.cn/sj/zxfb/202603/t20260304_1962699.html) appeared at 09:30 Beijing time on March 4, which was March 3 in New York. The US panel keeps March 3. The date does not imply availability before the US close.
- The Bloomberg claims reference labels use Friday. The agency describes weeks ending Saturday. The comparison used the corresponding week and preserved each reported issue date, including the [Wednesday Thanksgiving-week release](https://www.dol.gov/sites/dolgov/files/OPA/newsreleases/ui-claims/20261732.pdf).
- Another 58 source records had multiple reference periods assigned to the same variable and release day. These were withheld. A joint release can be legitimate, but the wide panel has room for only one unambiguous value per variable and date.
- The 376 calculated release observations have verified input dates. Surprises require matching poll medians and at least five responses. This does not establish a historical poll cutoff. The claims average uses four consecutive weekly inputs.

## Why a date field can be misleading

The earlier collection used ordinary `PX_LAST` history for 36 mappings. The audit tested both historical `ACTUAL_RELEASE` with `ECO_RELEASE_DT` and a release-keyed history with `RELEASE_DATE_OVERRIDE=1`. Both event views were empty for all 36. A preliminary-stage retry also returned no dated prints. The 1,508 level observations remained on exactly the same dates with and without the release override.

On December 15, a reference query for `ECO_RELEASE_DT` returned a single current or upcoming date for 29 of those 36 securities. The other seven had no date in that snapshot. **The snapshot cannot date a security’s historical values.** Availability depends on the exact security, field, overrides, access and sample. These results do not establish that the agency lacks a calendar or that no alternate Bloomberg ticker exists.

For example, none of 104 `WALCL` observation dates coincided with an [H.4.1 issue date](https://www.federalreserve.gov/releases/h41/). All 23 comparable `CPIAUCSL` stamps differed from the related CPI announcement day. A related release is a useful lead, but it cannot establish that an index level is the original vintage. The code probes release histories for active economic candidates and holds them out until reviewed. Market and daily index mappings keep their observation convention.

## Factor inventory

The tables below cover every ID exactly once. Published daily observations and computed daily series have separate labels. A daily record can repeat an earlier reading or arrive after the trading cutoff. The [Citi US economic surprise methodology](https://www.privatebank.citibank.com/quadrant/v_2014_01_24.pdf#page=6) describes daily calculation. This does not supply a common cutoff for the other indices.

### Direct economic releases

| Variable | Bloomberg ticker | Frequency | Primary | Secondary | Total |
|---|---|---|---:|---:|---:|
| `BACTSAMFRBDAL` | `DFEDGBA Index` | Monthly | 24 | 0 | 24 |
| `CHICAGO` | `CHPMINDX Index` | Monthly | 0 | 24 | 24 |
| `CONF` | `CONCCONF Index` | Monthly | 0 | 24 | 24 |
| `EMPIRE` | `EMPRGBCI Index` | Monthly | 0 | 24 | 24 |
| `GACDFSA066MSFRBPHI` | `OUTFGAF Index` | Monthly | 0 | 24 | 24 |
| `NFIB` | `SBOITOTL Index` | Monthly | 6 | 18 | 24 |
| `china_headline_pmi` | `CPMINDX Index` | Monthly | 24 | 0 | 24 |
| `ism_manufacturing_pmi` | `NAPMPMI Index` | Monthly | 0 | 24 | 24 |
| `ism_orders` | `NAPMNEWO Index` | Monthly | 0 | 24 | 24 |
| `ism_services_pmi` | `NAPMNMI Index` | Monthly | 1 | 23 | 24 |
| `HOUST` | `NHSPSTOT Index` | Monthly | 18 | 0 | 18 |
| `HSN1F` | `NHSLTOT Index` | Monthly | 18 | 0 | 18 |
| `PERMIT` | `NHSPATOT Index` | Monthly | 21 | 0 | 21 |
| `TOTALSA` | `SAARTOTL Index` | Monthly | 0 | 24 | 24 |
| `real_pce_mom` | `PCE CHNC Index` | Monthly | 22 | 0 | 22 |
| `retail_mom` | `RSTAMOM Index` | Monthly | 24 | 0 | 24 |
| `CFNAI` | `CFNAI Index` | Monthly | 0 | 20 | 20 |
| `TCU` | `CPTICHNG Index` | Monthly | 22 | 0 | 22 |
| `capex_mom` | `CGNOXAI% Index` | Monthly | 24 | 0 | 24 |
| `construction_mom` | `CNSTTMOM Index` | Monthly | 18 | 0 | 18 |
| `durable_mom` | `DGNOCHNG Index` | Monthly | 24 | 0 | 24 |
| `gdp_advance` | `GDP CQOQ Index` | Quarterly | 7 | 0 | 7 |
| `ip_mom` | `IP CHNG Index` | Monthly | 22 | 0 | 22 |
| `orders_mom` | `TMNOCHNG Index` | Monthly | 24 | 0 | 24 |
| `CPILFESL` | `CPUPAXFE Index` | Monthly | 23 | 0 | 23 |
| `core_cpi_mom` | `CPUPXCHG Index` | Monthly | 22 | 0 | 22 |
| `core_cpi_yoy` | `CPI XYOY Index` | Monthly | 22 | 0 | 22 |
| `core_pce_mom` | `PCE CMOM Index` | Monthly | 22 | 0 | 22 |
| `core_pce_yoy` | `PCE CYOY Index` | Monthly | 22 | 0 | 22 |
| `cpi_mom` | `CPI CHNG Index` | Monthly | 22 | 0 | 22 |
| `cpi_yoy` | `CPI YOY Index` | Monthly | 22 | 0 | 22 |
| `pce_yoy` | `PCE DEFY Index` | Monthly | 22 | 0 | 22 |
| `AWHAETP` | `AWH TOTL Index` | Monthly | 22 | 0 | 22 |
| `CCSA` | `INJCSP Index` | Weekly | 7 | 89 | 96 |
| `CIVPART` | `PRUSTOT Index` | Monthly | 23 | 0 | 23 |
| `ICSA` | `INJCJC Index` | Weekly | 7 | 89 | 96 |
| `JTSJOR` | `JOLTOPEN Index` | Monthly | 22 | 0 | 22 |
| `JTSQUR` | `JOLTQUIS Index` | Monthly | 22 | 0 | 22 |
| `U6RATE` | `USUDMAER Index` | Monthly | 23 | 0 | 23 |
| `UNRATE` | `USURTOT Index` | Monthly | 23 | 0 | 23 |
| `payroll_change` | `NFP TCH Index` | Monthly | 22 | 0 | 22 |

### Release calculation (11)

| ID | Ticker or formula | Frequency | Values retained |
|---|---|---|---|
| `us_jobless_claims_sa_smoothed` | `ma4(ICSA)` | Weekly | 90 |
| `EvtCPI` | `surprise(cpi_mom)` | Monthly | 22 |
| `EvtClaims` | `surprise(ICSA)` | Weekly | 96 |
| `EvtCoreCPI` | `surprise(core_cpi_mom)` | Monthly | 22 |
| `EvtCorePCE` | `surprise(core_pce_mom)` | Monthly | 22 |
| `EvtGDP` | `surprise(gdp_advance)` | Quarterly | 7 |
| `EvtJoblessRate` | `surprise(UNRATE)` | Monthly | 23 |
| `EvtManufacturing` | `surprise(ism_manufacturing_pmi)` | Monthly | 24 |
| `EvtPayroll` | `surprise(payroll_change)` | Monthly | 22 |
| `EvtSales` | `surprise(retail_mom)` | Monthly | 24 |
| `EvtServices` | `surprise(ism_services_pmi)` | Monthly | 24 |

### Daily surprise index (10)

| ID | Ticker or formula | Frequency | Values retained |
|---|---|---|---|
| `BEGrowth` | `BCMPUSGR Index` | Daily | 521 |
| `BEInflation` | `BCMPUSIF Index` | Daily | 521 |
| `Bloomberg` | `ECSURPUS Index` | Daily | 428 |
| `Households` | `ECSUPEUS Index` | Daily | 428 |
| `Housing` | `ECSUHOUS Index` | Daily | 428 |
| `Industry` | `ECSUINUS Index` | Daily | 428 |
| `Labor` | `ECSULBUS Index` | Daily | 428 |
| `Retail` | `ECSURTUS Index` | Daily | 428 |
| `Surveys` | `ECSUSUUS Index` | Daily | 428 |
| `citi_economic_surprise_index_us` | `CESIUSD Index` | Daily | 513 |

### Daily market or risk (14)

| ID | Ticker or formula | Frequency | Values retained |
|---|---|---|---|
| `5y_5y_US_inflation_expectations` | `USGG5Y5Y Index` | Daily | 521 |
| `HY` | `LF98OAS Index` | Daily | 519 |
| `IG` | `LUACOAS Index` | Daily | 519 |
| `Y2` | `USGG2YR Index` | Daily | 519 |
| `baa_spread_daily` | `BICLB10Y Index` | Daily | 497 |
| `commercial_paper_spread` | `BICLUSSP Index` | Daily | 497 |
| `fed_fund_futures` | `FF1 Comdty` | Daily | 502 |
| `us_10_yr` | `USGG10YR Index` | Daily | 519 |
| `us_real_yield` | `USGGT10Y Index` | Daily | 519 |
| `bofa_flow` | `GFSIFLOW Index` | Daily | 521 |
| `bofa_liquidity_risk` | `GFSIRLIQ Index` | Daily | 521 |
| `global_financial_stress` | `GFSI Index` | Daily | 521 |
| `implied_vol_tsy` | `MOVE Index` | Daily | 498 |
| `vix` | `VIX Index` | Daily | 515 |

### Daily estimate (3)

| ID | Ticker or formula | Frequency | Values retained |
|---|---|---|---|
| `world_ebitda_ntm` | `MXWO Index / BEST_EBITDA / 1BF` | Daily | 521 |
| `world_eps_ntm` | `MXWO Index / BEST_EPS / 1BF` | Daily | 521 |
| `world_sales_ntm` | `MXWO Index / BEST_SALES / 1BF` | Daily | 521 |

### Daily estimate change (3)

| ID | Ticker or formula | Frequency | Values retained |
|---|---|---|---|
| `ebitda_12m_forward_exp_3m` | `change_3m(world_ebitda_ntm)` | Daily | 456 |
| `world_eps_forecast_3m_change` | `change_3m(world_eps_ntm)` | Daily | 456 |
| `world_sales_forecast_3m_change` | `change_3m(world_sales_ntm)` | Daily | 456 |

### Dropped from exports (4)

| ID | Ticker or formula | Frequency | Decision |
|---|---|---|---|
| `DFF` | `FEDL01 Index` | Daily | All 499 observations match the New York Fed effective dates and rates. The publication follows on the next business day. |
| `CitiInflation` | `CSIIUSD Index` | Monthly | All 24 readings are stamped at month-end. No Bloomberg event history confirms first availability. |
| `baa_spreads_monthly` | `monthly_mean(baa_spread_daily)` | Monthly | Local month-end mean. No independent release. Retain the daily spread for analysis. |
| `citi_inflation_surprise_global` | `CSIIGL Index` | Monthly | All 24 readings are stamped at month-end. No Bloomberg event history confirms first availability. |

### Period history only (35)

| ID | Ticker or formula | Frequency | Decision |
|---|---|---|---|
| `ism_inventories` | `NAPMINV Index` | Monthly | Historical event tests empty |
| `new_export_orders_chinese_pmi` | `CPMINEXO Index` | Monthly | Historical event tests empty |
| `DSPIC96` | `PIDSDCWT Index` | Monthly | Historical event tests empty |
| `PCEC96` | `PCE CONC Index` | Monthly | Historical event tests empty |
| `PSAVERT` | `PIDSDPS Index` | Monthly | Historical event tests empty |
| `RSAFS` | `RSTATOTL Index` | Monthly | Historical event tests empty |
| `personal_income` | `PITL Index` | Monthly | Historical event tests empty |
| `AMTMNO` | `TMNOTOT Index` | Monthly | Historical event tests empty |
| `DGORDER` | `DGNOTOT Index` | Monthly | Historical event tests empty |
| `HTRUCKSSAAR` | `USASHVTK Index` | Monthly | Historical event tests empty |
| `INDPRO` | `IP Index` | Monthly | Historical event tests empty |
| `IPMAN` | `IPMG Index` | Monthly | Historical event tests empty |
| `IPUTIL` | `IPMUUTIL Index` | Monthly | Historical event tests empty |
| `TTLCONS` | `CNSTTOTA Index` | Monthly | Historical event tests empty |
| `AHETPI` | `USHE TOT Index` | Monthly | Historical event tests empty |
| `CORESTICKM159SFRBATL` | `SCPICS12 Index` | Monthly | Historical event tests empty |
| `CPIAUCSL` | `CPI INDX Index` | Monthly | Historical event tests empty |
| `PCEPI` | `PCE DEF Index` | Monthly | Historical event tests empty |
| `PCEPILFE` | `PCE CORE Index` | Monthly | Historical event tests empty |
| `PCETRIM12M159SFRBDAL` | `MPCEPCEY Index` | Monthly | Historical event tests empty |
| `PPIACO` | `PCAC Index` | Monthly | Historical event tests empty |
| `COVEMP` | `INJCCEMP Index` | Weekly | Historical event tests empty |
| `IURSA` | `INJCRATE Index` | Weekly | Historical event tests empty |
| `PAYEMS` | `NFP T Index` | Monthly | Historical event tests empty |
| `TEMPHELPS` | `USESTEMP Index` | Monthly | Historical event tests empty |
| `BUSLOANS` | `ALCBC&IL Index` | Weekly | Historical event tests empty |
| `CLSACBW027SBOG` | `ALCBLLCN Index` | Weekly | Historical event tests empty |
| `DPSACBW027SBOG` | `ALCLDEPO Index` | Weekly | Historical event tests empty |
| `DRCCLACBS` | `USDECRED Index` | Quarterly | Historical event tests empty |
| `M2SL` | `M2 Index` | Monthly | Historical event tests empty |
| `REALLN` | `ALCBRLES Index` | Weekly | Historical event tests empty |
| `TOTLL` | `ALCBLOAN Index` | Weekly | Historical event tests empty |
| `WALCL` | `FARBAST Index` | Weekly | Historical event tests empty |
| `WRESBAL` | `FARBRBFB Index` | Weekly | Historical event tests empty |
| `us_credit_standards` | `SLDETIGT Index` | Monthly | Historical event tests empty |

### Wrong mapping (1)

| ID | Ticker or formula | Frequency | Decision |
|---|---|---|---|
| `DRSDCILM` | `USDEC&IL Index` | Quarterly | USDEC&IL is a delinquency rate for commercial and industrial loans. The intended factor measures demand. The mapping is disabled. |

### Missing input dates (2)

| ID | Ticker or formula | Frequency | Decision |
|---|---|---|---|
| `ism_neworders_over_inventories` | `ratio(ism_orders, ism_inventories)` | Monthly | At least one required input has no verified history. No proxy dates. |
| `us_real_personal_income` | `deflate(personal_income, PCEPI)` | Monthly | At least one required input has no verified history. No proxy dates. |

### No mapping (23)

No data was requested for these open definitions.

| ID | Intended series |
|---|---|
| `MSACSR` | New home months of supply |
| `RRSFS` | Real retail sales |
| `W875RX1` | Real personal income excluding transfers |
| `ebitda_momentum_world` | Global EBITDA momentum |
| `CMRMTSPL` | Real manufacturing and trade sales |
| `ISRATIO` | Business inventories to sales |
| `NEWORDER` | Core capital goods new orders |
| `RAILFRTCARLOADSD11` | Rail freight carloads |
| `TRFVOLUSM227SFWA` | Vehicle miles traveled |
| `TSIFRGHT` | Freight transportation index |
| `cycle_indicator_us` | US cycle indicator |
| `ECIWAG` | Employment cost index wages |
| `GASREGW` | Retail gasoline price |
| `MEDCPIM158SFRBCLE` | Median CPI |
| `AWHMAN` | Manufacturing weekly hours |
| `JTSLDR` | Layoffs rate |
| `trmi_equity_global_corporate_fundamentals_news` | TRMI equity global corporate fundamentals news |
| `trmi_equity_global_corporate_fundamentals_social` | TRMI equity global corporate fundamentals social |
| `trmi_equity_global_emotion_news` | TRMI equity global emotion news |
| `trmi_equity_global_uncertainty_news` | TRMI equity global uncertainty news |
| `trmi_us_emotion_social` | TRMI US emotion social |
| `us_eq_sentiment` | US equity sentiment |
| `TOTALSL` | Consumer credit |
