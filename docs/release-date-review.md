# Bloomberg release date review

[Download the Excel checklist](https://github.com/Kristy1008/econ-research/raw/refs/heads/main/docs/Release_Date_Review.xlsx) · [Configuration](../config.yml) · [Collector](../pull_data.py) · [Series directory](../README.md#series-directory)

> **Historical review.** See the [December 15 release date audit](release-date-audit.md) for the previous 82-column snapshot. The [current date decisions](date-comparison.md) cover the new export.

## Original scope

**147 variables · 86 in the export schema · 61 held out**

Review prepared December 14, 2026 for the [collector and configuration at bfa82e7](https://github.com/Kristy1008/econ-research/tree/bfa82e7c0c4a8f57c8d22eca8aa3d3cc73ba8abc).

Start with **DFF** and the **two Citi inflation indices**. They appear in the exports, but their observation dates alone cannot establish when a strategy could use them. Next, check the 36 economic series with reference periods, the two calculations that depend on them and the 23 unmapped names.

Save a working copy under `data/review/` and open the **Review** sheet. Filter by **Date status**, **Frequency** or **Decision**. Every decision starts as **Open**, including rows that passed the collector checks. Choose **Confirmed** when the evidence supports the definition and date rule, **Follow up** for an open question, or **Blocked** for missing access, history or mapping. Record the evidence and any proposed correction in your copy. The workbook does not change the collector.

## Coverage by date rule

| Group | IDs | Frequency | How the collector dates a value | Exported |
|---|---:|---|---|---|
| [Daily rate with a publication lag](#daily-rate-with-a-publication-lag) | 1 | 1 daily | Bloomberg observation | Yes |
| [Monthly inflation surprise indices](#monthly-inflation-surprise-indices) | 2 | 2 monthly | Monthly observation | Yes |
| [Economic series with unverified release dates](#economic-series-with-unverified-release-dates) | 36 | 9 weekly, 24 monthly, 3 quarterly | Reference period only | No |
| [Calculations awaiting input dates](#calculations-awaiting-input-dates) | 2 | 2 monthly | Held for input dates | No |
| [Missing definitions and tickers](#missing-definitions-and-tickers) | 23 | 23 unknown | Unknown | No |
| [Daily surprise indices](#daily-surprise-indices) | 10 | 10 daily | Index observation | Yes |
| [Daily market and risk series](#daily-market-and-risk-series) | 14 | 14 daily | Market or index observation | Yes |
| [Daily forward estimates](#daily-forward-estimates) | 3 | 3 daily | Estimate observation | Yes |
| [Three-month estimate changes](#three-month-estimate-changes) | 3 | 3 daily | Latest estimate observation | Yes |
| [Monthly Baa average](#monthly-baa-average) | 1 | 1 monthly | Calendar month-end | Yes |
| [Direct economic releases](#direct-economic-releases) | 41 | 2 weekly, 38 monthly, 1 quarterly | Verified release date | Yes |
| [Calculations using verified releases](#calculations-using-verified-releases) | 11 | 2 weekly, 8 monthly, 1 quarterly | Latest verified input date | Yes |

**How to read the counts.** The 86 columns cover 41 direct releases, 11 release calculations, 31 daily observations or calculations and three monthly observations or calculations. An empty cell means the collector has no eligible value for that date. A missing field or a failed match can also cause a gap.

**Three examples of different timing.** `CESIUSD Index` is [calculated daily by Citi](https://www.privatebank.citibank.com/quadrant/v_2014_01_24.pdf#page=6). `CSIIGL Index` and `CSIIUSD Index` carry monthly stamps in the reviewed Bloomberg histories. `EvtCPI` is a local surprise calculation that appears only on a qualifying CPI announcement date.

## Verification procedure

1. **Confirm the series.** Match the security, field, unit, geography, adjustment, transformation, source and release stage. The descriptions below identify the intended series. Record any discrepancy with the Bloomberg security description.
2. **Check dates and vintages.** Compare the reference period, original announcement, time zone and first available value in an archived report. Try one ordinary period and one holiday, revision or month-end case. For example, the [BLS release for November 2024](https://www.bls.gov/news.release/archives/cpi_12112024.htm) was issued on December 11. The reference month and the publication date answer different questions.
3. **Reconcile Bloomberg histories.** For a direct release, compare `ACTUAL_RELEASE` and `ECO_RELEASE_DT` by period with `ACTUAL_RELEASE` from the history using `RELEASE_DATE_OVERRIDE=1`. Require an unambiguous match on date and value. For advance GDP, keep `RELEASE_STAGE_OVERRIDE=A` on both requests. For a surprise, also compare `BN_SURVEY_MEDIAN` and verify `BN_SURVEY_NUMBER_OBSERVATIONS` on the period history. Matching medians alone cannot establish when a poll closed.
4. **Check first availability.** For daily prices and indices, identify the fixing time or update cutoff relative to the strategy decision. For period levels, verify both the issue date and the historical vintage. A related calendar is an investigative lead only. Avoid using a revised level at an earlier date.
5. **Record the result.** In the workbook, keep the collector classification separate from your decision. Save a source link, the checked period, the first available date and time zone, and a correction if needed. Mark unresolved cases for follow-up. Keep terminal extracts and internal notes in your local copy.

The tables below show the date rule for each group. **Exported** means the series is eligible for a column in the wide Parquet file. It does not guarantee full history, a timestamp or availability at the trading cutoff. For an unmapped ID, even the frequency remains open. All formula inputs refer to variable IDs in the same configuration. The workbook also lists each requested field and override. Market and index series use `PX_LAST` by default.

## Daily rate with a publication lag

**1 variable · Bloomberg observation · Exported**

The [New York Fed](https://www.newyorkfed.org/markets/reference-rates/effr) publishes the rate for the prior business day at approximately 9 a.m. ET. Check the alignment before applying a lag.

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `DFF` | Federal funds effective rate | Daily | `FEDL01 Index` | Compare the Bloomberg row date with the effective day and the next publication day across a weekend. Apply the lag only once. |

[Back to coverage](#coverage-by-date-rule)

## Monthly inflation surprise indices

**2 variables · Monthly observation · Exported**

Both Citi histories carry month-end stamps in the reviewed sample. The actual publication dates are unverified. Confirm first availability before trading on a month-end signal.

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `citi_inflation_surprise_global` | Citi global inflation surprise index | Monthly | `CSIIGL Index` | Compare the global index month-end stamp with its first visible date. Check for a separate daily history for the same definition. |
| `CitiInflation` | Citi US inflation surprise index | Monthly | `CSIIUSD Index` | Confirm the US inflation index and the first available date after a weekend month-end. Check for a distinct daily series. |

[Back to coverage](#coverage-by-date-rule)

## Economic series with unverified release dates

**36 variables · Reference period only · Held out**

These series have weekly, monthly or quarterly periods. The current `PX_LAST` request supplies levels by period. Twenty series have a related calendar to investigate. The other 16 have no linked calendar in this configuration. A related calendar is only a lead for checking an archive. Confirm the original value, date and vintage for the exact field.

### Business Surveys · Period only

| Variable ID | Intended series | Frequency | Bloomberg security | Related calendar | Manual check |
|---|---|---|---|---|---|
| `ism_inventories` | ISM manufacturing inventories | Monthly | `NAPMINV Index` | `ism_manufacturing_pmi` | Check the manufacturing inventories component against the first report. Verify whether it was available alongside new orders. |
| `new_export_orders_chinese_pmi` | China official manufacturing PMI new export orders SA | Monthly | `CPMINEXO Index` | `china_headline_pmi` | Find the official new export orders component in the original manufacturing report. Verify its own first print, adjustment and time zone. |

### Consumption and Housing · Period only

| Variable ID | Intended series | Frequency | Bloomberg security | Related calendar | Manual check |
|---|---|---|---|---|---|
| `DSPIC96` | Real disposable personal income | Monthly | `PIDSDCWT Index` | `pce_yoy` | Verify real disposable income, annualization and the base year in the original release. |
| `PCEC96` | Real personal consumption | Monthly | `PCE CONC Index` | `real_pce_mom` | Match the real spending level, chain-dollar basis and first vintage to the original BEA report. |
| `personal_income` | US personal income SAAR | Monthly | `PITL Index` | `pce_yoy` | Verify nominal personal income at an annual rate in the original BEA release, with the release date and vintage. |
| `PSAVERT` | Personal saving rate | Monthly | `PIDSDPS Index` | `pce_yoy` | Find the first personal saving rate for the month and check for changes in later BEA vintages. |
| `RSAFS` | Retail and food services sales | Monthly | `RSTATOTL Index` | `retail_mom` | Check the retail sales level, scope and advance versus revised stage. Match the publication of the level. |

### Growth and Activity · Period only

| Variable ID | Intended series | Frequency | Bloomberg security | Related calendar | Manual check |
|---|---|---|---|---|---|
| `AMTMNO` | Manufacturers new orders | Monthly | `TMNOTOT Index` | `orders_mom` | Check the manufacturers’ orders level and full report date against the original Census release. |
| `DGORDER` | Durable goods new orders | Monthly | `DGNOTOT Index` | `durable_mom` | Determine which orders report first published this level and check revisions between the advance and full releases. |
| `HTRUCKSSAAR` | Heavy truck sales | Monthly | `USASHVTK Index` | — | Confirm the truck class, annualization, data provider and first publication date. |
| `INDPRO` | Industrial production | Monthly | `IP Index` | `ip_mom` | Verify the production index level and base year against the original G.17 issue. |
| `IPMAN` | Manufacturing output | Monthly | `IPMG Index` | `ip_mom` | Match manufacturing coverage, index base and original G.17 publication date. |
| `IPUTIL` | Utilities output | Monthly | `IPMUUTIL Index` | `ip_mom` | Verify the utilities component in the original G.17 issue and check its initial index level. |
| `TTLCONS` | Construction spending | Monthly | `CNSTTOTA Index` | `construction_mom` | Find total construction spending in the original issue. Check annualization and whether the level was revised. |

### Inflation · Period only

| Variable ID | Intended series | Frequency | Bloomberg security | Related calendar | Manual check |
|---|---|---|---|---|---|
| `AHETPI` | Average hourly earnings | Monthly | `USHE TOT Index` | `payroll_change` | Verify hourly earnings coverage, worker group and units against the original payroll report. |
| `CORESTICKM159SFRBATL` | Sticky core CPI | Monthly | `SCPICS12 Index` | — | Confirm the Atlanta Fed core sticky-price measure, transformation and update time after CPI. |
| `CPIAUCSL` | Headline CPI | Monthly | `CPI INDX Index` | `cpi_yoy` | Verify that the Bloomberg level has the intended seasonal basis. Check the archived index level and original CPI issue date. |
| `PCEPI` | Headline PCE prices | Monthly | `PCE DEF Index` | `pce_yoy` | Verify the headline price index, chain base and first BEA vintage. Check publication separately from the growth rate. |
| `PCEPILFE` | Core PCE prices | Monthly | `PCE CORE Index` | `core_pce_yoy` | Match the core index level, exclusions and chain base to the initial BEA publication. |
| `PCETRIM12M159SFRBDAL` | Trimmed-mean PCE inflation | Monthly | `MPCEPCEY Index` | — | Confirm the Dallas Fed trimmed-mean PCE horizon and the first publication time after the BEA report. |
| `PPIACO` | Producer prices all commodities | Monthly | `PCAC Index` | — | Verify the all-commodities basket, adjustment and the original producer price release. |

### Labor · Period only

| Variable ID | Intended series | Frequency | Bloomberg security | Related calendar | Manual check |
|---|---|---|---|---|---|
| `COVEMP` | Covered employment | Weekly | `INJCCEMP Index` | — | Check the period and revision schedule for covered employment. Identify the report in which the denominator first appears. |
| `IURSA` | Insured unemployment rate | Weekly | `INJCRATE Index` | `ICSA` | Verify the insured unemployment week in the claims report. Check whether it differs from the initial claims week. |
| `PAYEMS` | Nonfarm payrolls | Monthly | `NFP T Index` | `payroll_change` | Compare the payroll level with the original establishment survey. Check benchmark revisions before using the historical level. |
| `TEMPHELPS` | Temporary help employment | Monthly | `USESTEMP Index` | `payroll_change` | Match the temporary help industry line and initial employment level in the original payroll report. |

### Rates and Credit · Period only

| Variable ID | Intended series | Frequency | Bloomberg security | Related calendar | Manual check |
|---|---|---|---|---|---|
| `BUSLOANS` | Commercial and industrial loans | Weekly | `ALCBC&IL Index` | — | Locate the commercial and industrial loans line in H.8. Check the weekly date and the original vintage. |
| `CLSACBW027SBOG` | Bank consumer loans | Weekly | `ALCBLLCN Index` | — | Match the consumer loans category and bank universe to the original H.8 release. |
| `DPSACBW027SBOG` | Bank deposits | Weekly | `ALCLDEPO Index` | — | Verify the deposit scope, adjustment and date the H.8 balance was published. |
| `DRCCLACBS` | Credit card delinquency rate | Quarterly | `USDECRED Index` | — | Verify the credit card delinquency rate, bank population and release lag after quarter-end. |
| `DRSDCILM` | Demand for business loans | Quarterly | `USDEC&IL Index` | — | Confirm that the mapped series measures loan demand. Verify the respondent group, sign and quarterly publication. |
| `M2SL` | M2 money stock | Monthly | `M2 Index` | — | Identify the adjusted M2 level, first published vintage and issue date for the reference month. |
| `REALLN` | Bank real estate loans | Weekly | `ALCBRLES Index` | — | Match real estate loan coverage, adjustment and weekly period to the H.8 publication. |
| `TOTLL` | Bank loans and leases | Weekly | `ALCBLOAN Index` | — | Check the H.8 total loans and leases line, bank universe and adjustment. Map the weekly balance to its publication date. |
| `us_credit_standards` | Domestic banks tightening large and medium C&I loan standards | Quarterly | `SLDETIGT Index` | — | Identify the bank group, loan size and net tightening measure. Match the survey quarter to the published SLOOS report. |
| `WALCL` | Fed balance sheet | Weekly | `FARBAST Index` | — | Find total assets in the dated H.4.1 issue. Distinguish the balance sheet observation day from the issue date. |
| `WRESBAL` | Bank reserves | Weekly | `FARBRBFB Index` | — | Identify the reserve balance line and check whether it is a weekly average or a point-in-time level. Confirm the H.4.1 date. |

[Back to coverage](#coverage-by-date-rule)

## Calculations awaiting input dates

**2 variables · Held for input dates · Held out**

Check each input against its original release. The latest required input sets the earliest possible calculation date.

| Variable ID | Intended series | Frequency | Formula | Manual check |
|---|---|---|---|---|
| `ism_neworders_over_inventories` | ISM manufacturing new orders divided by inventories | Monthly | `ratio(ism_orders, ism_inventories)` | Match orders and inventories for the same report month. Obtain a verified inventories print before using the ratio. |
| `us_real_personal_income` | US real personal income SAAR | Monthly | `deflate(personal_income, PCEPI)` | Match nominal income and headline PCE prices by period, vintage and base. Verify both release dates and use the later one. |

[Back to coverage](#coverage-by-date-rule)

## Missing definitions and tickers

**23 variables · Unknown · Held out**

No Bloomberg request is made for these names. Verify the definition, provider, security, field and reporting schedule. Leave the frequency open until the mapping is established.

### Consumption and Housing · Unmapped

| Variable ID | Intended series | Frequency | Manual check |
|---|---|---|---|
| `MSACSR` | New home months of supply | Unknown | Confirm new home months of supply and the stage of the new residential sales report. |
| `RRSFS` | Real retail sales | Unknown | Specify retail coverage and deflator. If constructed, verify the publication dates of both inputs. |
| `W875RX1` | Real personal income excluding transfers | Unknown | Find a real income measure excluding transfers. Confirm deflator, annualization and release vintage. |

### Global Fundamentals · Unmapped

| Variable ID | Intended series | Frequency | Manual check |
|---|---|---|---|
| `ebitda_momentum_world` | Global EBITDA momentum | Unknown | Define the equity universe, EBITDA horizon and momentum window. Decide between estimate change and revision breadth. |

### Growth and Activity · Unmapped

| Variable ID | Intended series | Frequency | Manual check |
|---|---|---|---|
| `CMRMTSPL` | Real manufacturing and trade sales | Unknown | Confirm combined manufacturing and trade coverage, deflation method and first release for each period. |
| `cycle_indicator_us` | US cycle indicator | Unknown | Specify the provider, cycle definition, horizon and whether the historical signal is revised or backfilled. |
| `ISRATIO` | Business inventories to sales | Unknown | Specify the inventory and sales universe and check whether the ratio is published directly or calculated. |
| `NEWORDER` | Core capital goods new orders | Unknown | Identify the core capital goods orders level, exclusions, seasonal basis and release stage. |
| `RAILFRTCARLOADSD11` | Rail freight carloads | Unknown | Verify rail carload coverage, adjustment and aggregation frequency. Identify the first available date. |
| `TRFVOLUSM227SFWA` | Vehicle miles traveled | Unknown | Confirm vehicle miles, geographic coverage, seasonal basis and the publication lag. |
| `TSIFRGHT` | Freight transportation index | Unknown | Confirm the freight transportation index, modal coverage, reference period and release lag. |

### Inflation · Unmapped

| Variable ID | Intended series | Frequency | Manual check |
|---|---|---|---|
| `ECIWAG` | Employment cost index wages | Unknown | Specify the wage component and worker population in the Employment Cost Index. Confirm the release quarter and date. |
| `GASREGW` | Retail gasoline price | Unknown | Identify regular gasoline grade, geography and averaging window. Compare the reference and publication days. |
| `MEDCPIM158SFRBCLE` | Median CPI | Unknown | Verify the median CPI provider, transformation and update time relative to the main CPI report. |

### Labor · Unmapped

| Variable ID | Intended series | Frequency | Manual check |
|---|---|---|---|
| `AWHMAN` | Manufacturing weekly hours | Unknown | Verify the manufacturing worker population, hours definition and original employment report date. |
| `JTSLDR` | Layoffs rate | Unknown | Confirm the layoffs and discharges rate, seasonal adjustment and JOLTS release timing. |

### Markets and Sentiment · Unmapped

| Variable ID | Intended series | Frequency | Manual check |
|---|---|---|---|
| `trmi_equity_global_corporate_fundamentals_news` | TRMI equity global corporate fundamentals news | Unknown | Find the global equity corporate fundamentals news series. Verify vendor access, aggregation window and cutoff. |
| `trmi_equity_global_corporate_fundamentals_social` | TRMI equity global corporate fundamentals social | Unknown | Verify the social channel, global equity scope and corporate fundamentals score. Confirm the cutoff. |
| `trmi_equity_global_emotion_news` | TRMI equity global emotion news | Unknown | Identify the global equity news emotion measure. Check the exact emotion definition and aggregation window. |
| `trmi_equity_global_uncertainty_news` | TRMI equity global uncertainty news | Unknown | Confirm the global equity news uncertainty score, coverage and daily boundary if applicable. |
| `trmi_us_emotion_social` | TRMI US emotion social | Unknown | Verify US scope, social media coverage, emotion measure and time zone. Confirm history is available. |
| `us_eq_sentiment` | US equity sentiment | Unknown | Select the sentiment provider, investor population and survey or market methodology. Identify the update schedule. |

### Rates and Credit · Unmapped

| Variable ID | Intended series | Frequency | Manual check |
|---|---|---|---|
| `TOTALSL` | Consumer credit | Unknown | Identify total consumer credit outstanding, adjustment and publication lag for the balance. |

[Back to coverage](#coverage-by-date-rule)

## Daily surprise indices

**10 variables · Index observation · Exported**

These ten histories carry daily readings. The [Citi US index](https://www.privatebank.citibank.com/quadrant/v_2014_01_24.pdf#page=6) is calculated daily. A reading can exist even when a component was not released that day. Check the index cutoff separately.

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `BEGrowth` | Bloomberg Economics US growth data surprise | Daily | `BCMPUSGR Index` | Confirm the growth surprise aggregate and capture the cutoff relative to a major growth release. |
| `BEInflation` | Bloomberg Economics US inflation data surprise | Daily | `BCMPUSIF Index` | Verify the Bloomberg Economics inflation series and its daily history separately from the two Citi inflation series. |
| `Bloomberg` | Bloomberg ECO US Surprise Index | Daily | `ECSURPUS Index` | Verify the US ECO composite. Compare its date and update time with those of its six components on a quiet day. |
| `citi_economic_surprise_index_us` | Citi US economic surprise index | Daily | `CESIUSD Index` | Confirm the US composite and its daily calculation cutoff. Check the time a reading first appears on a day with no US release. |
| `Households` | US households surprise index | Daily | `ECSUPEUS Index` | Confirm the household component and compare its update time with the consumer confidence release. |
| `Housing` | US housing surprise index | Daily | `ECSUHOUS Index` | Check the housing component around starts and permits announcements. Record the cutoff for same-day changes. |
| `Industry` | US industry surprise index | Daily | `ECSUINUS Index` | Compare an industrial production release day with a quiet day. Distinguish an unchanged reading from a missing one. |
| `Labor` | US labor surprise index | Daily | `ECSULBUS Index` | Check when payroll and claims announcements first affect the labor component. |
| `Retail` | US retail surprise index | Daily | `ECSURTUS Index` | Check the retail component on a retail sales release day and the next day. Record any publication lag. |
| `Surveys` | US surveys surprise index | Daily | `ECSUSUUS Index` | Check updates after survey releases and whether a reading is present on the following quiet day. |

[Back to coverage](#coverage-by-date-rule)

## Daily market and risk series

**14 variables · Market or index observation · Exported**

The collector uses daily quotes, benchmark observations or index levels. Check the closing convention, fixing time and market holidays before aligning with an equity return.

### Daily Rates and Credit · Market or risk

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `5y_5y_US_inflation_expectations` | US 5y5y forward breakeven | Daily | `USGG5Y5Y Index` | Verify the five-year forward five-year horizon, breakeven construction and pricing time. |
| `baa_spread_daily` | US corporate Baa to 10-year spread | Daily | `BICLB10Y Index` | Verify the Baa universe, ten-year benchmark, spread units and daily pricing time before aggregation. |
| `commercial_paper_spread` | US 3-month commercial paper spread | Daily | `BICLUSSP Index` | Confirm the commercial paper tenor, reference rate, spread units and availability of both legs. |
| `fed_fund_futures` | Fed funds futures, generic first contract | Daily | `FF1 Comdty` | Confirm the generic front contract, roll convention and settlement cutoff. Record whether the output is a price or an implied rate. |
| `HY` | US high-yield option-adjusted spread | Daily | `LF98OAS Index` | Verify the high-yield universe and whether closing times and units match the investment-grade comparison. |
| `IG` | US investment-grade corporate option-adjusted spread | Daily | `LUACOAS Index` | Verify the investment-grade universe, option-adjusted spread units and timing of the index close. |
| `us_10_yr` | US generic 10-year Treasury yield | Daily | `USGG10YR Index` | Check the generic ten-year yield, benchmark rollover and the time the daily yield is fixed. |
| `us_real_yield` | US generic 10-year TIPS yield | Daily | `USGGT10Y Index` | Confirm the ten-year inflation-linked yield, benchmark roll and daily pricing time. |
| `Y2` | US generic two-year Treasury yield | Daily | `USGG2YR Index` | Confirm the generic two-year yield and whether its closing cutoff matches the ten-year series. |

### Daily Volatility and Risk · Market or risk

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `bofa_flow` | BofA GFSI flow | Daily | `GFSIFLOW Index` | Confirm the GFSI flow component is the intended measure. Check its units and whether it represents a score or a cash flow. |
| `bofa_liquidity_risk` | BofA GFSI liquidity risk | Daily | `GFSIRLIQ Index` | Confirm the GFSI liquidity component, the direction of the score and the time of the daily update. |
| `global_financial_stress` | Global financial stress | Daily | `GFSI Index` | Confirm the BofA global stress composite, its scaling and when the daily reading becomes available. |
| `implied_vol_tsy` | Treasury implied volatility | Daily | `MOVE Index` | Identify the MOVE daily close and when it reaches the terminal. Check the calendar on a Treasury market holiday. |
| `vix` | CBOE volatility index | Daily | `VIX Index` | Verify the closing index level and the time of that print. Keep the derivatives settlement series separate. |

[Back to coverage](#coverage-by-date-rule)

## Daily forward estimates

**3 variables · Estimate observation · Exported**

MSCI World estimates use the 1BF override. A daily snapshot can contain estimates submitted at different times. Check historical vintages and the update cutoff.

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `world_ebitda_ntm` | MSCI World forward EBITDA | Daily | `MXWO Index` · `BEST_EBITDA` · `1BF` | Confirm MSCI World coverage, EBITDA units and the 1BF horizon. Check whether historical estimates retain past vintages. |
| `world_eps_ntm` | MSCI World forward EPS | Daily | `MXWO Index` · `BEST_EPS` · `1BF` | Confirm the forward EPS horizon, currency and index aggregation. Inspect a date around a fiscal-year roll. |
| `world_sales_ntm` | MSCI World forward SALES | Daily | `MXWO Index` · `BEST_SALES` · `1BF` | Confirm forward sales aggregation, currency and the date a revision first enters the estimate. |

[Back to coverage](#coverage-by-date-rule)

## Three-month estimate changes

**3 variables · Latest estimate observation · Exported**

The prior reading is the last one on or before the date three calendar months earlier, with up to seven days of tolerance. A positive denominator is required.

| Variable ID | Intended series | Frequency | Formula | Manual check |
|---|---|---|---|---|
| `ebitda_12m_forward_exp_3m` | Global forward EBITDA change over three months | Daily | `change_3m(world_ebitda_ntm)` | Recompute the EBITDA change across a fiscal roll. Separate mechanical horizon changes from revisions. |
| `world_eps_forecast_3m_change` | Global forward EPS change over three months | Daily | `change_3m(world_eps_ntm)` | Verify the prior EPS estimate at the three-month comparison date and test a non-trading comparison day. |
| `world_sales_forecast_3m_change` | Global forward sales change over three months | Daily | `change_3m(world_sales_ntm)` | Recompute the change from comparable sales estimates. Check horizon drift and currency consistency. |

[Back to coverage](#coverage-by-date-rule)

## Monthly Baa average

**1 variable · Calendar month-end · Exported**

The local mean needs at least 15 daily readings in a completed month, one in the first seven days and one within five days of month-end. The month-end label is a calculation convention.

| Variable ID | Intended series | Frequency | Formula | Manual check |
|---|---|---|---|---|
| `baa_spreads_monthly` | US Baa minus 10-year Treasury spread | Monthly | `monthly_mean(baa_spread_daily)` | Rebuild a completed month from daily Baa spreads. Verify the observation count, boundary coverage and last input availability. |

[Back to coverage](#coverage-by-date-rule)

## Direct economic releases

**41 variables · Verified release date · Exported**

Each published value must match on date and value across the two Bloomberg histories. The checks operate on each observation. They do not prove intraday availability or a first vintage across the full history.

### Business Surveys · Cross-checked

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `BACTSAMFRBDAL` | Dallas Fed manufacturing activity | Monthly | `DFEDGBA Index` | Verify the Dallas Fed activity measure and distinguish the general business and production components. |
| `CHICAGO` | Chicago business barometer | Monthly | `CHPMINDX Index` | Verify the headline barometer and whether subscriber and public availability times differ. |
| `china_headline_pmi` | China official manufacturing PMI SA | Monthly | `CPMINDX Index` | Confirm the official manufacturing series, adjustment and time zone. Reconcile the local date with the US trading date. |
| `CONF` | Conference Board confidence | Monthly | `CONCCONF Index` | Confirm the Conference Board headline series. Compare the original report with a later vintage. |
| `EMPIRE` | Empire State manufacturing | Monthly | `EMPRGBCI Index` | Confirm current business conditions and check the New York survey publication calendar. |
| `GACDFSA066MSFRBPHI` | Philadelphia Fed manufacturing activity | Monthly | `OUTFGAF Index` | Check the Philadelphia Fed current activity measure, seasonal adjustment and survey month. |
| `ism_manufacturing_pmi` | ISM manufacturing PMI | Monthly | `NAPMPMI Index` | Check the manufacturing headline PMI against the original report and confirm the local publication time. |
| `ism_orders` | ISM manufacturing new orders | Monthly | `NAPMNEWO Index` | Compare the new orders subindex with the original manufacturing report for the same month. |
| `ism_services_pmi` | ISM services PMI | Monthly | `NAPMNMI Index` | Verify the services headline and compare the issue date with the services report calendar. |
| `NFIB` | Small business optimism | Monthly | `SBOITOTL Index` | Verify the small business optimism headline and match the survey month to the issue date. |

### Consumption and Housing · Cross-checked

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `HOUST` | Housing starts | Monthly | `NHSPSTOT Index` | Verify housing starts, annualized units and first publication for the reference month. |
| `HSN1F` | New home sales | Monthly | `NHSLTOT Index` | Match new single-family home sales to the first release and confirm the annualized scale. |
| `PERMIT` | Building permits | Monthly | `NHSPATOT Index` | Identify preliminary and revised permit releases separately. Check the date of the value returned. |
| `real_pce_mom` | Real personal consumption MoM | Monthly | `PCE CHNC Index` | Check the real spending change against the initial report. Confirm price adjustment and unit. |
| `retail_mom` | Retail sales MoM | Monthly | `RSTAMOM Index` | Confirm headline sales coverage, advance stage and seasonal adjustment before matching the survey. |
| `TOTALSA` | Light vehicle sales | Monthly | `SAARTOTL Index` | Confirm vehicle coverage, annualization and whether the history follows preliminary or final sales. |

### Growth and Activity · Cross-checked

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `capex_mom` | Nondefense capital goods orders excluding aircraft MoM | Monthly | `CGNOXAI% Index` | Confirm nondefense capital goods orders excluding aircraft and the release stage. Check orders versus shipments. |
| `CFNAI` | Chicago Fed National Activity Index | Monthly | `CFNAI Index` | Verify the monthly headline, smoothing convention and publication date in the Chicago Fed report. |
| `construction_mom` | Construction spending MoM | Monthly | `CNSTTMOM Index` | Check the monthly change, seasonal basis and first construction spending release. |
| `durable_mom` | Durable orders MoM | Monthly | `DGNOCHNG Index` | Identify the advance or full report stage and compare the monthly change with that specific issue. |
| `gdp_advance` | GDP advance QoQ annualized | Quarterly | `GDP CQOQ Index` · Stage A | Confirm the advance estimate override and annualized quarterly growth. Exclude second and third estimates. |
| `ip_mom` | Industrial production MoM | Monthly | `IP CHNG Index` | Check the first monthly production change in the corresponding Federal Reserve G.17 release. |
| `orders_mom` | Manufacturer orders MoM | Monthly | `TMNOCHNG Index` | Confirm total manufacturers’ orders and verify the full report date and revision stage. |
| `TCU` | Capacity utilization | Monthly | `CPTICHNG Index` | Verify capacity utilization as a level or change and check the exact industrial coverage. |

### Inflation · Cross-checked

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `core_cpi_mom` | Core CPI MoM SA | Monthly | `CPUPXCHG Index` | Verify the monthly change excluding food and energy and its survey basis. |
| `core_cpi_yoy` | US core CPI YoY NSA | Monthly | `CPI XYOY Index` | Confirm the twelve-month rate excluding food and energy and its seasonal basis. |
| `core_pce_mom` | Core PCE MoM | Monthly | `PCE CMOM Index` | Compare the monthly core price change with the initial release and its poll precision. |
| `core_pce_yoy` | Core PCE YoY | Monthly | `PCE CYOY Index` | Check the twelve-month core price change and the vintage of the year-earlier base. |
| `cpi_mom` | CPI MoM SA | Monthly | `CPI CHNG Index` | Match the seasonally adjusted monthly change to the original CPI release. Check the survey unit separately. |
| `cpi_yoy` | US CPI YoY NSA | Monthly | `CPI YOY Index` | Verify the headline twelve-month rate and seasonal basis. Investigate any gap against the monthly CPI calendar. |
| `CPILFESL` | Core CPI | Monthly | `CPUPAXFE Index` | Confirm the core index level, base year and seasonal adjustment. Compare with an archived CPI release. |
| `pce_yoy` | PCE deflator YoY | Monthly | `PCE DEFY Index` | Match the headline twelve-month price change to the initial Personal Income and Outlays release. |

### Labor · Cross-checked

| Variable ID | Intended series | Frequency | Bloomberg security | Manual check |
|---|---|---|---|---|
| `AWHAETP` | Weekly hours, all private | Monthly | `AWH TOTL Index` | Verify average weekly hours for the intended private employment universe and the monthly report date. |
| `CCSA` | Continuing jobless claims SA | Weekly | `INJCSP Index` | Use the continuing claims reference week in the report. Check the date independently of initial claims. |
| `CIVPART` | Labor force participation rate | Monthly | `PRUSTOT Index` | Match the labor force participation rate to the original household survey population and adjustment. |
| `ICSA` | Initial jobless claims SA | Weekly | `INJCJC Index` | Compare the claims week ending date with the announcement date, including a holiday week. Check units. |
| `JTSJOR` | Job openings rate | Monthly | `JOLTOPEN Index` | Verify openings as a rate or a count and confirm the correct JOLTS reference period. |
| `JTSQUR` | Quits rate | Monthly | `JOLTQUIS Index` | Check whether the ticker returns a quits rate or a count. Verify the seasonal basis and JOLTS release date. |
| `payroll_change` | Nonfarm payroll change | Monthly | `NFP TCH Index` | Verify the first payroll change in thousands and distinguish it from the revised prior month. |
| `U6RATE` | U-6 underemployment rate | Monthly | `USUDMAER Index` | Confirm the U-6 definition and adjustment against the original employment report. |
| `UNRATE` | Unemployment rate | Monthly | `USURTOT Index` | Match the unemployment rate to the original household survey table and confirm the rate definition. |

[Back to coverage](#coverage-by-date-rule)

## Calculations using verified releases

**11 variables · Latest verified input date · Exported**

Each event surprise is the actual less the matched survey median. The two median fields must agree and the reference-period poll must include at least five responses. The claims average uses four consecutive weeks.

### Labor · From releases

| Variable ID | Intended series | Frequency | Formula | Manual check |
|---|---|---|---|---|
| `us_jobless_claims_sa_smoothed` | Four-week average of initial claims | Weekly | `ma4(ICSA)` | Recompute four consecutive weekly first prints. Confirm that later revisions have not entered the mean. |

### Release Surprises · From releases

| Variable ID | Intended series | Frequency | Formula | Manual check |
|---|---|---|---|---|
| `EvtClaims` | Initial jobless claims SA surprise | Weekly | `surprise(ICSA)` | Verify the survey week and units in thousands. Keep the raw sign of actual less median. |
| `EvtCoreCPI` | Core CPI MoM SA surprise | Monthly | `surprise(core_cpi_mom)` | Confirm the core monthly poll, seasonal adjustment and measurement precision. |
| `EvtCorePCE` | Core PCE MoM surprise | Monthly | `surprise(core_pce_mom)` | Match the monthly core PCE poll to the first estimate and check rounding. |
| `EvtCPI` | CPI MoM SA surprise | Monthly | `surprise(cpi_mom)` | Check the headline monthly CPI poll in percentage points and confirm it predates the release. |
| `EvtGDP` | GDP advance QoQ annualized surprise | Quarterly | `surprise(gdp_advance)` | Verify the survey covers advance annualized quarterly growth and excludes later estimates. |
| `EvtJoblessRate` | Unemployment rate surprise | Monthly | `surprise(UNRATE)` | Verify the unemployment poll in percentage points and its pre-release timestamp. |
| `EvtManufacturing` | ISM manufacturing PMI surprise | Monthly | `surprise(ism_manufacturing_pmi)` | Confirm the headline manufacturing PMI poll in index points for the correct month. |
| `EvtPayroll` | Nonfarm payroll change surprise | Monthly | `surprise(payroll_change)` | Match the survey in thousands to the initial payroll change. Check revisions to the previous month separately. |
| `EvtSales` | Retail sales MoM surprise | Monthly | `surprise(retail_mom)` | Check the headline retail sales poll, coverage and advance stage. |
| `EvtServices` | ISM services PMI surprise | Monthly | `surprise(ism_services_pmi)` | Confirm the services headline PMI poll for the correct month and verify the survey cutoff. |

[Back to coverage](#coverage-by-date-rule)

## Reference sources

Use the original issue for the period being checked. Current releases and schedules help locate the right publication.

| Primary source | What to compare |
|---|---|
| [Citi economic surprise methodology](https://www.privatebank.citibank.com/quadrant/v_2014_01_24.pdf#page=6) | Daily calculation of the economic surprise index, page 6 |
| [New York Fed effective federal funds rate](https://www.newyorkfed.org/markets/reference-rates/effr) | Effective day and publication time |
| [BLS archived releases](https://www.bls.gov/bls/news-release/home.htm) | CPI, payrolls, JOLTS and producer prices |
| [BLS original CPI example](https://www.bls.gov/news.release/archives/cpi_12112024.htm) | November 2024 reference month, December 11 release |
| [BEA news archive](https://www.bea.gov/news/archive) | GDP stages, personal income and PCE vintages |
| [Census economic indicators](https://www.census.gov/economic-indicators/) | Orders, construction, retail and housing report stages |
| [Labor Department claims report](https://www.dol.gov/ui/data.pdf) | Initial and continuing claims reference weeks in the current issue |
| [Federal Reserve H.8](https://www.federalreserve.gov/releases/h8/) | Bank loans, deposits and release dates |
| [Federal Reserve H.4.1](https://www.federalreserve.gov/releases/h41/) | Assets, reserve balances and release dates |
| [Federal Reserve G.17](https://www.federalreserve.gov/releases/g17/) | Industrial production and capacity utilization |
| [Federal Reserve SLOOS](https://www.federalreserve.gov/data/sloos.htm) | Survey questions, reporting population and release dates |
