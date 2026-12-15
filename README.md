# Bloomberg economic releases and daily indices

[Run locally](#run-locally) · [Collector](pull_data.py) · [Variable settings](config.yml) · [Full series directory](#series-directory)

**[Review all 147 variables](docs/release-date-review.md)** · **[Download the Excel checklist](https://github.com/Kristy1008/econ-research/raw/refs/heads/main/docs/Release_Date_Review.xlsx)**

The review separates verified releases, daily observations, monthly labels, publication lags and unresolved mappings. Each variable has a specific check. Save a working copy of the Excel template under `data/review/` before adding private notes or Bloomberg evidence.

**For daily economic surprises, open the first tab, `Daily Surprise Indices`.** For MOVE and VIX, open `Daily Volatility and Risk`. For a single announcement such as payrolls versus the survey median, open `Release Surprises`.

Every sheet has a `Date` column, one column per variable and numeric values. The tab tells you which date is used. Missing cells stay blank, even when another series has a value that day. A published zero stays zero.

## Which date should I use?

| Series | Bloomberg identifier | Meaning of Date | Where to look |
|---|---|---|---|
| Citi US Economic Surprise | `CESIUSD Index` | Daily index observation | Daily Surprise Indices |
| Bloomberg ECO US Surprise | `ECSURPUS Index` | Daily index observation | Daily Surprise Indices |
| Bloomberg Economics US growth and inflation surprises | `BCMPUSGR Index`, `BCMPUSIF Index` | Daily index observation | Daily Surprise Indices |
| Citi global and US inflation surprises | `CSIIGL Index`, `CSIIUSD Index` | Monthly index observation | Monthly Observations |
| Treasury implied volatility | `MOVE Index` | Daily market observation | Daily Volatility and Risk → `implied_vol_tsy` |
| US equity implied volatility | `VIX Index` | Daily market observation | Daily Volatility and Risk → `vix` |
| CPI month-over-month change | `CPI CHNG Index` | Verified announcement date | Inflation → `cpi_mom` |
| CPI surprise | Actual CPI change less the matched poll median | Same verified CPI announcement date | Release Surprises → `EvtCPI` |
| CPI index level | `CPI INDX Index` | Only the reference period is available in this mapping | Audit cache only → `CPIAUCSL` |

**Frequency and release timing answer different questions.** A daily history tells us which dates carry index readings. It does not establish when each reading became available to a user. This collector requests daily history, including for benchmarks that update intraday. It does not assume an index reading was known at the open, at an announcement earlier that day or by a particular trading cutoff.

- **Market indices.** [ICE MOVE](https://developer.ice.com/fixed-income-data-services/catalog/ice-data-indices-move-index) and [Cboe VIX](https://www.cboe.com/tradable_products/vix/faqs) are volatility benchmarks. Both exports use daily observations for these series without requiring a separate economic announcement date.
- **Surprise indices.** The daily Citi and Bloomberg series have their own observation calendars. A reading can exist on a day without a CPI or payroll release. The two Citi inflation surprise histories have monthly stamps in the reviewed Bloomberg data. They are kept monthly, with no interpolation.
- **Official releases.** The [November 2024 CPI report](https://www.bls.gov/news.release/archives/cpi_12112024.htm) was released on December 11, 2024. For that report, both exports use December 11. November 30 is the reference-period label. Only the date is recorded, even if the agency also provides a time.
- **Publication lags.** For example, the [New York Fed](https://www.newyorkfed.org/markets/reference-rates/effr) publishes the effective federal funds rate for the prior business day. `DFF` in the daily rates sheet follows the Bloomberg observation stamp. A backtest must account for the separate publication lag.

## How the collector verifies a release

1. Request the historical `ACTUAL_RELEASE` and `ECO_RELEASE_DT` by reference period. Ignore a schedule entry with no reported value.
2. Request the actual again with `RELEASE_DATE_OVERRIDE=1`, keyed by release date. Require an unambiguous match on date and value.
3. Populate `actual_release_date` only for a verified match. Missing dates, conflicts, ambiguous matches and dates beyond the cutoff cannot supply a verified print. The collector never substitutes the reference month, a nearby trading day or another indicator's announcement.
4. For a calculation based on releases, use the latest verified date among **all** inputs. If an input lacks a verified date, the calculation cannot enter a release sheet.

Both checks use Bloomberg. They do not independently confirm an agency timestamp, a pre-release poll vintage or the absence of vendor backfills. A same-day observation may be useful for comparison while remaining unsuitable for an intraday decision.

## Run locally

Use Python 3.11 or later with an authorized Bloomberg Desktop session. Install `blpapi` from your approved Bloomberg distribution. Install the remaining packages once in the interpreter you use to run the file.

```powershell
python -m pip install pandas pyarrow pyyaml xlsxwriter
```

1. Edit the first lines of [config.yml](config.yml) and save.
2. Close the output workbook. Right-click [pull_data.py](pull_data.py) and choose **Run Python File** in your editor or **Run with Python** in Windows. No arguments or date prompts are required.
3. Open `data/economic_data.parquet` or `data/economic_data.xlsx` next to the script. Both use the same values and dates.

```yaml
start_date: 2026-08-10
end_date: auto
output_dir: data
```

Both endpoints are inclusive. Use `YYYY-MM-DD` for a fixed end date through yesterday. `auto` uses the last weekday before today on the workstation. It skips weekends without checking holidays. A shorter range limits the exports and preserves cached history. The collector may request earlier reference periods to verify announcements inside the range.

### Edit the variable list

The section sets the date rule. The category sets the Excel tab. Each ordinary line maps an output column to a Bloomberg security.

```yaml
daily:
  Daily Volatility and Risk:
    vix: VIX Index
releases:
  Inflation:
    cpi_mom: CPI CHNG Index
  Labor:
    ICSA: {ticker: INJCJC Index, frequency: W}
formulas:
  Release Surprises:
    EvtCPI: surprise(cpi_mom)
```

- Rename a category or move a line between categories within the same section to reorganize Excel. Keep IDs unique and update formula inputs when renaming them.
- `daily` and `monthly` use the observation date and default to `PX_LAST`. Specify a different `field` or Bloomberg `overrides` only when the series requires it.
- `releases` uses monthly reference periods by default. Set `frequency: W` for weekly releases or `frequency: Q` for quarterly releases. The collector selects the release fields and automatically adds the survey fields needed by `surprise(...)`.
- `formulas` runs locally. `period_only` keeps reference-period data in the audit cache. An optional `anchor` supplies a candidate for review only. `pending` retains unmapped names without a Bloomberg request.

## Read the Parquet file

`Date` is the first column, followed by one numeric column per eligible variable. Dates are sorted, unique and include every date with at least one eligible value in the range. There is no extra index column. The default configuration has 86 eligible variables. An eligible variable keeps its column even if the whole selected range is empty for that series.

```python
import pandas as pd

data = pd.read_parquet("data/economic_data.parquet")
print(data[["Date", "vix", "implied_vol_tsy", "cpi_mom", "ICSA"]].tail(3))
```

**Missing values stay null in Parquet and blank in Excel.** A blank means there is no eligible value for that date. Possible reasons include no announcement, a missing vendor value, insufficient history or a failed date check. A reported zero is retained. There is no forward fill, interpolation or backfill.

For an event study, use each verified release once. Carrying a CPI surprise forward would count the same news on many days. For a daily strategy, build a separate as-of series for persistent levels. Apply the publication lag and trading cutoff first, then carry the last available level with an explicit age limit. Never fill a release surprise across days. A daily observation date alone cannot establish intraday availability.

### Incremental updates and audit history

Keep `data/.cache/bloomberg.parquet` with the exports when moving the folder. It stores raw responses, date checks and request history for incremental pulls. The first run with the previous long-form export preserves it in this cache before replacing the visible Parquet file. If the cache is missing beside an existing wide file, restore the cache before updating. All Bloomberg data stays local.

Optional commands for checking a large change or rebuilding from saved history are available from the repository folder.

| Command | Action |
|---|---|
| `python pull_data.py --plan` | Preview requested ranges without connecting to Bloomberg or changing files. |
| `python pull_data.py --offline` | Rebuild both exports using only the local cache. |
| `python pull_data.py --retry-failed` | Retry failed requests after checking provider errors. |

## Series directory

[Daily surprises](#daily-surprise-indices) · [Volatility](#daily-volatility-and-risk) · [Rates](#daily-rates-and-credit) · [Estimates](#daily-global-estimates) · [Monthly observations](#monthly-observations) · [Economic releases](#economic-release-sheets) · [Unverified dates](#variables-without-a-verified-date) · [Pending](#pending-definitions)

This directory covers all **147 configured IDs**. It describes the date rule for each variable. Actual availability depends on the sample, permissions and checks. A category without eligible observations is omitted when other categories have data. Empty variable headings are grouped and collapsed on the right.

| Date rule | Configured series | Export treatment |
|---|---:|---|
| Daily observations | 31 | Four Daily tabs |
| Monthly observations | 3 | Monthly Observations |
| Direct macro releases | 41 | Verified dates only |
| Calculations using verified releases | 11 | Latest verified input date |
| Period-only economic levels | 36 | Audit cache only |
| Calculations with unverified inputs | 2 | Audit cache only |
| Pending definitions | 23 | No request until mapped |

### Daily Surprise Indices

Use these ten series for a daily surprise panel. The column named `Bloomberg` is the composite ECO series. The six sector columns and two Bloomberg Economics columns are separate series.

| Column ID | Series | Ticker | Field or calculation |
|---|---|---|---|
| `citi_economic_surprise_index_us` | Citi US economic surprise index | `CESIUSD Index` | `PX_LAST` |
| `Bloomberg` | Bloomberg ECO US Surprise Index | `ECSURPUS Index` | `PX_LAST` |
| `BEGrowth` | Bloomberg Economics US growth data surprise | `BCMPUSGR Index` | `PX_LAST` |
| `BEInflation` | Bloomberg Economics US inflation data surprise | `BCMPUSIF Index` | `PX_LAST` |
| `Industry` | US industry surprise index | `ECSUINUS Index` | `PX_LAST` |
| `Housing` | US housing surprise index | `ECSUHOUS Index` | `PX_LAST` |
| `Households` | US households surprise index | `ECSUPEUS Index` | `PX_LAST` |
| `Surveys` | US surveys surprise index | `ECSUSUUS Index` | `PX_LAST` |
| `Retail` | US retail surprise index | `ECSURTUS Index` | `PX_LAST` |
| `Labor` | US labor surprise index | `ECSULBUS Index` | `PX_LAST` |

### Daily Volatility and Risk

| Column ID | Series | Ticker | Field or calculation |
|---|---|---|---|
| `global_financial_stress` | Global financial stress | `GFSI Index` | `PX_LAST` |
| `implied_vol_tsy` | Treasury implied volatility | `MOVE Index` | `PX_LAST` |
| `bofa_flow` | BofA GFSI flow | `GFSIFLOW Index` | `PX_LAST` |
| `bofa_liquidity_risk` | BofA GFSI liquidity risk | `GFSIRLIQ Index` | `PX_LAST` |
| `vix` | CBOE volatility index | `VIX Index` | `PX_LAST` |

### Daily Rates and Credit

| Column ID | Series | Ticker | Field or calculation |
|---|---|---|---|
| `fed_fund_futures` | Fed funds futures, generic first contract | `FF1 Comdty` | `PX_LAST` |
| `5y_5y_US_inflation_expectations` | US 5y5y forward breakeven | `USGG5Y5Y Index` | `PX_LAST` |
| `us_10_yr` | US generic 10-year Treasury yield | `USGG10YR Index` | `PX_LAST` |
| `commercial_paper_spread` | US 3-month commercial paper spread | `BICLUSSP Index` | `PX_LAST` |
| `us_real_yield` | US generic 10-year TIPS yield | `USGGT10Y Index` | `PX_LAST` |
| `baa_spread_daily` | US corporate Baa to 10-year spread | `BICLB10Y Index` | `PX_LAST` |
| `DFF` | Federal funds effective rate | `FEDL01 Index` | `PX_LAST` |
| `Y2` | US generic two-year Treasury yield | `USGG2YR Index` | `PX_LAST` |
| `IG` | US investment-grade corporate option-adjusted spread | `LUACOAS Index` | `PX_LAST` |
| `HY` | US high-yield option-adjusted spread | `LF98OAS Index` | `PX_LAST` |

### Daily Global Estimates

The configured universe is MSCI World. The three-month changes compare the current 1BF estimate with the latest reading on or before the date three calendar months earlier, within seven days. The comparison can include mechanical forecast roll.

| Column ID | Series | Ticker | Field or calculation |
|---|---|---|---|
| `ebitda_12m_forward_exp_3m` | Global forward EBITDA change over three months | Derived | Three-month % change in `world_ebitda_ntm` |
| `world_eps_forecast_3m_change` | Global forward EPS change over three months | Derived | Three-month % change in `world_eps_ntm` |
| `world_sales_forecast_3m_change` | Global forward sales change over three months | Derived | Three-month % change in `world_sales_ntm` |
| `world_ebitda_ntm` | MSCI World forward EBITDA | `MXWO Index` | `BEST_EBITDA` with `1BF` |
| `world_eps_ntm` | MSCI World forward EPS | `MXWO Index` | `BEST_EPS` with `1BF` |
| `world_sales_ntm` | MSCI World forward SALES | `MXWO Index` | `BEST_SALES` with `1BF` |

### Monthly Observations

A reported monthly index date may differ from its publication date. The Baa calculation uses the calendar month-end label and requires a completed month with at least 15 observations and data near both boundaries.

| Column ID | Series | Ticker | Field or calculation |
|---|---|---|---|
| `citi_inflation_surprise_global` | Citi global inflation surprise index | `CSIIGL Index` | `PX_LAST` |
| `baa_spreads_monthly` | US Baa minus 10-year Treasury spread | Derived | Monthly mean of `baa_spread_daily` |
| `CitiInflation` | Citi US inflation surprise index | `CSIIUSD Index` | `PX_LAST` |

## Economic release sheets

Each source below must pass the historical release-date checks for the individual observation. A weekly, monthly or quarterly frequency describes the series. It does not supply a date.

### Business Surveys

| Column ID | Release | Ticker | Frequency |
|---|---|---|---|
| `ism_manufacturing_pmi` | ISM manufacturing PMI | `NAPMPMI Index` | Monthly |
| `ism_services_pmi` | ISM services PMI | `NAPMNMI Index` | Monthly |
| `china_headline_pmi` | China official manufacturing PMI SA | `CPMINDX Index` | Monthly |
| `ism_orders` | ISM manufacturing new orders | `NAPMNEWO Index` | Monthly |
| `GACDFSA066MSFRBPHI` | Philadelphia Fed manufacturing activity | `OUTFGAF Index` | Monthly |
| `BACTSAMFRBDAL` | Dallas Fed manufacturing activity | `DFEDGBA Index` | Monthly |
| `CONF` | Conference Board confidence | `CONCCONF Index` | Monthly |
| `NFIB` | Small business optimism | `SBOITOTL Index` | Monthly |
| `EMPIRE` | Empire State manufacturing | `EMPRGBCI Index` | Monthly |
| `CHICAGO` | Chicago business barometer | `CHPMINDX Index` | Monthly |

### Growth and Activity

| Column ID | Release | Ticker | Frequency |
|---|---|---|---|
| `ip_mom` | Industrial production MoM | `IP CHNG Index` | Monthly |
| `durable_mom` | Durable orders MoM | `DGNOCHNG Index` | Monthly |
| `orders_mom` | Manufacturer orders MoM | `TMNOCHNG Index` | Monthly |
| `capex_mom` | Nondefense capital goods orders excluding aircraft MoM | `CGNOXAI% Index` | Monthly |
| `construction_mom` | Construction spending MoM | `CNSTTMOM Index` | Monthly |
| `TCU` | Capacity utilization | `CPTICHNG Index` | Monthly |
| `CFNAI` | Chicago Fed National Activity Index | `CFNAI Index` | Monthly |
| `gdp_advance` | GDP advance QoQ annualized | `GDP CQOQ Index` | Quarterly |

### Labor

| Column ID | Release | Ticker | Frequency |
|---|---|---|---|
| `UNRATE` | Unemployment rate | `USURTOT Index` | Monthly |
| `ICSA` | Initial jobless claims SA | `INJCJC Index` | Weekly |
| `CCSA` | Continuing jobless claims SA | `INJCSP Index` | Weekly |
| `JTSQUR` | Quits rate | `JOLTQUIS Index` | Monthly |
| `JTSJOR` | Job openings rate | `JOLTOPEN Index` | Monthly |
| `CIVPART` | Labor force participation rate | `PRUSTOT Index` | Monthly |
| `AWHAETP` | Weekly hours, all private | `AWH TOTL Index` | Monthly |
| `U6RATE` | U-6 underemployment rate | `USUDMAER Index` | Monthly |
| `payroll_change` | Nonfarm payroll change | `NFP TCH Index` | Monthly |

### Labor calculation

| Column ID | Calculation |
|---|---|
| `us_jobless_claims_sa_smoothed` | Mean of four consecutive weekly `ICSA` first prints. The latest of the four release dates is used. |

### Consumption and Housing

| Column ID | Release | Ticker | Frequency |
|---|---|---|---|
| `real_pce_mom` | Real personal consumption MoM | `PCE CHNC Index` | Monthly |
| `TOTALSA` | Light vehicle sales | `SAARTOTL Index` | Monthly |
| `PERMIT` | Building permits | `NHSPATOT Index` | Monthly |
| `HOUST` | Housing starts | `NHSPSTOT Index` | Monthly |
| `HSN1F` | New home sales | `NHSLTOT Index` | Monthly |
| `retail_mom` | Retail sales MoM | `RSTAMOM Index` | Monthly |

### Inflation

| Column ID | Release | Ticker | Frequency |
|---|---|---|---|
| `pce_yoy` | PCE deflator YoY | `PCE DEFY Index` | Monthly |
| `core_pce_yoy` | Core PCE YoY | `PCE CYOY Index` | Monthly |
| `cpi_yoy` | US CPI YoY NSA | `CPI YOY Index` | Monthly |
| `core_cpi_yoy` | US core CPI YoY NSA | `CPI XYOY Index` | Monthly |
| `CPILFESL` | Core CPI | `CPUPAXFE Index` | Monthly |
| `cpi_mom` | CPI MoM SA | `CPI CHNG Index` | Monthly |
| `core_cpi_mom` | Core CPI MoM SA | `CPUPXCHG Index` | Monthly |
| `core_pce_mom` | Core PCE MoM | `PCE CMOM Index` | Monthly |

### Release Surprises

Each value is the actual minus the survey median in the original release units. The calculation requires a verified actual, matching survey medians across both Bloomberg layouts and at least five responses. There is no new value between releases.

| Column ID | Underlying release | Ticker |
|---|---|---|
| `EvtCPI` | `cpi_mom` | `CPI CHNG Index` |
| `EvtClaims` | `ICSA` | `INJCJC Index` |
| `EvtCoreCPI` | `core_cpi_mom` | `CPUPXCHG Index` |
| `EvtCorePCE` | `core_pce_mom` | `PCE CMOM Index` |
| `EvtGDP` | `gdp_advance` | `GDP CQOQ Index` |
| `EvtJoblessRate` | `UNRATE` | `USURTOT Index` |
| `EvtManufacturing` | `ism_manufacturing_pmi` | `NAPMPMI Index` |
| `EvtPayroll` | `payroll_change` | `NFP TCH Index` |
| `EvtSales` | `retail_mom` | `RSTAMOM Index` |
| `EvtServices` | `ism_services_pmi` | `NAPMNMI Index` |

## Variables without a verified date

### Period-only histories

These mappings retrieve a reference-period value that may have been revised. The related calendar is used only to compute a candidate date. The absence of verification here does not imply that the statistical agency has no publication schedule.

| Variable ID | Series | Ticker | Frequency | Related calendar |
|---|---|---|---|---|
| `new_export_orders_chinese_pmi` | China official manufacturing PMI new export orders SA | `CPMINEXO Index` | Monthly | `china_headline_pmi` |
| `us_credit_standards` | Domestic banks tightening large and medium C&I loan standards | `SLDETIGT Index` | Quarterly | — |
| `ism_inventories` | ISM manufacturing inventories | `NAPMINV Index` | Monthly | `ism_manufacturing_pmi` |
| `personal_income` | US personal income SAAR | `PITL Index` | Monthly | `pce_yoy` |
| `PCEC96` | Real personal consumption | `PCE CONC Index` | Monthly | `real_pce_mom` |
| `DSPIC96` | Real disposable personal income | `PIDSDCWT Index` | Monthly | `pce_yoy` |
| `RSAFS` | Retail and food services sales | `RSTATOTL Index` | Monthly | `retail_mom` |
| `INDPRO` | Industrial production | `IP Index` | Monthly | `ip_mom` |
| `DGORDER` | Durable goods new orders | `DGNOTOT Index` | Monthly | `durable_mom` |
| `AMTMNO` | Manufacturers new orders | `TMNOTOT Index` | Monthly | `orders_mom` |
| `HTRUCKSSAAR` | Heavy truck sales | `USASHVTK Index` | Monthly | — |
| `PSAVERT` | Personal saving rate | `PIDSDPS Index` | Monthly | `pce_yoy` |
| `TTLCONS` | Construction spending | `CNSTTOTA Index` | Monthly | `construction_mom` |
| `IPMAN` | Manufacturing output | `IPMG Index` | Monthly | `ip_mom` |
| `PAYEMS` | Nonfarm payrolls | `NFP T Index` | Monthly | `payroll_change` |
| `TEMPHELPS` | Temporary help employment | `USESTEMP Index` | Monthly | `payroll_change` |
| `IURSA` | Insured unemployment rate | `INJCRATE Index` | Weekly | `ICSA` |
| `COVEMP` | Covered employment | `INJCCEMP Index` | Weekly | — |
| `CPIAUCSL` | Headline CPI | `CPI INDX Index` | Monthly | `cpi_yoy` |
| `PCEPI` | Headline PCE prices | `PCE DEF Index` | Monthly | `pce_yoy` |
| `PCEPILFE` | Core PCE prices | `PCE CORE Index` | Monthly | `core_pce_yoy` |
| `PPIACO` | Producer prices all commodities | `PCAC Index` | Monthly | — |
| `AHETPI` | Average hourly earnings | `USHE TOT Index` | Monthly | `payroll_change` |
| `CORESTICKM159SFRBATL` | Sticky core CPI | `SCPICS12 Index` | Monthly | — |
| `PCETRIM12M159SFRBDAL` | Trimmed-mean PCE inflation | `MPCEPCEY Index` | Monthly | — |
| `TOTLL` | Bank loans and leases | `ALCBLOAN Index` | Weekly | — |
| `BUSLOANS` | Commercial and industrial loans | `ALCBC&IL Index` | Weekly | — |
| `DRSDCILM` | Demand for business loans | `USDEC&IL Index` | Quarterly | — |
| `CLSACBW027SBOG` | Bank consumer loans | `ALCBLLCN Index` | Weekly | — |
| `REALLN` | Bank real estate loans | `ALCBRLES Index` | Weekly | — |
| `DRCCLACBS` | Credit card delinquency rate | `USDECRED Index` | Quarterly | — |
| `M2SL` | M2 money stock | `M2 Index` | Monthly | — |
| `DPSACBW027SBOG` | Bank deposits | `ALCLDEPO Index` | Weekly | — |
| `WALCL` | Fed balance sheet | `FARBAST Index` | Weekly | — |
| `WRESBAL` | Bank reserves | `FARBRBFB Index` | Weekly | — |
| `IPUTIL` | Utilities output | `IPMUUTIL Index` | Monthly | `ip_mom` |

### Calculations awaiting release dates

These calculations stay in the audit cache because at least one input lacks a verified release date.

| Variable ID | Calculation | Inputs |
|---|---|---|
| `ism_neworders_over_inventories` | ISM manufacturing new orders divided by inventories | `ism_orders`, `ism_inventories` |
| `us_real_personal_income` | US real personal income SAAR | `personal_income`, `PCEPI` |

### Pending definitions

These names need an approved identifier or formula. No Bloomberg request or automatic substitution is made for these IDs.

| Variable ID | Requested series |
|---|---|
| `cycle_indicator_us` | US cycle indicator |
| `us_eq_sentiment` | US equity sentiment |
| `trmi_equity_global_corporate_fundamentals_news` | TRMI equity global corporate fundamentals news |
| `trmi_equity_global_corporate_fundamentals_social` | TRMI equity global corporate fundamentals social |
| `trmi_equity_global_emotion_news` | TRMI equity global emotion news |
| `trmi_equity_global_uncertainty_news` | TRMI equity global uncertainty news |
| `trmi_us_emotion_social` | TRMI US emotion social |
| `ebitda_momentum_world` | Global EBITDA momentum |
| `W875RX1` | Real personal income excluding transfers |
| `CMRMTSPL` | Real manufacturing and trade sales |
| `NEWORDER` | Core capital goods new orders |
| `ISRATIO` | Business inventories to sales |
| `RRSFS` | Real retail sales |
| `AWHMAN` | Manufacturing weekly hours |
| `JTSLDR` | Layoffs rate |
| `ECIWAG` | Employment cost index wages |
| `GASREGW` | Retail gasoline price |
| `MEDCPIM158SFRBCLE` | Median CPI |
| `MSACSR` | New home months of supply |
| `TOTALSL` | Consumer credit |
| `TSIFRGHT` | Freight transportation index |
| `RAILFRTCARLOADSD11` | Rail freight carloads |
| `TRFVOLUSM227SFWA` | Vehicle miles traveled |
