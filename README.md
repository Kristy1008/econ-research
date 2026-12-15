# Bloomberg economic releases and daily indicators

[Settings](config.yml) · [Collector](pull_data.py) · [Date decisions for 40 review items](docs/date-comparison.md) · [Issuer calendar](issuer_dates.csv) · [Series directory](#series-directory)

The collector writes **one Parquet file and one Excel workbook** in `data/` next to the script. Both use the same values and dates. The first column is `Date`. Each remaining column is a variable. Excel separates the categories into tabs. Missing cells stay blank and an actual zero stays zero.

## Run locally

Use Python 3.11 or later with an authorized Bloomberg Desktop session and the `blpapi` package from your approved Bloomberg installation. Install the other packages once.

```powershell
python -m pip install pandas pyarrow pyyaml xlsxwriter
```

1. Edit the top of [config.yml](config.yml) and save. Both dates are inclusive. `auto` uses the last weekday before today on the workstation. It skips weekends without checking holidays.
2. Close the output workbook and sign in to Bloomberg Desktop. Right-click [pull_data.py](pull_data.py) and select **Run Python File** or **Run with Python**. No date prompt is required.
3. Open `data/economic_data.xlsx` or `data/economic_data.parquet`.

```yaml
start_date: 2024-12-15
end_date: auto
output_dir: data
```

Keep [issuer_dates.csv](issuer_dates.csv) alongside the script. Keep `data/.cache/` locally for incremental updates. A new computer can download the repository and start with an empty data directory. The repository excludes Bloomberg history, credentials and local exports.

## What enters the panel?

The 15 December 2024 through 14 December 2026 review produced **76 variables, 529 dates, 14,976 populated cells and 10 Excel tabs**. These counts depend on the selected dates, current vendor history and entitlements.

| Config section | Variables | Values | How the collector sets Date |
|---|---:|---:|---|
| `daily` | 27 | 13,302 | Bloomberg observation day for daily indices, market quotes and estimate snapshots |
| `releases` | 41 | 1,054 | Actual economic release day confirmed in two Bloomberg histories |
| `calendar_checked` | 8 | 620 | Published day in New York or the NY Fed publication calendar, only for individual gaps within ±1 calendar day |

All numerical values come from Bloomberg. There are no FRED API calls. A variable with no accepted rows is omitted from both exports. The collector does not compute surprises, growth rates or moving averages locally. An event surprise would subtract the survey median from a reported value. The daily Citi and Bloomberg surprise indices are standalone vendor series and remain in the first tab. The two monthly Citi inflation indices lack verified first-publication dates and are excluded.

### Date rules

- **Daily.** VIX and MOVE are market observations. Daily surprise indices and the three global estimates use their own Bloomberg observation dates. No common publication time is inferred.
- **Bloomberg releases.** The reference-period query must give both `ACTUAL_RELEASE` and `ECO_RELEASE_DT`. A second request using `RELEASE_DATE_OVERRIDE=1` must return the same value on exactly that date. The one-day allowance never applies to these checks. Ambiguous, missing, conflicting and future releases stay out. `PERMIT`, `durable_mom` and `capex_mom` use stage P. GDP uses stage A.
- **Issuer calendar.** The eight exceptions have a pre-reviewed mapping from Bloomberg label to issue date. Both earlier and later discrepancies count. The collector accepts a row only when the absolute difference is at most one calendar day. A Wednesday observation released Thursday appears on Thursday. The [Christmas 2025 H.4.1 issue](https://www.federalreserve.gov/releases/h41/20251229/) is excluded because the delay was five days. [DFF](https://www.newyorkfed.org/markets/reference-rates/additional-information-about-reference-rates) follows the NY Fed next-business-day calendar. Friday-to-Monday is too far apart.

**Coverage limit.** The eight calendar-checked series require [dated evidence](docs/date-comparison.md#maintaining-the-calendar). The current file covers the reviewed two years only. The script prints the latest issue date per group. Unlisted observations stay blank. The other 68 series update directly from Bloomberg. No proxy dates, interpolation or forward fills are used.

**Research limits.** A date does not guarantee availability before the US close. [Fed H.4.1](https://www.federalreserve.gov/releases/h41/) usually appears at 16:30 ET. China PMI is published in the US evening. The calendar screen checks dates only. Bloomberg `PX_LAST` histories can include revised values. See the [comparison and vintage notes](docs/date-comparison.md) before using the sparse series in a backtest.

## Maintenance and checks

The YAML section selects the date rule. The category selects the Excel tab. A simple line maps a variable name to a ticker. Move a line within its section to change its Excel tab. Remove it to stop requesting that variable. Use `frequency: W` or `frequency: Q` for weekly or quarterly Bloomberg releases. Monthly is the default. Avoid classifying economic levels as daily observations.

```powershell
python pull_data.py --plan
python pull_data.py --offline
python -m unittest -q
```

The first command previews missing history without connecting. The second rebuilds from the local cache. The third runs the date-rule tests without Bloomberg. Use `--retry-failed` after resolving a vendor or access error. An existing cache can contain archived histories and historical survey fields. Only active streams and accepted dates enter the exports. A request for a date range can span rejected periods. Those periods are screened individually.

## Series directory

The following values are populated row counts for the reviewed window. The [earlier audit](docs/release-date-audit.md) and [original checklist](docs/release-date-review.md) describe previous configurations.

### Daily Surprise Indices

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `citi_economic_surprise_index_us` | `CESIUSD Index` | Daily observation | 513 |
| `Bloomberg` | `ECSURPUS Index` | Daily observation | 428 |
| `BEGrowth` | `BCMPUSGR Index` | Daily observation | 521 |
| `BEInflation` | `BCMPUSIF Index` | Daily observation | 521 |
| `Industry` | `ECSUINUS Index` | Daily observation | 428 |
| `Housing` | `ECSUHOUS Index` | Daily observation | 428 |
| `Households` | `ECSUPEUS Index` | Daily observation | 428 |
| `Surveys` | `ECSUSUUS Index` | Daily observation | 428 |
| `Retail` | `ECSURTUS Index` | Daily observation | 428 |
| `Labor` | `ECSULBUS Index` | Daily observation | 428 |

### Daily Rates and Credit

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `fed_fund_futures` | `FF1 Comdty` | Daily observation | 502 |
| `5y_5y_US_inflation_expectations` | `USGG5Y5Y Index` | Daily observation | 521 |
| `us_10_yr` | `USGG10YR Index` | Daily observation | 519 |
| `commercial_paper_spread` | `BICLUSSP Index` | Daily observation | 497 |
| `us_real_yield` | `USGGT10Y Index` | Daily observation | 519 |
| `baa_spread_daily` | `BICLB10Y Index` | Daily observation | 497 |
| `Y2` | `USGG2YR Index` | Daily observation | 519 |
| `IG` | `LUACOAS Index` | Daily observation | 519 |
| `HY` | `LF98OAS Index` | Daily observation | 519 |

### Daily Volatility and Risk

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `global_financial_stress` | `GFSI Index` | Daily observation | 521 |
| `implied_vol_tsy` | `MOVE Index` | Daily observation | 498 |
| `bofa_flow` | `GFSIFLOW Index` | Daily observation | 521 |
| `bofa_liquidity_risk` | `GFSIRLIQ Index` | Daily observation | 521 |
| `vix` | `VIX Index` | Daily observation | 515 |

### Daily Global Estimates

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `world_ebitda_ntm` | `MXWO Index` | Daily observation | 521 |
| `world_eps_ntm` | `MXWO Index` | Daily observation | 521 |
| `world_sales_ntm` | `MXWO Index` | Daily observation | 521 |

### Business Surveys

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `ism_manufacturing_pmi` | `NAPMPMI Index` | Bloomberg release | 24 |
| `ism_services_pmi` | `NAPMNMI Index` | Bloomberg release | 24 |
| `china_headline_pmi` | `CPMINDX Index` | Bloomberg release | 24 |
| `ism_orders` | `NAPMNEWO Index` | Bloomberg release | 24 |
| `GACDFSA066MSFRBPHI` | `OUTFGAF Index` | Bloomberg release | 24 |
| `BACTSAMFRBDAL` | `DFEDGBA Index` | Bloomberg release | 24 |
| `CONF` | `CONCCONF Index` | Bloomberg release | 24 |
| `NFIB` | `SBOITOTL Index` | Bloomberg release | 24 |
| `EMPIRE` | `EMPRGBCI Index` | Bloomberg release | 24 |
| `CHICAGO` | `CHPMINDX Index` | Bloomberg release | 24 |
| `new_export_orders_chinese_pmi` | `CPMINEXO Index` | Issuer date within ±1 day | 22 |
| `ism_inventories` | `NAPMINV Index` | Issuer date within ±1 day | 13 |

### Inflation

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `pce_yoy` | `PCE DEFY Index` | Bloomberg release | 22 |
| `core_pce_yoy` | `PCE CYOY Index` | Bloomberg release | 22 |
| `cpi_yoy` | `CPI YOY Index` | Bloomberg release | 22 |
| `core_cpi_yoy` | `CPI XYOY Index` | Bloomberg release | 22 |
| `CPILFESL` | `CPUPAXFE Index` | Bloomberg release | 23 |
| `cpi_mom` | `CPI CHNG Index` | Bloomberg release | 22 |
| `core_cpi_mom` | `CPUPXCHG Index` | Bloomberg release | 22 |
| `core_pce_mom` | `PCE CMOM Index` | Bloomberg release | 22 |

### Growth and Activity

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `ip_mom` | `IP CHNG Index` | Bloomberg release | 22 |
| `durable_mom` | `DGNOCHNG Index` | Bloomberg release | 24 |
| `orders_mom` | `TMNOCHNG Index` | Bloomberg release | 24 |
| `capex_mom` | `CGNOXAI% Index` | Bloomberg release | 24 |
| `construction_mom` | `CNSTTMOM Index` | Bloomberg release | 18 |
| `TCU` | `CPTICHNG Index` | Bloomberg release | 22 |
| `CFNAI` | `CFNAI Index` | Bloomberg release | 20 |
| `gdp_advance` | `GDP CQOQ Index` | Bloomberg release | 7 |

### Consumption and Housing

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `real_pce_mom` | `PCE CHNC Index` | Bloomberg release | 22 |
| `TOTALSA` | `SAARTOTL Index` | Bloomberg release | 24 |
| `PERMIT` | `NHSPATOT Index` | Bloomberg release | 21 |
| `HOUST` | `NHSPSTOT Index` | Bloomberg release | 18 |
| `HSN1F` | `NHSLTOT Index` | Bloomberg release | 18 |
| `retail_mom` | `RSTAMOM Index` | Bloomberg release | 24 |

### Labor

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `UNRATE` | `USURTOT Index` | Bloomberg release | 23 |
| `ICSA` | `INJCJC Index` | Bloomberg release | 96 |
| `CCSA` | `INJCSP Index` | Bloomberg release | 96 |
| `JTSQUR` | `JOLTQUIS Index` | Bloomberg release | 22 |
| `JTSJOR` | `JOLTOPEN Index` | Bloomberg release | 22 |
| `CIVPART` | `PRUSTOT Index` | Bloomberg release | 23 |
| `AWHAETP` | `AWH TOTL Index` | Bloomberg release | 22 |
| `U6RATE` | `USUDMAER Index` | Bloomberg release | 23 |
| `payroll_change` | `NFP TCH Index` | Bloomberg release | 22 |
| `PAYEMS` | `NFP T Index` | Issuer date within ±1 day | 1 |
| `TEMPHELPS` | `USESTEMP Index` | Issuer date within ±1 day | 1 |
| `AHETPI` | `USHE TOT Index` | Issuer date within ±1 day | 1 |

### Rates and Credit

| Variable | Bloomberg ticker | Date basis | Values |
|---|---|---|---:|
| `WALCL` | `FARBAST Index` | Issuer date within ±1 day | 98 |
| `WRESBAL` | `FARBRBFB Index` | Issuer date within ±1 day | 98 |
| `DFF` | `FEDL01 Index` | NY Fed publication calendar within ±1 day | 386 |
