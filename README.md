# Economic indicator research

## Run on a Bloomberg workstation

Sign in to Bloomberg Desktop. From the checkout, use 64-bit Python 3.12 and run these files in order. The default run needs no command-line arguments.

```sh
python pull_data.py
python dashboard.py
```

1. **Pull the data.** The first script exports 75 configured series to `data/economic_data.parquet` and `data/economic_data.xlsx`. It also caches full accessible histories for the 168 reviewed Bloomberg indicators and three S&P 500 benchmarks. Wait for the chart cache confirmation. The first pull may take several minutes.
2. **Build the two reports.** The second script reads the local cache and review workbook. It does not contact Bloomberg. Open **`data/Summary.html`** in a browser, then follow a signal to **`data/Indicator_Explorer.html`**. Keep both files together. Both include interactive charts and work offline.

The first run checks the current interpreter. If packages are missing it prepares a local `.venv`, installs `requirements.txt` and uses the [Bloomberg API Library](https://professional.bloomberg.com/support/api-library/) for `blpapi`. On a restricted computer use an approved interpreter with these packages available. Access depends on the signed-in account. Missing series are listed in the reports.

Edit `config.yml` for the export start, shared end and output folder. Auto uses the previous completed weekday. The chart cache covers full available histories through that end. Running the report later uses the last completed pull. Run the first script again for a new date. Incremental pulls recheck the last year of chart history and reuse completed same-day requests. The dated export leaves missing observations blank and omits empty series. A locked output workbook results in a separate timestamped file.

## What to read first

**Summary** opens with short-term funding costs versus S&P 500 forward EPS, inflation momentum versus forward P/E, and the Empire State manufacturing survey versus US real GDP. Change the signal on each card or switch between quarterly paths and scatter plots. The shortlist includes counterexamples and signals marked Exclude in the workbook. Use **Hide workbook exclusions** to restrict the view. The underlying decisions remain unchanged.

The upper lines show signals available by each quarter end. Bars directly below show the outcome in the following quarter. Rank correlations and quarter counts update with the local cache. The forecast error reductions and adjusted q values come from the fixed workbook study through 16 Dec 2026. They are separate from the interactive sample. The study did not identify a signal that passed all checks.

**Indicator Explorer** lets you filter, transform and compare individual series. Selecting a summary signal opens the matching feature, forecast target and horizon. The detail page lists the latest five matched observations with the date known, reference period and subsequent outcome. Download all matches for inspection.

## Optional shortcuts

| Run | Behavior |
| --- | --- |
| `python main.py` | Update both reports and open Summary |
| `python main.py --no-open` | Update without launching a browser |
| `python main.py --offline` | Rebuild from existing caches with a covered end date |
| `python main.py --refresh` | Reload full chart histories and retry failed panel requests |

Options such as `pull_data.py --start` or `--end` are for panel-only exports. For the standard workflow, set dates in the configuration and run both scripts without arguments. Keep local reports, data files and hidden caches private. The public workbook omits Bloomberg sample values. The templates in `dashboard_assets/` are required for report generation.

## Comparing indicators with subsequent outcomes

**Historical overlay** shows what each series looked like on its own scale. Dated releases default to steps on publication days. The right axis is a historical comparison. **What happened next?** pairs each quarter-end signal with the subsequent outcome. Selecting a chart idea sets both views. The lower outcome can then be changed independently.

| Target | Outcome after the cutoff |
| --- | --- |
| Forward EPS | Percentage change in Bloomberg blended forward EPS over 3, 6 or 12 months, including horizon roll |
| Forward P/E | Percentage change in the ratio of S&P 500 price to positive forward EPS |
| Real GDP | Annualized growth in the following quarter, using the advance estimate |
| LEI | Compounded first-reported percentage changes for the following three reference months |
| S&P 500 price | Optional forward price change over 3, 6 or 12 months, excluding dividends |

**Timing.** At each quarter end, use the last eligible release or daily observation. A Jan 5 release changes only its own series. Other signals stay at their previously published readings until their next release, for example Jan 12. A new print never changes what was known on Jan 4. The age limits are 7, 14, 45 and 110 days for daily, weekly, monthly and quarterly inputs. These are end-of-day snapshots. Only the forward analysis carries readings to a cutoff. The exported panel keeps blanks. Choosing reference periods disables the forward study for releases. Unverified and calendar-only series remain available for visual review.

**Transform.** Compute the signal before sampling quarter ends. Means use consecutive observations at the original frequency. Change compares endpoints. Trend compares consecutive block means. For levels, acceleration is the newest trend minus the prior trend. For reported changes or growth, use the newest block mean minus the previous mean. Core CPI index and global sales, EPS and EBITDA estimate levels also offer Growth. The former uses one month and the latter use 21 daily observations. Derived features use these growth rates. The Level view retains the original series.

**Reading the plots.** The scatter compares the signal with the future outcome. Pearson measures linear association and Spearman compares ranks. Correlations require 12 pairs. The rolling chart requires 20 consecutive quarters. The final columns of the five-target table compare raw level and acceleration on exactly the same dates. The upper overlay and same-period statistics are descriptive. Six- and twelve-month forward windows overlap. Export paired observations to inspect the quarter end, date known, reference date, signal and outcome.

**Extreme readings.** Choose 10%, 20% or 25% tails. Cutoffs use the signal distribution from 2006 Q4 through 2016 with at least 24 readings. The default view evaluates 2017 onward. Check the median, the number of distinct runs and the range after removing one run at a time. The dashboard offers descriptive comparisons. Repeated searches across thresholds and horizons can overstate a pattern.

For a candidate composite, keep the continuous signal and test two additional terms, `max(0, x - high)` and `max(0, low - x)`. Standardize with information available at the cutoff, cap contributions and evaluate each side separately. Estimate weights on earlier outcomes only. Retain an adjustment only if it improves on the continuous model in a later untouched period and survives omitted episodes.

## Reading the workbook

**20Y Findings** summarizes the five targets, weekly smoothing, acceleration and extreme readings. **20Y Tests** includes 395 training selections and 314 additional acceleration tests. Filter column D for “accel.” to see all 371 acceleration checks. Column U of the main sheet links to results. **Release Clock** illustrates how asynchronous releases enter a time series.

The workbook is a fixed study. The two scripts refresh the exports and interactive statistics. The workbook chooses a transform using only outcomes available by year-end 2016 and measures subsequent performance. The dashboard's earlier sample is by forecast origin and can include outcomes published in 2017. The workbook adjusts across 709 tests. No signal passed both the adjusted association and forecast improvement rules. The interactive variants and tail tables remain exploratory.


[Open the indicator review](Economic_Indicator_Review.xlsx). Column K identifies all 36 distinct releases on the US ECSU screen. Consumption covers 8, Employment 6, Ex-AI Investment 3 and Income 1. The other 18 remain in Other / To Discuss. Column N flags published industry breakdowns. Hover over a flag for its rationale and source. Column P holds editable decisions. Save edits and rerun the dashboard. Use the existing worksheet names and column order.

| Industry breakdown | Meaning |
| --- | --- |
| Yes · Numeric | 40 measures have industry-level figures |
| Yes · Lower frequency | 4 have slower industry editions |
| Yes · Direction only | 9 have industry direction lists such as ISM |
| No | A qualifying industry split was not confirmed for 115 measures |

The dashboard charts the reviewed series. A Yes flag does not download its industry subsets. Each subset needs its own verification before use in an earnings study. See **Sources and Methods** for the Materials examples.

## Dates and interpretation

Dated chart series use initial values matched between reference-period and release-date Bloomberg requests, subject to the documented joint LEI releases. Selecting a reference period moves the plotted value to the period it describes. Daily market observations, calendar links and unverified histories have separate labels. Historical snapshots can include backfills. Inspect each axis before interpreting a chart or its correlation.

For the rationale behind the production groups, see [Bloomberg Data Overview](docs/Bloomberg_Data_Overview.txt).

The final row is a separate external comparison from OpenAI Signals, stored in Sources and Methods. The 168 Bloomberg indicators and the production panel exclude this public series.
