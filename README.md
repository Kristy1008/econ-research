# Economic Indicator Explorer

Sign in to Bloomberg Desktop on the same computer. Clone the repository, then **run `main.py`** with Python 3.12 (64-bit) in your editor or run `python main.py` from the checkout. No date prompts or local data files are required.

The first run uses the current Python installation if it already contains the required packages. Otherwise it creates a local `.venv`, installs the packages in `requirements.txt` and gets `blpapi` from the [Bloomberg API Library](https://professional.bloomberg.com/support/api-library/). On a restricted workstation, use an approved interpreter with these packages installed. Keep the Terminal signed in while the first history requests run.

## What opens

The browser opens `data/Indicator_Explorer.html` when both steps finish. The HTML includes its charts and data. It can be reopened locally without Python or a server. Use the left filters to pick a series. **Compare with** includes S&P 500 price, trailing returns, forward P/E, trailing and forward EPS growth, GDP, the LEI, the US surprise composite and individual indicators. Choose a time range, date basis and level, trend or acceleration.

- **Step 1** runs `pull_data.py` for 75 configured series. It writes `economic_data.parquet` and `economic_data.xlsx` in `data/`. Missing observations stay blank. A series with no qualifying dates is omitted. If Excel locks the workbook, the run saves a timestamped copy and continues.
- **Step 2** runs `dashboard.py` using the review workbook. It requests historical data for 168 Bloomberg series and three S&P 500 series covering price, forward EPS and trailing EPS. Unavailable series appear in a warning. The larger research list includes series with unverified dates. They remain separate from the dated export.

Edit `config.yml` to set the export start, shared end and output folder. The automatic end uses the previous completed weekday. Charts request full accessible history through that end date. The workbook coverage audit runs through 14 Dec 2026. The fixed 20-year study uses the 16 Dec 2026 pull. The chart legend shows the dates actually plotted.

| Run | Behavior |
| --- | --- |
| `python main.py` | Update both outputs and open the dashboard |
| `python main.py --no-open` | Update without launching a browser |
| `python main.py --offline` | Rebuild from existing caches with a covered end date |
| `python main.py --refresh` | Reload full chart histories and retry failed panel requests |

The first pull can take several minutes. On subsequent dates the chart update rechecks the last year of each series. Same-day reruns reuse completed requests. Keep the output folder and its hidden cache private, including any custom output folder. The repository workbook omits Bloomberg sample values.

## Comparing indicators with subsequent outcomes

**Historical overlay** shows what each series looked like on its own scale. Dated releases default to steps on publication days. The right axis can show a past return. **What happened next?** instead pairs each quarter-end signal with the subsequent outcome. Selecting a chart idea sets both views. The lower outcome can then be changed independently.

| Target | Outcome after the cutoff |
| --- | --- |
| S&P 500 | Price change over 3, 6 or 12 months, excluding dividends |
| Forward EPS | Percentage change in Bloomberg blended forward EPS over the same horizons, including horizon roll |
| Forward P/E | Percentage change in the ratio of S&P 500 price to positive forward EPS |
| Real GDP | Annualized growth in the following quarter, using the advance estimate |
| LEI | Compounded first-reported percentage changes for the following three reference months |

**Timing.** At each quarter end, use the last eligible release or daily observation. A Jan 5 release changes only its own series. Other signals stay at their previously published readings until their next release, for example Jan 12. A new print never changes what was known on Jan 4. The age limits are 7, 14, 45 and 110 days for daily, weekly, monthly and quarterly inputs. These are end-of-day snapshots. Only the forward analysis carries readings to a cutoff. The exported panel keeps blanks. Choosing reference periods disables the forward study for releases. Unverified and calendar-only series remain available for visual review.

**Transform.** Compute the signal before sampling quarter ends. Means use consecutive observations at the original frequency. Change compares endpoints. Trend compares consecutive block means. For levels, acceleration is the newest trend minus the prior trend. For reported changes or growth, use the newest block mean minus the previous mean. Core CPI index and global sales, EPS and EBITDA estimate levels also offer Growth. The former uses one month and the latter use 21 daily observations. Derived features use these growth rates. The Level view retains the original series.

**Reading the plots.** The scatter compares the signal with the future outcome. Pearson measures linear association and Spearman compares ranks. Correlations require 12 pairs. The rolling chart requires 20 consecutive quarters. The final columns of the five-target table compare raw level and acceleration on exactly the same dates. The upper overlay and same-period statistics are descriptive. Six- and twelve-month forward windows overlap. Export paired observations to inspect the quarter end, date known, reference date, signal and outcome.

**Extreme readings.** Choose 10%, 20% or 25% tails. Cutoffs use the signal distribution from 2006 Q4 through 2016 with at least 24 readings. The default view evaluates 2017 onward. Check the median, the number of distinct runs and the range after removing one run at a time. The dashboard offers descriptive comparisons. Repeated searches across thresholds and horizons can overstate a pattern.

For a candidate composite, keep the continuous signal and test two additional terms, `max(0, x - high)` and `max(0, low - x)`. Standardize with information available at the cutoff, cap contributions and evaluate each side separately. Estimate weights on earlier outcomes only. Retain an adjustment only if it improves on the continuous model in a later untouched period and survives omitted episodes.

## Reading the workbook

**20Y Findings** summarizes the five targets, weekly smoothing, acceleration and extreme readings. **20Y Tests** includes 395 training selections and 314 additional acceleration tests. Filter column D for “accel.” to see all 371 acceleration checks. Column U of the main sheet links to results. **Release Clock** illustrates how asynchronous releases enter a time series.

The workbook is a fixed study. Running `main.py` refreshes the exports and the interactive statistics. The workbook chooses a transform using only outcomes available by year-end 2016 and measures subsequent performance. The dashboard's earlier sample is by forecast origin and can include outcomes published in 2017. The workbook adjusts across 709 tests. No signal passed both the adjusted association and forecast improvement rules. The interactive variants and tail tables remain exploratory.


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

For the rationale behind the production groups, see [Bloomberg Data Overview](Bloomberg_Data_Overview.txt).

The final row is a separate external comparison from OpenAI Signals, stored in Sources and Methods. The 168 Bloomberg indicators and the production panel exclude this public series.
