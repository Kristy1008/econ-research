# US economic conditions

Follow the US economy from the overall score down to six groups, twelve subgroups and individual releases. **Run the three scripts in order.** Only the first step connects to Bloomberg.

```sh
python pull_data.py
python main.py
python dashboard.py
```

Use 64-bit Python 3.12 on a signed-in Bloomberg Desktop workstation. You can also run each file in your editor. The scripts use installed packages first. If any are missing they prepare a local `.venv` using [requirements.txt](requirements.txt) and the [Bloomberg Python SDK](https://professional.bloomberg.com/support/api-library/). On a restricted workstation, select an approved interpreter with these packages installed. For breakpoints, select the interpreter with the packages in your editor.

| Step | File to open | What to check |
| --- | --- | --- |
| [pull_data.py](pull_data.py) | [Three Excel and Parquet pairs](#reusable-data-from-pull_datapy) | Open the files in `data/` to reuse the histories in other projects. |
| [pull_data.py](pull_data.py) | `data/us_activity/YYYY-MM-DD/US_Release_Data.xlsx` | **Basket** lists candidates. **Releases** separates reference periods, announcement dates, values and release basis. **Reference history** can contain revisions. |
| [main.py](main.py) | `US_Composite.xlsx` | **Summary** shows Overall and Overall ex AI in columns B and C. **Selection** compares the original review to the current defaults and explains exclusions. **Trend** compares sign reversals and trailing three-month averages. **Tree** traces weights and contributions. **Prints** shows the calculations. |
| [main.py](main.py) | `US_Composite.html` | Open **Overview** and drill down. **Basket editor** changes the browser scenario only. |
| [dashboard.py](dashboard.py) | `data/Indicator_Explorer.html` | Compare saved monthly scores and raw indicators with the S&P 500, earnings, valuation, GDP or another series. |

The two reports appear next to `main.py`. Close the previous Excel report before running. A locked workbook produces a timestamped copy. The console prints the saved paths. Keep generated reports and Bloomberg data local.

## Reusable data from pull_data.py

Each run writes three matching `.parquet` and `.xlsx` pairs directly to the configured output folder (default `data/`). Each Excel file has one **Data** sheet. The first column is **Date**. The remaining headers are full indicator names. Values use Bloomberg units. Blanks mean unavailable or no observation that day. Nothing is forward-filled. The files use all available history through the cutoff. `start_date` controls the score display.

| File stem | Date | Cell value |
| --- | --- | --- |
| `Actual_Release_Date_Initial_Value` | Actual announcement day | Bloomberg `ACTUAL_RELEASE` for A records. Use this for first prints. See the release audit for joint announcements and stage exceptions. |
| `Actual_Release_Date_PX_LAST` | Original announcement day, including approved parent report dates | Latest available `PX_LAST` for the exact same series and reference date. A missing match stays blank. Later revisions can be present, so this view can introduce look-ahead bias. |
| `Period_Date_PX_LAST` | Reference date for economic series or observation day for daily series | `PX_LAST` history including earlier warm-up periods, daily indices and the S&P 500 price. |

For example, the March 2024 payroll release appears under April 5 in both release files and under March 31 in the period file. The second file shows the current historical value on April 5. It does not track when individual revisions became public. A historical cutoff does not restore a past data vintage.

**Joint releases can repeat a date.** Within each date, earlier reference periods appear above the newest one. To align both release tables, match the indicator and date plus row number counted from the bottom of that date. Use the dated `events.parquet` or the **Releases** sheet in `US_Release_Data.xlsx` for explicit reference periods and A/B labels. Excel header comments and the Parquet frame's `attrs["notes"]` identify tickers and any inherited dates.

These tables cover raw Bloomberg series. Calculated proxies stay in the release audit. Fields other than `PX_LAST`, such as forward estimates and trailing EPS, stay in the dated `observations.parquet` and `benchmarks.parquet` files. Close the export workbooks before refreshing.

## Compare historical scores with the market

`main.py` saves the default A+B panel in `data/us_activity/YYYY-MM-DD/scores.parquet`. Its `as_of` index includes the latest cutoff, which may be a partial month. Each column is a score from **Summary**. Browser-only scenarios stay in the browser. The latest pull also stores market observations separately in `benchmarks.parquet`. Rerun `main.py` after each pull, including a same-day refresh.

`dashboard.py` reads this matching pair locally and creates both the interactive explorer and the **Forecast Examples** page. Open **Indicator Explorer** and choose **Saved scores · all** or a score category in the sidebar. The default chart compares Overall with year-over-year growth in Bloomberg blended next-12-month EPS. This measures the change in the forecast over the last year, including the rolling horizon. Choose trailing EPS YoY for a comparison based on trailing earnings. **Level** shows the stored score. **Mean** with three months gives a trailing average for the chart.

The same-period panel compares the last observations of completed periods. The forward panel uses saved quarter-end scores and subsequent outcomes. Treat both as descriptive. The A+B scores can include revised data and historical estimates may be backfilled.

## How to read the inputs

Check **Basket** column O and **Releases** column K for each rule. Apply one Legacy transform per series. **Chg** subtracts the previous reading for surveys, rates and claims. **Pct** divides by the previous level and subtracts one for quantities such as permits. **None** keeps an already reported change, including Bloomberg MoM growth and payroll additions. **Prints** column R identifies the rule and G shows the input to the z-score. Monthly change and acceleration are calculated after scoring for display only.

## Check the numbers

1. In **Releases**, filter column A to `PERMIT`. Copy the latest 62 values in column F, oldest first, to A1:A62 on a blank sheet.
2. Enter `=A2/A1-1` in B2 and fill down through B62. The last percent change is measured against the previous 60 changes. Use `=MEDIAN(-3,(B62-AVERAGE(B2:B61))/STDEV(B2:B61),3)` for the default permit score.
3. Compare with **Prints** and **Tree**. Sum the six signed group contributions for Overall. Count each level only once. A higher inflation score subtracts from Overall.
4. To inspect the calculation in Python, set breakpoints at `# DEBUG` in [key_calculations.py](key_calculations.py) and `# STOP BEFORE OUTPUT` in [main.py](main.py). Debug `main.py` with the default `DEBUG_SERIES = "PERMIT"`.

## Inputs and scope

[config.yml](config.yml) controls the dates and data folder. The default cutoff is the previous weekday. The pull checks every Bloomberg entry in [Economic Indicator Review](Economic_Indicator_Review.xlsx) and four additional series. It reuses saved histories. Use `python pull_data.py --refresh` for a fresh download. Run `main.py` again without a new pull to reuse the last completed local bundle.

The default combines matched first prints, derived first prints and approved revised series on own or parent release dates. Earlier revised observations may help estimate historical means and standard deviations. **A only** provides the stricter comparison. See the [workstation guide](docs/US_Composite.md) for coverage, weights and data limitations.

## Python modules called automatically

| Module | Used by | Role |
| --- | --- | --- |
| [dashboard_assets/runtime.py](dashboard_assets/runtime.py) | All three scripts | Checks the Python environment and dependencies. |
| [key_calculations.py](key_calculations.py) | main.py and output.py | Defines basket membership, transformations, weights and scores. Set calculation breakpoints here when debugging main.py. |
| [output.py](output.py) | pull_data.py and main.py | Writes the reusable histories, the release workbook and the composite reports. |

The explorer also loads the HTML templates and JavaScript in [dashboard_assets](dashboard_assets). Keep that folder with the scripts.
