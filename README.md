# US economic conditions

The question is **where activity is strong, weak or heating up today**. Selection uses economic relevance, timeliness, existing coverage and overlap. No forecast target or market performance enters the group scores.

## Run the four files in order

Sign in to Bloomberg Desktop on a Windows workstation with 64-bit Python 3.12. Clone or update this checkout. Run these files from the same interpreter or right-click each file in your editor. No date prompts are needed.

```sh
python pull_data.py
python build_dashboard.py
python analyze.py
python analyze_dashboard.py
```

| Step | What it does | What to open |
| --- | --- | --- |
| 1 | Refresh Bloomberg data, cache histories and export both panels | `data/all_indicators.xlsx` and `data/economic_data.xlsx` |
| 2 | Build the separate research explorer for individual X and Y comparisons | `data/Indicator_Explorer.html` |
| 3 | Transform and normalize each input, calculate group scores, save reusable inputs | `data/analysis/monthly_scores.parquet` |
| 4 | Render the interactive monitor | **`data/Economic_Conditions.html`** |

Step 1 is the only Bloomberg step. Steps 2 and 3 work independently after step 1. Step 4 requires the latest step 3 output. Steps 2–4 run locally. Open the HTML files in a browser. The prior market study remains available via Optional examples in the explorer. Its workbook tabs are hidden. The previous combined launcher has been retired.

The first run uses existing packages where available. If needed it prepares a local `.venv`, installs `requirements.txt` and obtains `blpapi` from the [Bloomberg API Library](https://professional.bloomberg.com/support/api-library/). A restricted workstation may require an approved environment. Bloomberg access depends on the logged-in account. Keep generated files, HTML and caches private. If Excel locks a workbook the export gets a timestamped filename.

## What is included

The [review workbook](Economic_Indicator_Review.xlsx) drives the pull. The current edition has 169 Bloomberg series, including the PHLX Semiconductor Sector Index, and one separately labeled historical OpenAI Signals reference. Three additional S&P 500 benchmarks serve the explorer. The Excel and Parquet panels each have one date column followed by named indicators. Missing cells remain empty.

* **all_indicators** contains all 170 review entries. PX_LAST can include revisions. The other fields include blended analyst forecasts. Dates are economic reference periods or observations. The static public series is separate from Bloomberg and lives in the External reference tab.
* **economic_data** contains 71 matched economic release series and 28 daily observations. ACTUAL_RELEASE and ECO_RELEASE_DT are matched to a second Bloomberg request with the release-date override, with the documented joint LEI bulletin exceptions. A single wide cell holds the newest reference month in a joint release. The chart cache retains both records. A calendar link alone never qualifies.
* **Coverage** is account dependent. Unavailable requests are listed at runtime. An unavailable input keeps its column and has no index weight. Raw and dated histories can have different start dates. See Index Selection for dated and reference coverage at the review date. The original 10-year audit remains a separate snapshot.

Set export dates and the output folder in `config.yml`. The default export starts in January 2006. The default end is the previous completed weekday. The chart cache requests full available histories and reuses covered requests. On new dates it refreshes the trailing year to catch reporting lags and revisions. Older revisions may require `python pull_data.py --refresh`. For a covered end date, `python pull_data.py --offline` uses existing histories. The monitor displays monthly results since 2006 with earlier observations available for calibration. A partial final month uses the pull date.

## Selecting and reviewing indicators

Open **Index Selection**. The shaded group, release basket, reference basket and sign columns control the two analysis scripts. The original Proposed Decision column is retained for team discussion. Choose Yes or No for each basket and + or - for direction. To include a series from Other, first assign it to an index group. A reference-only series cannot enter a dated basket. Save and rerun steps 3 and 4. Keep the ID, name, timing and evidence columns aligned across workbook sheets. **Conditions Snapshot** is a fixed discussion page. **Index Method** describes the starting proposals.

The monitor lets you change the as-of date, weighting and timing, add or remove inputs, reverse signs, view underlying or transformed series, inspect contributions and compare the selected score with the saved baseline. All indicators permits cross-group selection. Save and reload JSON for browser-only scenarios. Changes stay local and leave the workbook intact. Export history CSV captures the selected group through the chosen cutoff. The coverage count and pairwise overlap help identify unstable or redundant series.

## Reading the score

* The dated view samples the last eligible release or observation available at each month end. Age limits in days are 7 daily, 14 weekly, 24 biweekly, 50 monthly and 115 quarterly. Current snapshots can contain different reference months. Intraday times are unavailable.
* The reference view can use a different basket. It provides historical context with revised data. Do not splice its history onto the dated series. Nominal income differs from purchasing power. Ex-AI Investment is an approximation because broad orders and output still include some technology.
* Positive levels use symmetric growth over the stated interval. Changes compare endpoints. Averages smooth rates, changes and surveys. Claims use a four-week average. Negative orientation means higher input values imply weaker conditions. Higher inflation denotes more price pressure.
* Standardize the monthly snapshots against up to 120 prior months. Require 36 valid readings, or 12 for early AI measures. Clip signed z-scores to ±3. The group score is a weighted average in standardized component units. It is neither a growth rate nor a probability.
* Equal weighting gives each available z-score an equal share. The optional volatility adjustment uses inverse volatility of changes in those scores over the previous 36 slots. It uses a neutral factor of one below 12 changes, bounds factors to 0.5–2 and caps a normalized share at 50%. With two live components each receives half. This avoids scaling by the same raw volatility twice.
* Require two inputs and at least 60% coverage of the chosen group. Otherwise leave the composite blank. A missing or pre-launch series receives no weight. Changes in membership may move the score. The AI series is provisional and discontinuous. The [Census BTOS wording change](https://www.census.gov/hfp/btos/downloads/AI%20Question%20Wording%20Updates.pdf) resets that series in November 2025. AI infrastructure and semiconductor output are separate historical lenses. [SOX](https://indexes.nasdaqomx.com/Index/Overview/SOX) is an equity benchmark excluded from the physical activity basket.

The [Conference Board method](https://www.conference-board.org/data/bci/index.cfm?id=2154) motivates component-specific transforms and volatility normalization. This monitor reports relative conditions with explicit coverage rules. It omits the official LEI trend adjustment, rebasing and statistical imputation. See the [background notes](docs/Bloomberg_Data_Overview.txt) for historical sector research.
