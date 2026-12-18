# US economic conditions

The question is **where activity is strong, weak or heating up today**. Selection uses economic relevance, timeliness, existing coverage and overlap. No forecast target or market performance enters the group scores.

## Review the selection

Start with [Economic Indicator Review](Economic_Indicator_Review.xlsx). **Survey Data** brings together 25 entries including 13 PMI headlines, components and related measures. Review the six economic groups in **Stage 1 Selection** and use **Economic Indicator Review** for the full series list. The [November 2026 one-page review](docs/US_Economic_Conditions_Nov_2026.pdf) summarizes the six scores and their limitations.

Survey Data is a cross-group classification. The heading covers purchasing managers, regional Fed polls, business conditions, consumer surveys and investor sentiment. Consensus medians are forecasts from economists and are tracked separately. The survey tab distinguishes current group assignments from eligible candidates (Review) and additional context (Context). In the explorer use the research list filter for Survey Data or PMI. The conditions monitor offers the score-eligible subset.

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
| 3 | Compute both baskets and check the results | **`data/analysis/Stage_1_Review.xlsx`** |
| 4 | Render the interactive monitor | **`data/Economic_Conditions.html`** |

Step 1 is the only Bloomberg step. Steps 2 and 3 work independently after step 1. Step 4 requires the latest step 3 output. Steps 2–4 run locally. Open the HTML files in a browser. The prior market study remains available via Optional examples in the explorer. Its workbook tabs are hidden. The previous combined launcher has been retired.

The first run uses existing packages where available. If needed it prepares a local `.venv`, installs `requirements.txt` and obtains `blpapi` from the [Bloomberg API Library](https://professional.bloomberg.com/support/api-library/). A restricted workstation may require an approved environment. Bloomberg access depends on the logged-in account. Keep generated files, HTML and caches private. If Excel locks a workbook the export gets a timestamped filename.

## What is included

The [review workbook](Economic_Indicator_Review.xlsx) drives the pull. The current edition has 169 Bloomberg series, including the PHLX Semiconductor Sector Index, and one separately labeled historical OpenAI Signals reference. Three additional S&P 500 benchmarks serve the explorer. The Excel and Parquet panels each have one date column followed by named indicators. Missing cells remain empty. The Excel exports place survey indicators together on the Survey Data tab. Inclusion choices affect scoring only. The full export always reads the entire review universe.

* **all_indicators** contains all 170 review entries. PX_LAST can include revisions. The other fields include blended analyst forecasts. Dates are economic reference periods or observations. The static public series is separate from Bloomberg and lives in the External reference tab.
* **economic_data** contains 71 matched economic release series and 28 daily observations. ACTUAL_RELEASE and ECO_RELEASE_DT are matched to a second Bloomberg request with the release-date override, with documented joint-release exceptions. A single wide cell holds the newest reference month in a joint release. The chart cache retains both records. A calendar link alone never qualifies.
* **Coverage** is account dependent. The pull checks every review series, the 71 additional raw histories for economic release tickers and all three benchmark fields. A failed request or missing history stops the export and identifies the affected series. A valid history can still be empty inside a short date window. Check **Pull coverage** in the analysis workbook for field-level counts and available dates. Raw and dated histories can have different start dates. See History and Release Dates for coverage at the original review date and Stage_1_Review.xlsx for the new calculation. The original 10-year audit remains a separate snapshot.

Set export dates and the output folder in `config.yml`. The default export starts in January 2006. The default end is the previous completed weekday. The chart cache requests full available histories and reuses covered requests. On new dates it refreshes the trailing year to catch reporting lags and revisions. Older revisions may require `python pull_data.py --refresh`. For a covered end date, `python pull_data.py --offline` uses existing histories. The monitor displays monthly results since 2006 with earlier observations available for calibration. A partial final month uses the pull date.

## Stage 1 selection and interpretation

The six groups are AI Infrastructure, Other Investment, Consumption, Income, Employment and Inflation. Choose from 71 release series, two derived real measures and three B-only AI inputs. The default baskets contain 20 inputs. Daily markets, reference-only data and external series stay outside the scores.

Edit the green columns on **Stage 1 Selection** in the root workbook, save and rerun steps 3 and 4. Before including an unassigned series, give it a group. The old Index Selection, Conditions Snapshot and Index Method tabs remain hidden for reference. Rerun the pull if you change Bloomberg identifiers.

The monitor opens on the latest complete month. A + B is primary. The five non-AI groups also have an A-only comparison. Three series have early B extensions. AI uses revised data on matched parent dates throughout. Weights are capped at 40% except when two active components each receive 50%. Earlier B data can still affect standardization and weights. Use A only for a first-print comparison. Change individual selections and signs, save or restore a scenario locally or export the visible group's history. Scenarios do not change Excel. Housing and business investment use the same denominator and add to the total in the standard basket.

Scores measure current conditions relative to each group's history. A positive inflation score means greater price pressure. The [stage 1 methodology](docs/Stage1.md) explains the dates, transformations, robust scaling, weighting and audit checks. The [Conference Board methodology](https://www.conference-board.org/data/bci/index.cfm?id=2154) motivates volatility normalization. This adaptation omits trend adjustment, rebasing and imputation.

The dated ledger in `data/release_events.parquet` retains every reference period, even when dates coincide. The two wide exports do not include B as a first print. For the historical review use `data/analysis/Stage_1_Review.xlsx`, `monthly_detail.parquet` and `component_history.parquet`. Keep these local.
