# Economic Indicator Explorer

Sign in to Bloomberg Desktop on the same computer. Clone the repository, then **run `main.py`** with Python 3.12 (64-bit) in your editor or run `python main.py` from the checkout. No date prompts or local data files are required.

The first run uses the current Python installation if it already contains the required packages. Otherwise it creates a local `.venv`, installs the packages in `requirements.txt` and gets `blpapi` from the [Bloomberg API Library](https://professional.bloomberg.com/support/api-library/). On a restricted workstation, use an approved interpreter with these packages installed. Keep the Terminal signed in while the first history requests run.

## What opens

The browser opens `data/Indicator_Explorer.html` when both steps finish. The HTML includes its charts and data. It can be reopened locally without Python or a server. Use the left filters to pick a series. **Compare with** includes S&P 500 trailing and forward EPS growth, GDP, the LEI, the US surprise composite, ChatGPT work share and individual indicators. Choose a time range, date basis and level, trend or acceleration.

- **Step 1** runs `pull_data.py` for 75 configured series. It writes `economic_data.parquet` and `economic_data.xlsx` in `data/`. Missing observations stay blank. A series with no qualifying dates is omitted. If Excel locks the workbook, the run saves a timestamped copy and continues.
- **Step 2** runs `dashboard.py` using the 169-row review workbook. It requests historical data for 168 Bloomberg series and two S&P 500 earnings benchmarks, then adds the public ChatGPT series. Unavailable series appear in a warning. The larger research list includes series with unverified dates. They remain separate from the dated export.

Edit `config.yml` to set the export start, shared end and output folder. The automatic end uses the previous completed weekday. Charts request full accessible history through that end date. The workbook records a fixed review through 14 Dec 2026. The chart legend shows the dates actually plotted.

| Run | Behavior |
| --- | --- |
| `python main.py` | Update both outputs and open the dashboard |
| `python main.py --no-open` | Update without launching a browser |
| `python main.py --offline` | Rebuild from existing caches with a covered end date |
| `python main.py --refresh` | Reload full chart histories and retry failed panel requests |

The first pull can take several minutes. On subsequent dates the chart update rechecks the last year of each series. Same-day reruns reuse completed requests. Keep the output folder and its hidden cache private, including any custom output folder. The repository workbook omits Bloomberg sample values.

## Reading the workbook

[Open the indicator review](Economic_Indicator_Review.xlsx). Column K identifies releases displayed on Bloomberg ECSU. Column N flags published industry breakdowns. Hover over a flag for its rationale and source. Column P holds editable decisions. Save edits and rerun the dashboard. Use the existing worksheet names and column order.

| Industry breakdown | Meaning |
| --- | --- |
| Yes · Numeric | 40 measures have industry-level figures |
| Yes · Lower frequency | 4 have slower industry editions |
| Yes · Direction only | 9 have industry direction lists such as ISM |
| No | A qualifying industry split was not confirmed for 116 measures |

The dashboard charts the reviewed series. A Yes flag does not download its industry subsets. Each subset needs its own verification before use in an earnings study. See **Sources and Methods** for the Materials examples.

## Dates and interpretation

Dated chart series use initial values matched between reference-period and release-date Bloomberg requests, subject to the documented joint LEI releases. Selecting a reference period moves the plotted value to the period it describes. Daily market observations, calendar links and unverified histories have separate labels. Historical snapshots can include backfills. Inspect each axis before interpreting a chart or its correlation.

ChatGPT data are a fixed, attributed extract of [OpenAI Signals v3.0](https://openai.com/signals/data-download/) by Chatterji et al. (2026), [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). US work-related messages as a share of US consumer messages are expressed in percent at reference month end, July 2024 through September 2026.

For the rationale behind the production groups, see [Bloomberg Data Overview](Bloomberg_Data_Overview.txt).
