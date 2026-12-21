# BBJ Only

Build **Pair to Pair Comparison.xlsx** from the 36 US indicators in the reviewed Bloomberg ECSU basket. The workbook measures each release against its own history. It uses no consensus estimates.

## Reproduce the December 18, 2026 workbook

Use Windows with Bloomberg Desktop signed in and access to the historical economic releases. The reference environment used Python 3.12.10 and Bloomberg's `blpapi` 3.26.11.1. Install the Bloomberg Python SDK through your firm's approved distribution if your interpreter does not already have it.

```powershell
git clone https://github.com/Kristy1008/BBJ-Only.git
cd BBJ-Only
python -m pip install -r requirements.txt
python -c "import blpapi; print(blpapi.version())"
python pull_data.py
python main.py
```

Use the same Python interpreter for both scripts. Close the workbook before rebuilding it. After setup, you can also run the two files in order from your IDE.

1. **pull_data.py** requests the first releases and checks their dates against a second Bloomberg query. It also requests three monthly BLS employment levels from Bloomberg for payroll scaling. It saves the local cache in `data/releases.parquet`.
2. **main.py** uses that cache and writes a single Excel workbook in the project folder. You can rerun this step offline.

The cutoff defaults to **2026-12-18**. Both scripts check separate fingerprints for the accepted release history and the prior employment levels. A mismatch stops the reference run before it replaces your files. Bloomberg may change historical data or return different coverage under different entitlements. The repository contains no Bloomberg observations or generated workbooks.

For a later run, change `END_DATE` in `pull_data.py` to `"auto"` and run both scripts. This selects the previous weekday. Restore `SNAPSHOT_END` and rerun both scripts to return to the reference configuration. Keep the default settings and `series.csv` unchanged for reproduction.

## Read the workbook

- **Summary** charts the daily score and three-month average directly from Daily. The daily chart starts on January 1, 2006 and runs through the last date in the cache. The three-month chart begins when a full window is available. Both plot every calendar day at full value. Edit `CHART_START` in `main.py` to shorten the displayed period without changing the scores. The nonfarm payroll example links to its source row.
- **Daily** shows the equally weighted mean of active signed scores in B and its trailing three-calendar-month average in C. Columns D and E count live indicators and updates. Columns F onward show the individual scores. Days without updates keep the previous score.
- **Data Quality** lists the release date range including warm-up history, first-value treatment, transformation, direction, data gaps and revised denominators for each indicator. Click an indicator to inspect its latest release in Raw.
- **Raw** shows the reference period, publication date, first value, transformation, rolling mean, sample SD and signed Z-score. Each release uses the prior 60 valid monthly or 260 valid weekly inputs, including pandemic observations. All periods in a joint bulletin use the same earlier history.

All scores and averages are uncapped. A release replaces the previous score for that series. The three-month average includes weekends and all other quiet days. Known revised releases are excluded. The three payroll denominators below can reflect later revisions.

If your cache already includes employment levels, run only `python main.py`. Older caches need a fresh run of `python pull_data.py` first.

## Employment growth

The model standardizes payroll growth in percentage points. Write D for the first reported monthly change and L for the previous reference month's employment level, both in thousands.

```text
Midpoint employment = L + D / 2
Growth (%) = 100 × D / (L + D / 2)
```

| Measure | Net change on the actual release date | Prior employment level from Bloomberg |
|---|---|---|
| Nonfarm payrolls | NFP TCH Index | NFP T Index, total nonfarm |
| ADP private payrolls | ADP CHNG Index | NFP P Index, BLS private payrolls as a proxy |
| Manufacturing payrolls | USMMMNCH Index | USMMMANU Index, manufacturing |

The numerator remains the original ACTUAL_RELEASE. The implied end level is L + D. Bloomberg PX_LAST provides the prior level, which may contain later revisions. This makes the payroll growth rates mixed-vintage estimates. The BLS private series provides a consistent scale going back to the first ADP release in the basket. These levels supply denominators only and receive no independent weight. Missing or duplicate prior months stop the build.

On **Raw**, the payroll rows show the change in D, prior employment in E and growth in G. Column Q adds the first reported change to the prior level to get the implied new level. Columns R–T identify the level ticker, its reference date and the midpoint. The Summary example uses nonfarm payrolls.
