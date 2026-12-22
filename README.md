# BBJ Only

Build **US Activity - Z Index - Review.xlsx** from the 36 US indicators in the reviewed Bloomberg ECSU basket. The workbook measures each release against its own history. It uses no consensus estimates.

## Reproduce the December 18, 2026 workbook

Use Windows with Bloomberg Desktop signed in and access to the historical economic releases. The reference environment used Python 3.12.10 and Bloomberg's `blpapi` 3.26.11.1. Install the Bloomberg Python SDK through your firm's approved distribution if your interpreter does not already have it.

```powershell
git clone https://github.com/Kristy1008/BBJ-Only.git
cd BBJ-Only
python -m pip install -r requirements.txt
python -c "import blpapi; print(blpapi.version())"
python pull_data.py
python main.py
python compare_lei.py
```

Use the same Python interpreter for all three scripts. Close the output workbooks before rebuilding them. After setup, you can run the files in order from your IDE.

1. **pull_data.py** requests the first releases and checks their dates against a second Bloomberg query. It also requests three monthly BLS employment levels for payroll scaling and checks same-day prior values for building permits. It saves the releases in `data/releases.parquet` and the Bloomberg ECO US Surprise Index (`ECSURPUS Index`, `PX_LAST`) in `data/ecsurpus.parquet`.
2. **main.py** uses that cache and writes a single Excel workbook in the project folder. You can rerun this step offline.
3. **compare_lei.py** reads the same cache offline and writes **US Activity - Z vs LEI Index - Review.xlsx**. If you already have both current cache files, you can rerun this script alone.

The cutoff defaults to **2026-12-18**. The reference run checks separate fingerprints for the accepted release history, prior employment levels and same-day permit denominators. A mismatch stops the reference run before it replaces your files. Bloomberg may change historical data or return different coverage under different entitlements. The repository contains no Bloomberg observations or generated workbooks.

For a later run, change `END_DATE` in `pull_data.py` to `"auto"` and run the three scripts. This selects the previous weekday. Restore `SNAPSHOT_END` and rerun the scripts to return to the reference configuration. Keep the default settings and `series.csv` unchanged for reproduction.

If the release cache already includes the same-day permit denominators, refresh only the benchmark for that cutoff with `python pull_data.py --benchmark-only`, then run `python main.py`. For a new or older cache, run the full pull.

## Daily activity indices

Both reports start at 100 just before January 1, 2006. Add new contributions on the actual release date. A quiet day leaves all levels unchanged. Weekly initial and continuing jobless claims receive a factor of 0.25 in both methods. The adjustment reduces their frequency advantage without imposing a target share of variance.

- **Z index** uses the previous 60 monthly or 260 weekly valid inputs, including COVID. Each release gets its own signed Z, capped at ±3 before the frequency adjustment. Add the result divided by 36 to the previous overall level, and the result divided by the number of indicators in its group to the previous group level. A monthly +5 becomes +3 and adds 0.08333 index point overall. The equivalent weekly release adds 0.02083 point. The six group levels weighted by group size divided by 36 reproduce the overall index every day.
- **LEI-style** first bounds each transformed release at its own calibration mean ±3 sample SD, then applies its sign, inverse-SD weight and frequency factor. Divide the weighted contribution by 100 for a decimal rate. Sum new rates on the same date and multiply the previous index by one plus their sum. This applies separately to the overall index and six groups. The full basket weights combine group returns. The untrimmed fit uses 2006–2025 reference periods excluding March 2020 through December 2021. Those releases remain in the live indices. This comparison uses a fixed historical calibration with no trend adjustment. Earlier observations therefore reflect later information.
- **Summary** shows Overall and six group levels. In the comparison workbook, each chart shows Z on the left axis and LEI-style on the right. Both start at 100. LEI-style retains average growth, including inflation, so compare movements using **Three Months Change**. This sheet shows three-month Z changes in index points and LEI-style percentage changes, with the Bloomberg surprise benchmark in a separate chart. The overlay holds prior quotes only for display. No benchmark quote enters the indices.
- **Acceleration** shows momentum, the current three-month change less the three-month change three calendar months earlier. Z uses index points and LEI-style uses percentage points.
- Start with **Z Calculation** or **LEI Calculation**. Click **Example** for a recent day with several releases or **Latest** for the last calendar day. A–F stay visible as you scroll. The **Six groups** link opens group levels and contributions on the same sheet.
- **One row per day.** G–AP show the 36 indicators, grouped by category. On **Z Calculation**, click any daily indicator cell to see its formula. COUNTIFS checks the release date and the presence of a score in Raw. SUMIF adds all eligible scores for that date before the row 5 factor applies. No score returns an empty string. A published zero stays visible and counts as a release. Shading marks eligible releases. Filter column C to review release dates only. Keep the calendar in its original order.
- **Z Calculation** shows the signed, capped Z times its frequency factor. D sums the row, E divides by the full count in B4, and F adds that point move to B, the previous level. D4 and F4 hold the common cap and weekly factor.
- **LEI Calculation** has fill-down formulas in B–BB from row 9. G–AP check each indicator's eligible dates in LEI column Z, sum the signed bounded inputs in LEI column L for the day, then multiply by the row 5 weight and divide by 100. The weight includes the weekly factor. A missing release displays a blank and a reported zero stays visible. C counts all eligible periods, D sums returns and E shows the point move. F compounds the previous level by one plus D. A quiet day leaves the previous level intact in both methods.
- Further right, AQ–AV show group levels and AW–BB show group contributions. BC–BW give 3M, 1M and 1W changes in points for Z and percentages for LEI-style. BX–CD retain the daily percent changes. CE–CK show momentum. CL–CM on Z Calculation hold benchmark quotes and display values. CN reconciles the six weighted levels to the total.
- **Release Log** is a sortable Excel table of values, with one row per eligible reference period. It is independent of the calculation formulas. Index levels after each release follow the original order of release date, ticker and reference date. This is an accounting sequence without intraday timestamps. The last row for each date gives its closing index. LEI-style uses the previous close times one plus the cumulative return so far that day. It compounds only once per date.
- **Data Quality** in the Z workbook covers first-print history, dates, transformation choices and gaps. **Weights** in the comparison workbook reports untrimmed calibration SDs, weights and limits. **Spot Checks** compares selected releases to agency bulletins.

Close the workbooks before rerunning. If Excel blocks replacement, the scripts print a separate filename in the same directory.

## Delayed and combined releases

- Updates use the actual publication date, even if the reference period is several months earlier. A delayed release never rewrites earlier scores. Age flags after 92 days for monthly series or 28 days for weekly series are descriptive only.
- For permits, a single preliminary release can arrive with a prior month available only at Bloomberg’s Default stage. Use that Default value solely as the denominator when the ticker and publication date match, the reference month immediately precedes the preliminary reading and both stages pass separate date checks. This denominator can be revised and is never treated as an additional first print. The current print stays preliminary.
- Other single releases after a gap use the previous available print for differences or percent changes. This measures the full interval without interpolation or annualization. Raw columns U–W show the prior source, reference period and span. Unemployment in November 2025, for example, compares with September 2025. No score is produced without a usable input, sufficient history and positive SD.
- For simultaneous releases of multiple periods of one indicator, keep adjacent comparisons and count every eligible period once. The calculation sheets sum these periods in one cell per date and indicator, with a comment listing the periods. Column C counts periods. Every score in a bulletin uses only information from earlier publication days for the rolling mean and SD.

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

On **Raw** in the Z workbook, the payroll rows show the change in D, prior employment in E and growth in G. Column Q adds the first reported change to the prior level to get the implied new level. Columns R–T identify the level ticker, its reference date and the midpoint.
