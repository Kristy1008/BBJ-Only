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

## Compare the two methods

| Calculation tab | Historical mean and sample SD |
|---|---|
| **Raw** (Direct) | The original calculation uses the latest valid observations including the pandemic. |
| **COVID Adjust** | Omit reference periods from March 2020 through December 2021 inclusive and reach farther back to keep 60 monthly or 260 weekly inputs. |

When upgrading from a cache without employment levels, run `git pull`, `python pull_data.py` and `python main.py` once. Later offline builds need only `python main.py`. Both methods use the same release values, transformations, signs and daily rules.

The adjusted run is a retrospective sensitivity check. It scores pandemic releases on their original publication days. Only the inputs to subsequent estimates of the mean and SD change. For weekly series, the reference date determines eligibility. If a change needs a prior level, use the actual adjacent period even across the cutoff. All periods in one bulletin share the same earlier history.

To audit the adjustment, compare columns G and Q on **COVID Adjust**. G supplies the current score. Q supplies the subsequent rolling windows. The text marker `Excluded` is ignored by COUNT, AVERAGE and STDEV. Column H shows how many usable observations enter each window.

The charts limit each finished line to ±3 using the final four helper columns in Daily. Columns B and C hold the two uncapped daily scores. Columns E and F hold their three-month averages. Columns D and G show COVID Adjust minus Raw. The three-month average always uses the original daily scores, including extreme days.

## Employment growth

Both methods standardize payroll growth in percentage points. Write D for the first reported monthly change and L for the previous reference month's employment level, both in thousands.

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

On **Raw** and **COVID Adjust**, the payroll rows show the change in D, prior employment in E and growth in G. Columns R–T identify the level ticker, its reference date and the midpoint. The Summary example uses nonfarm payrolls.

## Trace a score

- **Summary** shows the daily average, the trailing three-month average and a worked payroll example.
- **Daily** holds one latest valid score per series. Each active series has equal weight. The three-month average includes calendar days without releases.
- **Inputs** lists the Bloomberg securities, transformations, directions, coverage and gaps.
- **Raw** and **COVID Adjust** show reference periods, actual release dates, first values, transformations and rolling statistics. Each score uses only the previous 60 valid monthly or 260 valid weekly inputs published before the current bulletin.

The same row on both calculation tabs represents the same release. The current review basket is held fixed over history. Release inputs exclude known revised prints. The only revised series are the three payroll denominators described above. The score has equal weights after standardization and stays uncapped.
