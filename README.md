# BBJ Only

Build **US Activity.xlsx** from the 36 US indicators in the reviewed Bloomberg ECSU basket. The workbook measures each release against its own history. It uses no consensus estimates.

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

1. **pull_data.py** requests the first releases and checks their dates against a second Bloomberg query. It saves the local cache in `data/releases.parquet`.
2. **main.py** uses that cache and writes **US Activity.xlsx** in the project folder. You can rerun this step offline.

The cutoff defaults to **2026-12-18**. Both scripts check a fingerprint of the accepted Bloomberg records, including the history used for rolling statistics. A mismatch stops the reference run before it replaces your files. Bloomberg may change historical data or return different coverage under different entitlements. The repository contains no Bloomberg observations or generated workbooks.

For a later run, change `END_DATE` in `pull_data.py` to `"auto"` and run both scripts. This selects the previous weekday. Restore `SNAPSHOT_END` and rerun both scripts to return to the reference configuration. Keep the default settings and `series.csv` unchanged for reproduction.

## Trace a score

- **Summary** shows the daily average, the trailing three-month average and a worked payroll example.
- **Daily** holds one latest valid score per series. Each active series has equal weight. The three-month average includes calendar days without releases.
- **Inputs** lists the Bloomberg securities, transformations, directions, coverage and gaps.
- **Prints** shows reference periods, actual release dates, first values, transformations and rolling statistics. Each score uses only the previous 60 valid monthly or 260 valid weekly inputs published before the current bulletin.

The current review basket is held fixed over history. The calculation excludes known revised values and uses no revised warm-up. Net employment changes enter directly. There is no second volatility weighting or cap.
