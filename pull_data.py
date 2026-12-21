"""Fetch the US release basket, employment levels and a separate Bloomberg benchmark."""
import argparse
from collections import defaultdict
from datetime import date, timedelta, datetime
from pathlib import Path
import hashlib
import math
import time

import pandas as pd

ROOT = Path(__file__).resolve().parent
CACHE = ROOT / "data" / "releases.parquet"
BENCHMARK = "ECSURPUS Index"
BENCHMARK_CACHE = CACHE.with_name("ecsurpus.parquet")
FETCH_START = "1996-01-01"
SNAPSHOT_END = "2026-12-18"
END_DATE = SNAPSHOT_END  # Change to "auto" for the previous weekday.
ACCEPT = ("Matched", "Joint")
SNAPSHOT_HASH = "5be3a0dfc59dfca71ad1892d5380dd8b8aa3657acd36968c6f5e83a6cf7b3c64"


# Levels are revised BLS payrolls in thousands. Private BLS employment scales ADP.
EMPLOYMENT = {"payroll_change": "NFP T Index", "ADP": "NFP P Index",
              "USMMMNCH": "USMMMANU Index"}
PRINT_COLUMNS = ["id", "reference", "published", "value", "stage", "status", "ticker"]
LEVEL_COLUMNS = ["level_ticker", "level_reference", "prior_jobs"]
LEVEL_HASH = "a1d911bca1a1c77f8760391e2c286a2c358b0c9e5add240b1e0b8d6c6de70091"


def add_payroll_levels(frame, history):
    """Match only the preceding reference month, including delayed and joint releases."""
    values = {}
    for ticker in EMPLOYMENT.values():
        for row in history.get(ticker, ()):
            value = row.get("PX_LAST")
            if value is None:
                continue
            date_text = row["date"].isoformat()
            key = (ticker, date_text[:7])
            if key in values or not math.isfinite(value) or value <= 0:
                raise ValueError(f"Invalid or duplicate employment level {key}")
            values[key] = (date_text, float(value))
    frame["level_ticker"] = frame.id.map(EMPLOYMENT)
    matched = []
    for r in frame.itertuples():
        if r.id not in EMPLOYMENT or r.status not in ACCEPT:
            matched.append((None, None))
            continue
        prior = str(pd.Period(r.reference, freq="M") - 1)
        key = (r.level_ticker, prior)
        if key not in values:
            raise ValueError(f"Missing prior employment level {key}. Previous cache retained.")
        matched.append(values[key])
    frame["level_reference"], frame["prior_jobs"] = zip(*matched)


def validate_levels(frame):
    if not set(LEVEL_COLUMNS).issubset(frame):
        raise ValueError("This cache predates payroll scaling. Run pull_data.py once.")
    rows = frame.loc[frame.id.isin(EMPLOYMENT) & frame.status.isin(ACCEPT)]
    periods = pd.to_datetime(rows.reference).dt.to_period("M")
    previous = pd.to_datetime(rows.level_reference).dt.to_period("M")
    if (set(rows.id) != set(EMPLOYMENT) or not rows.level_ticker.eq(rows.id.map(EMPLOYMENT)).all()
            or not previous.eq(periods - 1).all() or not rows.prior_jobs.gt(0).all()
            or not rows.prior_jobs.map(math.isfinite).all()):
        raise ValueError("Review payroll ticker, reference month or prior level. Run pull_data.py.")
    data = rows.sort_values(["id", "reference"])[["id", "reference", *LEVEL_COLUMNS]]
    text = data.to_csv(index=False, lineterminator="\n", float_format="%.17g")
    return hashlib.sha256(text.encode("utf8")).hexdigest()


PRIOR_COLUMNS = ["bulletin_reference", "bulletin_published", "bulletin_prior"]
PRIOR_HASH = "5efeff8bd2ae214eda0ebf85c61a21d945f5932d3fcba5732fd1cd78f168742f"


def add_bulletin_priors(frame, pool):
    """Keep same-day Default permits only as a denominator for a missing prior month."""
    frame["bulletin_reference"] = None
    frame["bulletin_published"] = None
    frame["bulletin_prior"] = float("nan")
    permits = frame.loc[frame.id.eq("PERMIT") & frame.status.isin(ACCEPT)]
    months = set(pd.PeriodIndex(permits.reference, freq="M"))
    for row in permits.itertuples():
        prev = pd.Period(row.reference, freq="M") - 1
        if row.stage != "P" or prev in months:
            continue
        source = pool.get((row.published, prev))
        if source is not None:
            ref, value = source
            frame.loc[row.Index, PRIOR_COLUMNS] = [ref, row.published, value]


def validate_priors(frame):
    if not set(PRIOR_COLUMNS).issubset(frame):
        raise ValueError("Refresh the release cache with pull_data.py for same-day permit comparisons.")
    rows = frame.loc[frame[PRIOR_COLUMNS].notna().any(axis=1)].sort_values("reference")
    months = pd.to_datetime(rows.reference).dt.to_period("M")
    prev = pd.to_datetime(rows.bulletin_reference).dt.to_period("M")
    accepted = frame.loc[frame.id.eq("PERMIT") & frame.status.isin(ACCEPT)]
    if (rows[PRIOR_COLUMNS].isna().any().any() or not rows.id.eq("PERMIT").all()
            or not rows.stage.eq("P").all() or not rows.status.isin(ACCEPT).all()
            or not rows.published.eq(rows.bulletin_published).all()
            or not prev.eq(months - 1).all()
            or prev.isin(pd.to_datetime(accepted.reference).dt.to_period("M")).any()
            or not rows.bulletin_prior.gt(0).all() or not rows.bulletin_prior.map(math.isfinite).all()):
        raise ValueError("Invalid prior-month permit data. Check reference periods and publication dates.")
    data = rows[["id", "reference", *PRIOR_COLUMNS]]
    text = data.to_csv(index=False, lineterminator="\n", float_format="%.17g")
    return hashlib.sha256(text.encode("utf8")).hexdigest()


def check_snapshot(frame):
    """Check every accepted input against the reviewed run, without storing data in Git."""
    level_hash = validate_levels(frame)
    prior_hash = validate_priors(frame)
    end = frame.attrs["end"]
    if END_DATE != "auto" and end != END_DATE:
        raise ValueError("Cache cutoff differs from END_DATE. Run pull_data.py again.")
    if end != SNAPSHOT_END:
        print(f"Custom cutoff {end}. Snapshot comparison skipped.")
        return
    accepted = frame.loc[frame.status.isin(ACCEPT)].sort_values(["id", "reference"])
    text = accepted[PRINT_COLUMNS].to_csv(index=False, lineterminator="\n", float_format="%.17g")
    if hashlib.sha256(text.encode("utf-8")).hexdigest() != SNAPSHOT_HASH:
        raise ValueError(
            "The Bloomberg records differ from the reviewed snapshot. Check release dates, "
            "vintages and entitlements. No output was overwritten. To run fresh data, "
            "set END_DATE to 'auto' and rerun both scripts after the snapshot date."
        )
    if prior_hash != PRIOR_HASH:
        raise ValueError("Same-day permit denominators differ from the reviewed snapshot.")
    if level_hash != LEVEL_HASH:
        raise ValueError("Revised payroll levels differ from the reference snapshot. "
                         "Use the original cache to reproduce it or choose a later END_DATE.")
    print(f"PASS {len(accepted):,} first prints and all payroll and permit denominators match {end}.")


def universe():
    items = pd.read_csv(ROOT / "series.csv", keep_default_na=False).set_index("id")
    if not items.index.is_unique or len(items) != 36 or not items.ticker.is_unique:
        raise ValueError("Expected 36 distinct US ECSU inputs.")
    if set(items.index[items["transform"].eq("Payroll %")]) != set(EMPLOYMENT):
        raise ValueError("Check the three Payroll % rows in series.csv.")
    return items


class Desktop:
    def __enter__(self):
        import blpapi
        self.b = blpapi
        self.session = blpapi.Session()
        if not self.session.start() or not self.session.openService("//blp/refdata"):
            self.session.stop()
            raise ConnectionError("Sign in to Bloomberg Desktop and check API access.")
        self.service = self.session.getService("//blp/refdata")
        return self

    def __exit__(self, *args):
        self.session.stop()

    def responses(self, req):
        self.session.sendRequest(req)
        until = time.monotonic() + 120
        while time.monotonic() < until:
            event = self.session.nextEvent(1000)
            if event.eventType() not in (self.b.Event.RESPONSE, self.b.Event.PARTIAL_RESPONSE):
                continue
            for msg in event:
                response = msg.toPy()
                if response.get("responseError"):
                    raise RuntimeError("Bloomberg request failed. Check Desktop access and overrides.")
                yield response
            if event.eventType() == self.b.Event.RESPONSE:
                return
        raise TimeoutError("Bloomberg did not complete the request.")

    @staticmethod
    def apply_overrides(req, overrides):
        for k, v in overrides.items():
            ov = req.getElement("overrides").appendElement()
            ov.setElement("fieldId", k)
            ov.setElement("value", str(v))

    def fetch(self, tickers, fields, overrides, start, end):
        req = self.service.createRequest("HistoricalDataRequest")
        for t in tickers:
            req.append("securities", t)
        for f in fields:
            req.append("fields", f)
        req.set("startDate", start.replace("-", ""))
        req.set("endDate", end.replace("-", ""))
        req.set("periodicitySelection", "DAILY")
        req.set("nonTradingDayFillOption", "ACTIVE_DAYS_ONLY")
        self.apply_overrides(req, overrides)
        data, errors = defaultdict(list), {}
        for response in self.responses(req):
            q = response.get("securityData", {})
            ticker = q.get("security")
            if ticker not in tickers:
                # Bloomberg may normalize multiple spaces in a security name.
                i = q.get("sequenceNumber", -1)
                if not 0 <= i < len(tickers):
                    raise RuntimeError("Unexpected Bloomberg security identifier")
                ticker = tickers[i]
            if q.get("securityError"):
                errors[ticker] = q["securityError"].get("category", "Security error")
            elif q.get("fieldExceptions"):
                errors[ticker] = "Unavailable fields " + ", ".join(
                    z["fieldId"] for z in q["fieldExceptions"])
            elif "fieldData" in q:
                data[ticker].extend(q["fieldData"])
        return data, errors



# Previously reviewed multi-period bulletins. Dates still have to come from Bloomberg.
BULLETINS = {
    '2013-11-26': (('PERMIT',), ('2013-09', '2013-10')),
    '2013-12-04': (('HSN1F',), ('2013-09', '2013-10')),
    # Census NRS initial estimates for adjacent months. Both Bloomberg
    # reference rows must share the date and the later print must match.
    '2026-01-13': (('HSN1F',), ('2025-09', '2025-10')),
    '2026-02-20': (('HSN1F',), ('2025-11', '2025-12')),
    '2026-05-05': (('HSN1F',), ('2026-02', '2026-03')),
    '2013-11-04': (('orders_mom',), ('2013-08', '2013-09')),
    '2013-12-02': (('construction_mom',), ('2013-09', '2013-10')),
    '2025-12-23': (('ip_mom', 'TCU'), ('2025-10', '2025-11')),
    '2026-01-21': (('construction_mom',), ('2025-09', '2025-10')),
    '2026-02-27': (('construction_mom',), ('2025-11', '2025-12')),
    '2026-05-07': (('construction_mom',), ('2026-02', '2026-03')),
    '2025-12-16': (('payroll_change', 'USMMMNCH'),
                   ('2025-10', '2025-11')),
    '2026-01-22': (('PersIncome', 'NominalPCE'), ('2025-10', '2025-11')),
    '2019-03-01': (('PersIncome',), ('2018-12', '2019-01')),
    '2019-04-29': (('NominalPCE',), ('2019-02', '2019-03')),
    '2013-12-18': (('HOUST',), ('2013-09', '2013-10', '2013-11')),
    '2026-01-09': (('HOUST',), ('2025-09', '2025-10')),
    '2026-02-18': (('HOUST',), ('2025-11', '2025-12')),
    '2026-04-29': (('HOUST',), ('2026-02', '2026-03')),
}

# Both series appeared on the same day, but continuing claims lag by one week.
CLAIMS_BULLETINS = {
    ('2025-11-20', key): tuple(str(day.date()) for day in pd.date_range(start, periods=8, freq='7D'))
    for key, start in [('ICSA', '2025-09-26'), ('CCSA', '2025-09-19')]
}
JOINT = {'2026-01-23': {'2025-10', '2025-11'}, '2026-04-30': {'2026-02', '2026-03'}}



def by_date(rows):
    out = {}
    for row in rows:
        value = row.get("ACTUAL_RELEASE")
        if value is None or not math.isfinite(value):
            continue
        key = row["date"].isoformat()
        if key in out and out[key] != row:
            raise ValueError(f"Conflicting records for {key}")
        out[key] = row
    return out


def reviewed_group(key, day, refs):
    if (day, key) in CLAIMS_BULLETINS:
        return sorted(refs) == list(CLAIMS_BULLETINS[day, key])
    names, expected = BULLETINS.get(day, ((), ()))
    if key == "LEImom":
        names, expected = ("LEImom",), JOINT.get(day, ())
    return key in names and sorted(r[:7] for r in refs) == sorted(expected)


def reconcile(key, periods, releases, stage, end):
    """The event clock must come from the same security and selected stage."""
    dates = defaultdict(list)
    for ref, rec in sorted(periods.items()):
        stamp = rec.get("ECO_RELEASE_DT")
        if stamp:
            text = str(int(stamp))
            day = datetime.strptime(text, "%Y%m%d").date().isoformat()
            if day <= end:
                dates[day].append(ref)
    for day, refs in dates.items():
        other = releases.get(day, {}).get("ACTUAL_RELEASE")
        confirmed = other is not None and math.isclose(
            periods[refs[-1]]["ACTUAL_RELEASE"], other, abs_tol=1e-9)
        joint = len(refs) > 1 and reviewed_group(key, day, refs)
        basis = "Unmatched"
        if confirmed and len(refs) == 1:
            basis = "Matched"
        elif joint and confirmed:
            basis = "Joint"
        for ref in refs:
            status = basis
            if (key == "HSN1F" and ref[:7] == "2013-09") or (
                key == "PERMIT" and stage == "P" and ref[:7] in {"2025-09", "2025-11", "2026-02"}):
                status = "Revised"
            yield [key, ref, day, periods[ref]["ACTUAL_RELEASE"], stage or "Default", status]


def fetch_benchmark(api, end):
    """Keep Bloomberg's dated index observations separate from economic releases."""
    data, errors = api.fetch([BENCHMARK], ["PX_LAST"], {}, FETCH_START, end)
    if errors or not data.get(BENCHMARK):
        raise RuntimeError(f"No {BENCHMARK} history. Check Bloomberg access. {errors}")
    quotes = pd.DataFrame(data[BENCHMARK], columns=["date", "PX_LAST"]).dropna(subset=["PX_LAST"])
    quotes["date"] = pd.to_datetime(quotes.date)
    quotes = quotes.sort_values("date").reset_index(drop=True)
    if (quotes.empty or not quotes.date.is_unique or not quotes.date.between(FETCH_START, end).all()
            or not quotes.PX_LAST.map(math.isfinite).all()):
        raise ValueError(f"Invalid {BENCHMARK} observations. Previous cache retained.")
    quotes.attrs = {"ticker": BENCHMARK, "field": "PX_LAST", "end": end}
    return quotes


def save_benchmark(quotes):
    temp = BENCHMARK_CACHE.with_suffix(".partial")
    quotes.to_parquet(temp, index=False)
    temp.replace(BENCHMARK_CACHE)
    print(f"{BENCHMARK}: {len(quotes):,} observations through {quotes.date.max():%Y-%m-%d}")


def pull(*, benchmark_only=False):
    if benchmark_only:
        if not CACHE.exists():
            raise FileNotFoundError("Run pull_data.py without options to create the release cache first.")
        releases = pd.read_parquet(CACHE)
        check_snapshot(releases)
        with Desktop() as api:
            save_benchmark(fetch_benchmark(api, releases.attrs["end"]))
        return
    # Request through month-end for surveys, but use only releases up to the cutoff.
    cutoff = date.today() - timedelta(days=1)
    while cutoff.weekday() >= 5:
        cutoff -= timedelta(days=1)
    end = cutoff.isoformat() if END_DATE == "auto" else date.fromisoformat(END_DATE).isoformat()
    upper = str((pd.Timestamp(end) + pd.offsets.MonthEnd(0)).date())
    items = universe()
    rows = []
    permit_priors = {}
    with Desktop() as api:
        for stage in ("", "P"):
            jobs = items.loc[(items.stage == stage) | ((stage == "") & items.preliminary_from.ne(""))]
            options = {"RELEASE_STAGE_OVERRIDE": stage} if stage else {}
            for i in range(0, len(jobs), 8):
                batch = jobs.iloc[i:i+8]
                tickers = batch.ticker.tolist()
                periods, err = api.fetch(tickers, ["ACTUAL_RELEASE", "ECO_RELEASE_DT"],
                                          options, FETCH_START, upper)
                by_release, err2 = api.fetch(tickers, ["ACTUAL_RELEASE"],
                                             dict(options, RELEASE_DATE_OVERRIDE=1), FETCH_START, end)
                if err or err2:
                    raise RuntimeError(f"Bloomberg returned errors. Previous cache retained. {err} {err2}")
                for key, info in batch.iterrows():
                    for row in reconcile(key, by_date(periods[info.ticker]),
                                         by_date(by_release[info.ticker]), stage, end):
                        if info.preliminary_from and (row[2] >= info.preliminary_from) != bool(stage):
                            # Default may carry the earlier month on the preliminary release day.
                            # Require its own release-date match before using it as a denominator.
                            if key == "PERMIT" and not stage and row[5] == "Matched":
                                permit_priors[(row[2], pd.Period(row[1], freq="M"))] = (row[1], row[3])
                            continue
                        rows.append(row)
                print(f"Received {len(tickers)} series at {stage or 'default'} stage.", flush=True)
        prior_start = (date.fromisoformat(FETCH_START) - timedelta(days=1)).isoformat()
        levels, errors = api.fetch(list(EMPLOYMENT.values()), ["PX_LAST"], {}, prior_start, end)
        if errors:
            raise RuntimeError(f"Employment levels unavailable. Previous cache retained. {errors}")
        quotes = fetch_benchmark(api, end)
    frame = pd.DataFrame(rows, columns=PRINT_COLUMNS[:-1])
    frame["ticker"] = frame.id.map(items.ticker)
    frame = frame.sort_values(["id", "reference"]).reset_index(drop=True)
    live = frame[frame.status.isin(ACCEPT)]
    if set(live.id) != set(items.index) or live.duplicated(["id","reference"]).any():
        raise RuntimeError("Missing or duplicate first prints. Previous cache retained.")
    add_payroll_levels(frame, levels)
    add_bulletin_priors(frame, permit_priors)
    frame.attrs = {"end": end, "field": "ACTUAL_RELEASE", "start": FETCH_START, "level_field": "PX_LAST"}
    check_snapshot(frame)
    CACHE.parent.mkdir(exist_ok=True)
    temp = CACHE.with_suffix(".partial")
    frame.to_parquet(temp, index=False)
    save_benchmark(quotes)
    temp.replace(CACHE)
    print(f"{CACHE} through {end}\n{frame.status.value_counts().to_string()}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--benchmark-only", action="store_true",
                        help="Fetch just the surprise index through the existing release cutoff.")
    pull(benchmark_only=parser.parse_args().benchmark_only)
