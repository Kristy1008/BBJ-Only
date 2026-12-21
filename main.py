"""Build one Excel workbook from the local Bloomberg first-print cache."""
from pathlib import Path
from tempfile import TemporaryDirectory

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from pull_data import ACCEPT, BENCHMARK, BENCHMARK_CACHE, CACHE, ROOT, check_snapshot, universe

# Change these settings here and rerun main.py. No new pull is needed.
START = "2006-01-01"
HISTORY_YEARS = 5
CHART_START = "2006-01-01"
OUTPUT = ROOT / "US Activity - Raw.xlsx"
MAX_AGE = {"Monthly": 92, "Weekly": 28}
FIRST = 6  # Excel row of first record in each detail sheet


def transform(f, rule, periods):
    """Use a verified prior from this bulletin before comparing across a gap."""
    f["prior_source"] = ""
    f["prior_reference"] = pd.NaT
    f["span"] = np.nan
    if rule in ("Reported", "Diffusion"):
        return f.value, f.value * np.nan
    span = pd.Series(periods.asi8, index=f.index).diff()
    # A single delayed release still updates the score. With multiple periods,
    # keep the adjacent-period rule to avoid counting an earlier period twice.
    single = ~f.published.duplicated(keep=False) & f.status.ne("Joint")
    use_previous = span.eq(1) | (span.gt(1) & single)
    prior = f.value.shift().where(use_previous)
    f["prior_reference"] = f.reference.shift().where(use_previous)
    f["span"] = span.where(use_previous)
    f.loc[use_previous, "prior_source"] = "Prior print"
    f.loc[span.gt(1) & single, "prior_source"] = "Prior print across gap"
    # The earlier month can be present under Default on the very same day.
    # This verified basis is never a separate event or a new score.
    if "bulletin_prior" in f:
        same_day = f.bulletin_prior.notna()
        if same_day.any():
            prior = prior.mask(same_day, f.bulletin_prior)
            f.loc[same_day, "prior_reference"] = pd.to_datetime(f.loc[same_day, "bulletin_reference"])
            f.loc[same_day, "span"] = 1
            f.loc[same_day, "prior_source"] = "Same-day Default"
    if rule == "Growth":
        return 100 * (f.value / prior.replace(0, np.nan) - 1), prior
    if rule == "Difference":
        return f.value - prior, prior
    raise ValueError(rule)


def release_scores(records, info):
    """Every print in one bulletin uses the same strictly earlier calibration history."""
    f = records.sort_values("reference").reset_index(drop=True).copy()
    weekly = info.frequency == "Weekly"
    periods = pd.PeriodIndex(f.reference, freq="W-FRI" if weekly else "M")
    if (f.empty or not periods.is_unique or not f.published.is_monotonic_increasing
            or not f.ticker.eq(info.ticker).all() or not np.isfinite(f.value).all()
            or not (f.published.to_numpy() >= periods.start_time.to_numpy()).all()):
        raise ValueError(f"Check dates, ticker and first prints for {info.name}")
    if info["transform"] == "Payroll %":
        # Use the prior BLS level plus half the first reported change.
        # No revised change or current-month employment level enters the numerator.
        f["prior"] = f.prior_jobs
        f["prior_source"] = "Revised payroll level"
        f["prior_reference"] = f.level_reference
        f["span"] = 1
        f["midpoint"] = f.prior + f.value / 2
        if not f.midpoint.gt(0).all():
            raise ValueError(f"Invalid payroll denominator for {info.name}")
        f["x"] = 100 * f.value / f.midpoint
    else:
        f["x"], f["prior"] = transform(f, info["transform"], periods)
    window = HISTORY_YEARS * (52 if weekly else 12)
    # Store the row bounds so Excel can show the same simple ranges as Python.
    stats = []
    valid = []
    for day, block in f.groupby("published", sort=False):
        history = valid[-window:]
        lo = history[0] if history else None
        hi = block.index[0] - 1
        values = f.x.to_numpy()[history]
        avg = values.mean() if len(values) else np.nan
        sd = values.std(ddof=1) if len(values) > 1 else np.nan
        for j in block.index:
            stats.append((lo, hi, len(history), avg, sd))
            if pd.notna(f.at[j, "x"]):
                valid.append(j)
    f[["lo", "hi", "n", "mean", "sd"]] = pd.DataFrame(stats)
    eligible = f.n.eq(window) & f.sd.gt(0) & f.x.notna()
    f["z"] = (f.x - f["mean"]) / f.sd.where(eligible)
    f["signed"] = info.sign * f.z
    if not f.z.notna().any():
        raise ValueError(f"History too short for {info.ticker}. Check the pull or window.")
    return f


def daily_scores(frames, items, dates):
    """One equal vote per active indicator. Replacement only, no accumulation."""
    # Use a shared calendar including pre-start releases to initialize the first day.
    last, rows = {}, {}
    for k, f in frames.items():
        updates = f.dropna(subset=["signed"]).drop_duplicates("published", keep="last")
        last[k] = updates.set_index("published").signed
        rows[k] = updates.set_index("published").row
    events = pd.DataFrame(last).sort_index()
    addresses = pd.DataFrame(rows).reindex(events.index)
    clock = events.index.union(dates).sort_values()
    # Age is a disclosure only. A score stays live until the next valid print.
    held = events.reindex(clock).ffill().loc[dates]
    links = addresses.reindex(clock).ffill().loc[dates]
    daily = pd.DataFrame(index=dates)
    daily["stale"] = 0
    for k in frames:
        released = events[k].dropna().index
        last_day = pd.Series(released, index=released).reindex(dates, method="ffill")
        age = (dates.to_series() - last_day).dt.days
        daily["stale"] += age.gt(MAX_AGE[items.at[k, "frequency"]]).astype(int)
    daily["avg"] = held.mean(axis=1)
    daily["live"] = held.count(axis=1)
    daily["updates"] = events.reindex(dates).count(axis=1)
    # An exact calendar window (t minus three months, t], weekends included.
    left = dates - pd.DateOffset(months=3)
    daily["first"] = dates.searchsorted(left, side="right")
    daily["three"] = [daily.avg.iloc[j:i+1].mean() if left[i] >= dates[0]-pd.Timedelta(days=1)
                      else np.nan for i, j in enumerate(daily["first"])]
    if daily.live.min() == 0 or pd.isna(daily.three.iloc[-1]):
        raise ValueError("Select a date range with live inputs and three months of daily scores.")
    quiet = daily.updates.eq(0) & (daily.index > dates[0])
    if not held.diff().fillna(0).loc[quiet].eq(0).all().all() or daily.live.diff().loc[quiet].ne(0).any():
        raise ValueError("A quiet day changed the daily composite.")
    return daily, held, links


def calculate():
    items = universe()
    if not CACHE.exists():
        raise FileNotFoundError("Run pull_data.py first with Bloomberg Desktop signed in.")
    raw = pd.read_parquet(CACHE)
    check_snapshot(raw)
    end = pd.Timestamp(raw.attrs["end"])
    if raw.attrs.get("field") != "ACTUAL_RELEASE" or not set(raw.id) == set(items.index):
        raise ValueError("Wrong cache. Run pull_data.py again.")
    f = raw.loc[raw.status.isin(ACCEPT)].copy()
    for field in ("published", "reference", "level_reference"):
        f[field] = pd.to_datetime(f[field])
    if f.published.isna().any() or f.published.max() > end:
        raise ValueError("Release date outside the snapshot.")
    frames = {}
    row = FIRST
    for k, info in items.iterrows():
        frame = release_scores(f.loc[f.id.eq(k)], info)
        frame["row"] = np.arange(row, row + len(frame))
        frames[k] = frame
        row += len(frame)
    grid = pd.date_range(START, end, name="Date")
    daily, held, links = daily_scores(frames, items, grid)
    return items, frames, daily, held, links


NAVY = "#123449"
TEAL = "#006E69"
GOLD = "#B15B24"
BLUE = "#246095"
NUM = '0.0000;[Red](0.0000);0.0000'
DATE = 'yyyy-mm-dd'
# The payroll transform already multiplies by 100. Show a literal percent sign.
RATE = '0.00000"%";[Red](0.00000"%");0.00000"%"'


def input_description(info):
    """Describe exactly what goes into the historical mean and SD."""
    rule = info["transform"]
    if rule == "Reported":
        return "As reported", "Use the published monthly change" if info.unit != "%" else "Use the reported month-over-month %"
    if rule == "Diffusion":
        return "Index level", "Use the published index level"
    if rule == "Growth":
        return "Percent change", "100 × (current ÷ prior − 1)"
    if rule == "Difference":
        if info.frequency == "Weekly":
            return "Difference", "Current − prior (thousands)"
        unit = "percentage points" if info.unit == "%" else "index points"
        return "Difference", f"Current − prior ({unit})"
    if rule == "Payroll %":
        return "Payroll growth", "100 × change ÷ midpoint employment"
    raise ValueError(rule)


def load_benchmark(dates):
    """Align actual Bloomberg dates only. Blank dates stay blank in Daily."""
    if not BENCHMARK_CACHE.exists():
        raise FileNotFoundError("Run python pull_data.py --benchmark-only before building the charts.")
    quotes = pd.read_parquet(BENCHMARK_CACHE)
    if (quotes.attrs.get("ticker") != BENCHMARK or quotes.attrs.get("field") != "PX_LAST"
            or quotes.attrs.get("end") != dates[-1].date().isoformat()
            or not quotes.date.is_unique or not np.isfinite(quotes.PX_LAST).all()):
        raise ValueError("Benchmark cache mismatch. Run python pull_data.py --benchmark-only.")
    return quotes.set_index("date").PX_LAST.reindex(dates)


def write_excel(path, raw):
    items, frames, daily, held, links = raw
    if not items.indicator.str.casefold().is_unique:
        raise ValueError("Indicator names must be unique for the Excel sign lookup.")
    benchmark = load_benchmark(daily.index)
    start = daily.index.searchsorted(pd.Timestamp(CHART_START))
    three_start = max(start, daily.index.get_loc(daily.three.first_valid_index()))
    if three_start >= len(daily)-1 or benchmark.iloc[three_start:].count() < 2:
        raise ValueError("Check CHART_START and Bloomberg index coverage for the overlay.")
    component_start = 5
    component_end = component_start + len(items) - 1
    book = xlsxwriter.Workbook(str(path), {"tmpdir": str(path.parent), "strings_to_urls": False})
    summary, days, quality, prints = [
        book.add_worksheet(n) for n in ("Summary", "Daily", "Data Quality", "Raw")]
    book.set_properties({"title": "US economic activity", "author": "Economic Research"})

    def fmt(**kw):
        return book.add_format(dict({"font_name":"Calibri", "font_size":10, "valign":"vcenter",
                                     "font_color":NAVY}, **kw))
    title = fmt(font_size=17, bold=True, font_color="white", bg_color=NAVY, indent=1)
    note = fmt(bg_color="#EAF3F5", text_wrap=True, indent=1)
    body = fmt(text_wrap=True, indent=1)
    link = fmt(font_color=BLUE, underline=1, indent=1, text_wrap=True)
    colheads = [fmt(bg_color=color, font_color="white", align="center", text_wrap=True, bold=True)
                for color in (NAVY, TEAL, GOLD)]
    cache = {}
    def style(row, mask=None, kind="plain"):
        key = row % 2, mask, kind
        if key not in cache:
            bg = ["#FFFFFF", "#F3F7F9"][row % 2]
            ink = {"source":BLUE, "score":TEAL, "ma":GOLD, "warn":GOLD}.get(kind, NAVY)
            if kind in ("ma", "score"):
                bg = "#E6F5F1" if kind == "score" else "#FFF1E6"
            cache[key] = fmt(bg_color=bg, font_color=ink, bold=kind in ("ma", "score"),
                             text_wrap=kind=="wrap", indent=1, num_format=mask or "General",
                             align="right" if mask else "left")
        return cache[key]

    def put(sheet, row, j, value, mask=None, expr=None, kind="plain"):
        if pd.isna(value):
            return
        st = style(row, mask, kind)
        if expr:
            cached = (value - pd.Timestamp("1899-12-30")).days if mask == DATE else float(value)
            sheet.write_formula(row-1, j, "=" + expr, st, cached)
        elif mask == DATE:
            sheet.write_datetime(row-1, j, value.to_pydatetime(), st)
        else:
            sheet.write(row-1, j, value, st)

    def setup(sheet, name, caption, headers, widths, lock, accent, limit, destinations):
        sheet.hide_gridlines(2)
        sheet.set_zoom(85)
        sheet.set_tab_color(TEAL if sheet in (summary, days) else "#6B8693")
        sheet.set_landscape()
        sheet.fit_to_pages(1, 0)
        sheet.set_margins(.25, .25, .3, .3)
        sheet.set_default_row(18)
        sheet.merge_range(0, 0, 0, limit-1, name, title)
        sheet.set_row(0, 34)
        sheet.merge_range(1, 0, 1, limit-1, caption, note)
        sheet.set_row(1, 30)
        for j, tab in destinations:
            sheet.write_url(2, j, f"internal:'{tab}'!A1", link, tab + " →")
        sheet.set_row(2, 23)
        for j, w in enumerate(widths):
            sheet.set_column(j, j, w)
        for j, h in enumerate(headers):
            sheet.write(4, j, h, colheads[accent.get(j, 0)])
        if headers:
            sheet.freeze_panes(5, lock)
            sheet.repeat_rows(0, 4)
            sheet.set_row(4, 40)

    end = FIRST + len(daily) - 1
    last = daily.index[-1]
    window = f"{HISTORY_YEARS*12} monthly or {HISTORY_YEARS*52} weekly"
    stale_col = component_end + 1
    benchmark_col = stale_col + 1
    setup(days, "02    /    Daily scores",
          "Each indicator holds its last score. Column AQ shows Bloomberg observations only and has no weight in the score.",
          ["Date", "Daily Z", "3M average Z", "Live inputs", "Updates", *items.indicator, "Stale scores held",
           f"Bloomberg ECO US Surprise Index\n{BENCHMARK}  /  PX_LAST"],
          [17, 19, 18, 14, 14] + [22]*len(items) + [16, 32], 3, {1:1, 2:2, benchmark_col:2}, 7,
          [(0,"Summary"), (1,"Data Quality"), (2,"Raw")])
    days.set_row(4, 60)
    days.autofilter(4, 0, end-1, benchmark_col)
    days.print_area(f"A1:E{end}")

    setup(quality, "03    /    Data Quality     •     Release coverage and calculations",
          f"Bloomberg through {last:%d %b %Y}. Dates cover accepted releases including warm-up history. Click an indicator to inspect its latest release.",
          ["Indicator → Raw", "Bloomberg ticker", "Frequency", "First release date", "Last release date",
           "Initial value used?", "Treatment", "Input to historical Z-score", "Z sign", "Print unit",
           "First Z date", "Latest live Z", "Accepted prints", "Missing standalone prints", "Revised scale (PX_LAST)", "Same-day prior months", "Score status"],
          [37,21,13,16,16,19,20,35,10,16,16,14,12,29,22,24,18], 1, {5:1,6:1,11:1,14:2}, 12,
          [(0,"Summary"), (1,"Daily"), (2,"Raw")])
    bottom = FIRST + len(items) - 1
    quality.autofilter(4, 0, bottom-1, 16)
    quality.set_paper(8)
    quality.fit_to_pages(1, 1)
    for pos, (key, info) in enumerate(items.iterrows()):
        i = FIRST + pos
        f = frames[key]
        base, latest = int(f.row.iat[0]), int(f.row.iat[-1])
        scored = f.loc[f.signed.notna()].iloc[0]
        treatment, description = input_description(info)
        initial = "Yes"
        if info["transform"] == "Payroll %":
            initial = "Yes · change only"
        elif f.stage.eq("P").any():
            first = f.loc[f.stage.eq("P"), "published"].min()
            initial = "Yes · preliminary" if f.stage.eq("P").all() else f"Yes · prelim. from {first:%b %Y}"
        quality.write_url(i-1,0,f"internal:Raw!A{latest}",link,info.indicator)
        put(quality,i,1,info.ticker)
        put(quality,i,2,info.frequency)
        put(quality,i,3,f.published.iloc[0],DATE,f"Raw!$C${base}")
        put(quality,i,4,f.published.iloc[-1],DATE,f"Raw!$C${latest}")
        put(quality,i,5,initial,kind="wrap")
        put(quality,i,6,treatment,kind="wrap")
        put(quality,i,7,description,kind="wrap")
        put(quality,i,8,info.sign,'+0;[Red]-0;0')
        put(quality,i,9,info.unit,kind="wrap")
        put(quality,i,10,scored.published,DATE,f"Raw!$C${int(scored.row)}")
        put(quality,i,11,held[key].iat[-1],NUM,f"Daily!${xl_col_to_name(component_start+pos)}${end}","score")
        put(quality,i,12,len(f),"#,##0",f"COUNT(Raw!$C${base}:$C${latest})")
        seq = pd.PeriodIndex(f.reference, freq="W-FRI" if info.frequency=="Weekly" else "M")
        missing = pd.period_range(seq[0],seq[-1],freq=seq.freq).difference(seq)
        gaps = ", ".join(str(p.end_time.date()) if info.frequency=="Weekly" else str(p) for p in missing)
        put(quality,i,13,gaps or "None",kind="wrap")
        put(quality,i,14,f.level_ticker.iat[0] if info["transform"]=="Payroll %" else "—",kind="warn")
        fallback = f.loc[f.prior_source.eq("Same-day Default"), "prior_reference"]
        put(quality,i,15,", ".join(fallback.dt.strftime("%Y-%m")) or "—",kind="wrap")
        active = f.loc[f.signed.notna(), "published"].iloc[-1]
        age = (last - active).days
        stale = age > MAX_AGE[info.frequency]
        put(quality,i,16,f"{'Stale' if stale else 'Live'} · {age} days",kind="warn" if stale else "plain")
        quality.set_row(i-1, max(34, 15*((len(gaps)+20)//21)))
    notes = [
        "Release dates and first values    /    ACTUAL_RELEASE with ECO_RELEASE_DT. We check a second request by release date. For joint bulletins the latest period confirms the date. Known revised prints are excluded.",
        "Employment    /    The midpoint averages the prior level and the implied new level. Only the prior level uses revised PX_LAST. ADP uses BLS private payrolls as a proxy. All employment figures use thousands of jobs.",
        "Prior values    /    A missing preliminary permit level can use the same bulletin’s verified Default figure as the denominator only. Otherwise a single delayed print uses the last available print. See Raw columns U–W for the span.",
        "Daily rule    /    Hold the latest valid score until replaced. After 92 days for monthly data or 28 days for weekly data, flag the score as stale and keep its weight. Only the latest valid period in each bulletin updates Daily.",
    ]
    for i, line in enumerate(notes, bottom+1):
        quality.merge_range(i-1,0,i-1,16,line,note if i%2 else body)
        quality.set_row(i-1,25)
    quality.print_area(f"A1:Q{bottom+len(notes)}")

    setup(prints, "04    /    Raw     •     Release calculations",
          f"Each score uses {window} valid inputs published before the current bulletin. Column G supplies the rolling history.",
          ["Indicator", "Reference period", "Actual release date", "First value", "Prior value¹",
           "Rule", "Input x", "Prior count", "Prior mean", "Sample SD", "Z before sign", "Sign", "Signed Z",
           "Stage", "Date check", "Use in daily series", "Implied jobs (000s)",
           "Employment scale | PX_LAST", "Prior level reference", "Midpoint jobs (000s)",
           "Prior source", "Prior reference period", "Span (months or weeks)"],
          [37,16,16,15,15,15,15,11,14,14,13,9,14,13,14,23,18,23,17,19,26,18,15],
          3, {6:1,10:1,12:1}, 13, [(0,"Summary"),(1,"Daily"),(2,"Data Quality")])
    prints.merge_range("D3:M3", "¹ For payrolls, E holds the revised prior level. Q–T explain the midpoint. U–W show the source and period of each comparison.", body)
    prints.autofilter(4, 0, sum(map(len,frames.values()))+FIRST-2, 22)
    # Match by indicator name so sorting Data Quality never changes score directions.
    names = f"'Data Quality'!$A${FIRST}:$A${bottom}"
    signs = f"'Data Quality'!$I${FIRST}:$I${bottom}"
    for key, info in items.iterrows():
        f = frames[key]
        base, latest = int(f.row.iat[0]), int(f.row.iat[-1])
        rule = info["transform"]
        units = RATE if rule == "Payroll %" else NUM
        for r in f.itertuples():
            n = int(r.row)
            prints.set_row(n-1, 28 if len(info.indicator)>33 else 19)
            put(prints,n,0,info.indicator,kind="wrap")
            put(prints,n,1,r.reference,DATE,kind="source")
            put(prints,n,2,r.published,DATE,kind="source")
            put(prints,n,3,r.value,"#,##0.000",None, "source")
            put(prints,n,5,rule)
            if r.prior_source:
                put(prints,n,20,r.prior_source,kind="warn" if r.prior_source != "Prior print" else "plain")
                put(prints,n,21,r.prior_reference,DATE)
                put(prints,n,22,r.span,"0")
            if rule == "Payroll %":
                put(prints,n,4,r.prior,"#,##0",None,"source")
                put(prints,n,16,r.prior+r.value,"#,##0",f"E{n}+D{n}")
                put(prints,n,17,r.level_ticker,kind="source")
                put(prints,n,18,r.level_reference,DATE,kind="source")
                put(prints,n,19,r.midpoint,"#,##0.0",f"AVERAGE(E{n},Q{n})")
                put(prints,n,6,r.x,RATE,f"100*D{n}/T{n}")
            else:
                if r.prior_source == "Same-day Default":
                    put(prints,n,4,r.prior,"#,##0.000",kind="warn")
                else:
                    put(prints,n,4,r.prior,"#,##0.000",f"D{n-1}")
                expression = {"Growth":f"100*(D{n}/E{n}-1)", "Difference":f"D{n}-E{n}"}.get(rule, f"D{n}")
                put(prints,n,6,r.x,NUM,expression)
            if r.n:
                rg = f"G{base+int(r.lo)}:G{base+int(r.hi)}"
                put(prints,n,7,r.n,"0",f"COUNT({rg})")
                put(prints,n,8,r.mean,units,f"AVERAGE({rg})")
                put(prints,n,9,r.sd,units,f"STDEV({rg})")
            else:
                put(prints,n,7,0,"0")
            put(prints,n,10,r.z,NUM,f"(G{n}-I{n})/J{n}")
            put(prints,n,11,info.sign,"0",f"INDEX({signs},MATCH(A{n},{names},0))")
            put(prints,n,12,r.signed,NUM,f"K{n}*L{n}","score")
            put(prints,n,13,r.stage)
            put(prints,n,14,r.status)
            state = "Update"
            if pd.isna(r.x):
                state = "No usable prior"
            elif pd.isna(r.signed):
                state = "Warm-up" if r.n < HISTORY_YEARS*(52 if info.frequency=="Weekly" else 12) else "Zero SD"
            elif n < latest and f.published.iat[r.Index+1] == r.published:
                state = "Earlier in bulletin"
            put(prints,n,15,state)
    matrix, refs = held.to_numpy(), links.to_numpy()
    for h, point in enumerate(daily.itertuples()):
        n = FIRST + h
        put(days,n,0,point.Index,DATE)
        span = f"{xl_col_to_name(component_start)}{n}:{xl_col_to_name(component_end)}{n}"
        put(days,n,1,point.avg,NUM,f"AVERAGE({span})","score")
        put(days,n,2,point.three,NUM,f"AVERAGE(B{FIRST+point.first}:B{n})","ma")
        put(days,n,3,point.live,"0",f"COUNT({span})")
        put(days,n,4,point.updates,"0")
        put(days,n,stale_col,point.stale,"0",kind="warn" if point.stale else "plain")
        put(days,n,benchmark_col,benchmark.iat[h],NUM,kind="source")
        for j, target in enumerate(refs[h]):
            if np.isfinite(target):
                put(days,n,component_start+j,matrix[h,j],NUM,f"Raw!M{int(target)}")

    # Summary contains just the two native Excel charts.
    summary.hide_gridlines(2)
    summary.set_tab_color(TEAL)
    summary.set_zoom(85)
    summary.set_landscape()
    summary.set_paper(9)
    summary.set_margins(.25, .25, .25, .25)
    summary.set_column("A:L", 14)
    summary.set_default_row(18)
    summary.fit_to_pages(1, 1)
    summary.center_horizontally()
    summary.print_area("A1:L36")

    def plot(first, anchor, overlay=False):
        chart = book.add_chart({"type":"line"})
        dates = daily.index[first:]
        categories = ["Daily", FIRST+first-1, 0, end-1, 0]
        serials = (dates - pd.Timestamp("1899-12-30")).days.tolist()

        def line(label, col, data, color, width):
            chart.add_series({
                "name":label, "categories":categories, "categories_data":serials,
                "values":["Daily", FIRST+first-1, col, end-1, col],
                "values_data":[None if pd.isna(v) else float(v) for v in data.iloc[first:]],
                "line":{"color":color, "width":width},
            })

        if overlay:
            # Share a zero line. The two unscaled series have comparable typical ranges.
            line(f"Bloomberg ECO US Surprise Index  /  {BENCHMARK}", benchmark_col,
                 benchmark, GOLD, 1.15)
            line("Three-month average Z", 2, daily.three, TEAL, 1.8)
            chart.show_blanks_as("span")
            chart.set_legend({"position":"bottom", "font":{"name":"Calibri", "size":11}})
            heading = "US activity and Bloomberg economic surprises"
        else:
            line("Daily average Z", 1, daily.avg, TEAL, 1.8)
            chart.set_legend({"none":True})
            heading = "US economic activity   /   Daily average Z"
        chart.set_title({"name":heading, "name_font":{"name":"Calibri","size":14,"color":NAVY}})
        chart.set_x_axis({"date_axis":True, "num_format":"yyyy",
                          "major_unit":2, "major_unit_type":"years",
                          "label_position":"low", "num_font":{"size":10}, "line":{"color":"#91A9B6"}})
        chart.set_y_axis({"num_format":"0.0", "major_gridlines":{"visible":True,
                          "line":{"color":"#DBE6EA"}}, "num_font":{"size":10,"color":NAVY},
                          "label_position":"low"})
        chart.set_chartarea({"border":{"none":True}})
        chart.set_plotarea({"layout":{"x":0.07, "y":0.13, "width":0.86, "height":0.66 if overlay else 0.74}})
        chart.set_size({"width":1160, "height":476 if overlay else 350})
        chart.show_hidden_data()
        summary.insert_chart(anchor,chart,{"x_offset":10, "y_offset":5})

    plot(start, "A1")
    plot(three_start, "A16", overlay=True)
    book.close()


def main():
    raw = calculate()
    with TemporaryDirectory(dir=ROOT) as stage:
        path = Path(stage) / OUTPUT.name
        write_excel(path, raw)
        path.replace(OUTPUT)
    print("Raw", raw[2].iloc[[-1]].to_string(), sep="\n")
    print(f"Raw score workbook saved to {OUTPUT}")


if __name__ == "__main__":
    main()
