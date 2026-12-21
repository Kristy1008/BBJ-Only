"""Build one Excel workbook from the local Bloomberg first-print cache."""
from pathlib import Path
from tempfile import TemporaryDirectory

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from pull_data import ACCEPT, CACHE, ROOT, check_snapshot, universe

# Change these settings here and rerun main.py. No new pull is needed.
START = "2006-01-01"
HISTORY_YEARS = 5
CHART_START = "2006-01-01"
OUTPUT = ROOT / "Pair to Pair Comparison.xlsx"
COVID = ("2020-03-01", "2021-12-31")  # Inclusive reference dates, not release dates.
CHART_LIMIT = 3
MAX_AGE = {"Monthly": 92, "Weekly": 28}
FIRST = 6  # Excel row of first record in each detail sheet


def transform(series, rule, periods):
    """One economic change per print. A missing period invalidates a level comparison."""
    if rule in ("Reported", "Diffusion"):
        return series, series * np.nan
    prior = series.shift().where(np.r_[False, np.diff(periods.asi8) == 1])
    if rule == "Growth":
        return 100 * (series / prior.replace(0, np.nan) - 1), prior
    if rule == "Difference":
        return series - prior, prior
    raise ValueError(rule)


def release_scores(records, info, *, adjusted=False):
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
        f["midpoint"] = f.prior + f.value / 2
        if not f.midpoint.gt(0).all():
            raise ValueError(f"Invalid payroll denominator for {info.name}")
        f["x"] = 100 * f.value / f.midpoint
    else:
        f["x"], f["prior"] = transform(f.value, info["transform"], periods)
    window = HISTORY_YEARS * (52 if weekly else 12)
    # Keep every current x. Only the list of observations available to later fits changes.
    f["fit"] = f.x.notna()
    if adjusted:
        f.loc[f.reference.between(*COVID), "fit"] = False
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
            if f.at[j, "fit"]:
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
    last, rows, age_limit = {}, {}, {}
    for k, f in frames.items():
        updates = f.dropna(subset=["signed"]).drop_duplicates("published", keep="last")
        last[k] = updates.set_index("published").signed
        rows[k] = updates.set_index("published").row
        age_limit[k] = MAX_AGE[items.at[k, "frequency"]]
    events = pd.DataFrame(last).sort_index()
    addresses = pd.DataFrame(rows).reindex(events.index)
    clock = events.index.union(dates).sort_values()
    # Retire stale inputs only on a day with fresh scores. Quiet days hold exactly.
    update_clock = pd.Series(events.index, index=events.index).reindex(clock).ffill()
    held = events.reindex(clock).ffill()
    for k in frames:
        observed = update_clock.where(events[k].reindex(clock).notna()).ffill()
        stale = (update_clock - observed).dt.days > age_limit[k]
        held.loc[stale, k] = np.nan
    held = held.loc[dates]
    links = addresses.reindex(clock).ffill().loc[dates].where(held.notna())
    daily = pd.DataFrame(index=dates)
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


def calculate(*, adjusted=False):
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
        frame = release_scores(f.loc[f.id.eq(k)], info, adjusted=adjusted)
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


def write_excel(path, raw, covid):
    items, frames, daily, held, links = raw
    other_items, adjusted_frames, other, adjusted_held, adjusted_links = covid
    pd.testing.assert_frame_equal(items, other_items)
    pd.testing.assert_index_equal(daily.index, other.index)
    for key in items.index:
        fields = ["row", "reference", "published", "value", "prior", "x"]
        pd.testing.assert_frame_equal(frames[key][fields], adjusted_frames[key][fields], check_exact=True)
    # Daily sheet columns L onward hold the two blocks of component scores.
    component_start = 11
    adjusted_start = component_start + len(items)
    chart_col = adjusted_start + len(items)
    chart_data = pd.concat([daily.avg, other.avg, daily.three, other.three], axis=1).clip(
        -CHART_LIMIT, CHART_LIMIT)
    book = xlsxwriter.Workbook(str(path), {"tmpdir": str(path.parent), "strings_to_urls": False})
    summary, days, inputs, raw_sheet, covid_sheet = [
        book.add_worksheet(n) for n in ("Summary", "Daily", "Inputs", "Raw", "COVID Adjust")]
    book.set_properties({"title": "Pair to Pair Comparison | US activity", "author": "Economic Research"})
    def fmt(**kw):
        return book.add_format(dict({"font_name":"Calibri", "font_size":10, "valign":"vcenter",
                                     "font_color":NAVY}, **kw))
    title = fmt(font_size=17, bold=True, font_color="white", bg_color=NAVY, indent=1)
    note = fmt(bg_color="#EAF3F5", text_wrap=True, indent=1)
    body = fmt(text_wrap=True, indent=1)
    section = fmt(bg_color=TEAL, bold=True, font_color="white", indent=1)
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
            if sheet == summary or tab == "COVID Adjust":
                sheet.merge_range(2,j,2,j+1,"",link)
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
    setup(days, "02    /    Daily scores     •     Raw and COVID Adjust",
          "Each gap equals COVID Adjust minus Raw. B and C use one vote per active series. E and F average the corresponding daily scores over three calendar months.",
          ["Date", "Raw\nDaily Z", "COVID Adjust\nDaily Z", "Daily gap", "Raw\n3M Z", "COVID Adjust\n3M Z", "3M gap",
           "Raw\nLive", "Adjust\nLive", "Raw\nUpdates", "Adjust\nUpdates",
           *["Raw   /   " + name for name in items.indicator],
           *["Adjust   /   " + name for name in items.indicator],
           "Plot | Raw daily", "Plot | Adjust daily", "Plot | Raw 3M", "Plot | Adjust 3M"],
          [16, 14, 17, 13, 14, 17, 13, 11, 11, 11, 11] + [22]*(2*len(items)) + [17]*4, 4,
          {1:1, 2:2, 4:1, 5:2, **{j:1 for j in range(component_start, adjusted_start)},
           **{j:2 for j in range(adjusted_start, chart_col)}}, 11,
          [(0,"Summary"), (1,"Inputs"), (2,"Raw"), (4,"COVID Adjust")])
    days.set_row(4, 60)
    days.autofilter(4, 0, end-1, chart_col+3)
    days.print_area(f"A1:K{end}")
    days.merge_range("G3:K3", "Scroll right for all 36 scores in each method.", body)
    setup(inputs, "03    /    Inputs and data quality",
          "Click a name for Raw or a ticker for COVID Adjust. Both tabs use identical first prints. Payroll % uses revised prior levels for scale only. See the notes below.",
          ["Indicator → Raw","Ticker → COVID Adjust","Frequency","Print unit","Rule","Sign","Earliest first print",
           "First raw score","Latest release","Prints","Raw Z","Adjusted Z","Z gap","Missing reference periods"],
          [37, 21, 12, 16, 15, 9, 16, 16, 16, 10, 13, 13, 13, 30], 2, {4:1,10:1,11:2}, 14,
          [(0,"Summary"), (1,"Daily"),(2,"Raw"),(3,"COVID Adjust")])
    inputs.autofilter(4, 0, FIRST+len(items)-2, 13)
    inputs.set_portrait()
    inputs.set_paper(8)
    inputs.fit_to_pages(1, 1)
    for pos, (key, info) in enumerate(items.iterrows()):
        i = FIRST + pos
        f = frames[key]
        base = int(f.row.iat[0])
        latest = int(f.row.iat[-1])
        scored = f.loc[f.signed.notna()].iloc[0]
        inputs.set_row(i-1, 32)
        inputs.write_url(i-1, 0, f"internal:Raw!A{latest}", link, info.indicator)
        inputs.write_url(i-1, 1, f"internal:'COVID Adjust'!A{latest}", link, info.ticker)
        for j, value in enumerate([info.frequency,info.unit,info["transform"],info.sign], 2):
            put(inputs,i,j,value,kind="wrap")
        put(inputs,i,6,f.published.iloc[0],DATE,f"Raw!C{base}")
        put(inputs,i,7,scored.published,DATE,f"Raw!C{int(scored.row)}")
        put(inputs,i,8,f.published.iloc[-1],DATE,f"Raw!C{latest}")
        sample = f.loc[f.published.ge(daily.index[0])]
        put(inputs,i,9,len(sample),"#,##0",f'COUNTIF(Raw!C{base}:C{latest},">="&Daily!$A$6)')
        a, b = held[key].iat[-1], adjusted_held[key].iat[-1]
        put(inputs,i,10,a,NUM,f"Daily!{xl_col_to_name(component_start+pos)}{end}","score")
        put(inputs,i,11,b,NUM,f"Daily!{xl_col_to_name(adjusted_start+pos)}{end}","ma")
        put(inputs,i,12,b-a,NUM,f"L{i}-K{i}")
        seq = pd.PeriodIndex(sample.reference, freq="W-FRI" if info.frequency=="Weekly" else "M")
        if len(seq):
            missing = pd.period_range(seq[0],seq[-1],freq=seq.freq).difference(seq)
            put(inputs,i,13,", ".join(str(p) for p in missing) or "—",kind="wrap")
        else:
            put(inputs,i,13,"No releases",kind="warn")

    def write_prints(prints, history, adjusted):
        fit_column = "Q" if adjusted else "G"
        policy = ("Column Q excludes March 2020 through December 2021 by reference date. Every valid release is still scored."
                  if adjusted else "Column G includes all valid reference periods, including the pandemic.")
        setup(prints, ("05    /    COVID Adjust" if adjusted else "04    /    Raw") + "     •     Release calculations",
              f"Each score uses {window} earlier inputs. {policy}",
              ["Indicator", "Reference period", "Actual release date", "First value", "Prior value¹",
               "Rule", "Input x", "Prior count", "Prior mean", "Sample SD", "Z before sign", "Sign", "Signed Z",
               "Stage", "Date check", "Use in daily series", "Fit input for later releases",
               "Employment scale | PX_LAST", "Prior level reference", "Midpoint jobs (000s)"],
              [37,16,16,15,15,15,15,11,14,14,13,9,14,13,14,23,18,23,17,19],
              3, {6:1,10:1,12:2 if adjusted else 1,16:2}, 13, [(0,"Summary"),(1,"Daily"),(2,"Inputs")])
        prints.set_tab_color(GOLD if adjusted else TEAL)
        if not adjusted:
            prints.set_column("Q:Q", 18, None, {"hidden":True})
        prints.merge_range("D3:M3", "¹ Payroll % uses last month’s revised employment in E. R–T show the source, period and midpoint. Other changes use adjacent first prints.", body)
        prints.autofilter(4, 0, sum(map(len,history.values()))+FIRST-2, 19)
        for pos, (key, info) in enumerate(items.iterrows()):
            i = FIRST + pos
            f = history[key]
            base, latest = int(f.row.iat[0]), int(f.row.iat[-1])
            rule = info["transform"]
            units = RATE if rule == "Payroll %" else NUM
            for r in f.itertuples():
                n = int(r.row)
                prints.set_row(n-1, 28 if len(info.indicator)>33 else 19)
                put(prints,n,0,info.indicator,kind="wrap")
                put(prints,n,1,r.reference,DATE,kind="source")
                put(prints,n,2,r.published,DATE,kind="source")
                put(prints,n,3,r.value,"#,##0.000",f"Raw!D{n}" if adjusted else None, "source")
                put(prints,n,5,rule)
                if rule == "Payroll %":
                    put(prints,n,4,r.prior,"#,##0",f"Raw!E{n}" if adjusted else None,"source")
                    put(prints,n,17,r.level_ticker,kind="source")
                    put(prints,n,18,r.level_reference,DATE,kind="source")
                    put(prints,n,19,r.midpoint,"#,##0.0",f"E{n}+D{n}/2")
                    put(prints,n,6,r.x,RATE,f"100*D{n}/T{n}")
                else:
                    put(prints,n,4,r.prior,"#,##0.000",f"D{n-1}")
                    expression = {"Growth":f"100*(D{n}/E{n}-1)", "Difference":f"D{n}-E{n}"}.get(rule, f"D{n}")
                    put(prints,n,6,r.x,NUM,expression)
                if r.n:
                    rg = f"{fit_column}{base+int(r.lo)}:{fit_column}{base+int(r.hi)}"
                    put(prints,n,7,r.n,"0",f"COUNT({rg})")
                    put(prints,n,8,r.mean,units,f"AVERAGE({rg})")
                    put(prints,n,9,r.sd,units,f"STDEV({rg})")
                else:
                    put(prints,n,7,0,"0")
                put(prints,n,10,r.z,NUM,f"(G{n}-I{n})/J{n}")
                put(prints,n,11,info.sign,"0",f"Inputs!F{i}")
                put(prints,n,12,r.signed,NUM,f"K{n}*L{n}","ma" if adjusted else "score")
                put(prints,n,13,r.stage)
                put(prints,n,14,r.status)
                state = "Update"
                if pd.isna(r.x):
                    state = "No adjacent prior"
                elif pd.isna(r.signed):
                    state = "Warm-up" if r.n < HISTORY_YEARS*(52 if info.frequency=="Weekly" else 12) else "Zero SD"
                elif n < latest and f.published.iat[r.Index+1] == r.published:
                    state = "Earlier in bulletin"
                put(prints,n,15,state)
                if adjusted and pd.notna(r.x):
                    # AVERAGE, STDEV and COUNT ignore the exclusion label in a range.
                    if r.fit:
                        put(prints,n,16,r.x,units,f"G{n}")
                    else:
                        put(prints,n,16,"Excluded",kind="warn")

    write_prints(raw_sheet,frames,False)
    write_prints(covid_sheet,adjusted_frames,True)
    notes = [
        "Reported     /     Use published growth rates and consumer credit changes directly. Payroll % divides the first reported change by the prior employment level plus half the change, then multiplies by 100.",
        "Payroll scale     /     Revised BLS PX_LAST in thousands. Nonfarm uses NFP T, manufacturing uses USMMMANU and ADP uses NFP P as a private payroll proxy. The scale can reflect later revisions.",
        "Diffusion     /     These surveys already describe changes in business activity. Standardize the published balance or PMI level. Other confidence and sentiment levels use point changes.",
        "Growth     /     For positive quantity levels, use 100 × (current / previous − 1). Difference uses point or unit changes. Reverse unemployment and both claims series so positive Z indicates stronger activity.",
        "Dates     /     Bloomberg ACTUAL_RELEASE with ECO_RELEASE_DT. Match again by release date. For reviewed joint reports the latest value confirms the date. Earlier reference periods enter history once. P marks a preliminary release.",
        "Release values     /     Exclude known revised changes and housing prints, including September 2013 new home sales and September 2025, November 2025 and February 2026 permits. Only employment denominators use revised data. Gaps start with the first recorded period.",
        "Daily rule     /     Keep one latest valid score per series. Remove readings older than 92 days (monthly) or 28 days (weekly) at the next score update. The active series share equal weight. The basket is fixed to the current review.",
    ]
    for j, line in enumerate(notes, 43):
        inputs.merge_range(j-1,0,j-1,13,line, note if j%2 else body)
        inputs.set_row(j-1, 33)
    inputs.print_area("A1:N49")
    variants = [(held.to_numpy(), links.to_numpy(), "Raw", component_start, "score"),
                (adjusted_held.to_numpy(), adjusted_links.to_numpy(), "COVID Adjust", adjusted_start, "ma")]
    # Both calculations share one date axis. Keep exact scores separate from plotted values.
    for h, (a, b) in enumerate(zip(daily.itertuples(), other.itertuples())):
        n = FIRST + h
        put(days,n,0,a.Index,DATE)
        for offset, (matrix, refs, tab, start, tint) in enumerate(variants):
            point = a if offset == 0 else b
            span = f"{xl_col_to_name(start)}{n}:{xl_col_to_name(start+len(items)-1)}{n}"
            put(days,n,1+offset,point.avg,NUM,f"AVERAGE({span})",tint)
            letter = "BC"[offset]
            put(days,n,4+offset,point.three,NUM,f"AVERAGE({letter}{FIRST+point.first}:{letter}{n})",tint)
            put(days,n,7+offset,point.live,"0",f"COUNT({span})")
            put(days,n,9+offset,point.updates,"0")
            for j, target in enumerate(refs[h]):
                if np.isfinite(target):
                    put(days,n,start+j,matrix[h,j],NUM,f"'{tab}'!M{int(target)}")
        put(days,n,3,b.avg-a.avg,NUM,f"C{n}-B{n}")
        put(days,n,6,b.three-a.three,NUM,f"F{n}-E{n}")
        for offset, col in enumerate("BCEF"):
            put(days,n,chart_col+offset,chart_data.iat[h,offset],NUM,
                f"MAX(-{CHART_LIMIT},MIN({CHART_LIMIT},{col}{n}))")

    setup(summary, "01    /    Pair to Pair Comparison     •     US activity",
          f"{last:%d %B %Y}     /     Same 36 US indicators and actual release dates. Only the historical samples used for the rolling mean and standard deviation differ.",
          [], [14]*12, 0, {}, 12, [(0,"Daily"),(2,"Inputs"),(4,"Raw"),(6,"COVID Adjust")])
    summary.merge_range("I3:L3", "Gap = COVID Adjust minus Raw", note)
    summary.set_zoom(80)
    summary.set_portrait()
    summary.set_paper(9)
    summary.fit_to_pages(1,1)
    summary.center_horizontally()

    def tile(row, left, width, value, st, expr=None):
        summary.merge_range(row-1,left,row-1,left+width-1,"",st)
        if expr is None:
            summary.write(row-1,left,value,st)
        else:
            summary.write_formula(row-1,left,"="+expr,st,float(value))

    for j, name in enumerate(["Measure", "Raw", "COVID Adjust", "Gap"]):
        tile(4,3*j,3,name,colheads[j if j<3 else 0])
    for n, name, cols, a, b in [(5,"3M average Z","EFG",daily.three.iat[-1],other.three.iat[-1]),
                                (6,"Daily average Z","BCD",daily.avg.iat[-1],other.avg.iat[-1])]:
        tile(n,0,3,name,note)
        summary.set_row(n-1, 26)
        for j, (v, c, color) in enumerate(zip([a,b,b-a], cols, [TEAL,GOLD,NAVY]),1):
            box = fmt(font_size=15, bold=True, align="center", bg_color="#F1F6F7",
                      font_color=color, num_format='0.0000;-0.0000;0.0000')
            tile(n,j*3,3,v,box,f"Daily!{c}{end}")
    summary.merge_range("A7:L7", f"Charts limit each line to ±{CHART_LIMIT}. Daily retains the uncapped scores and averages. A release replaces the earlier reading and each active indicator has one vote.",note)
    summary.set_row(6,24)

    def plot(start, anchor, title_text, recent):
        chart = book.add_chart({"type":"line"})
        dates = daily.index[start:]
        for j, name, color in [(0,"Raw",TEAL),(1,"COVID Adjust",GOLD)]:
            offset = j if recent else j+2
            colno = chart_col+offset
            chart.add_series({"name":name, "categories":["Daily", FIRST+start-1, 0, end-1, 0],
                              "values":["Daily", FIRST+start-1, colno, end-1, colno],
                              "categories_data":(dates - pd.Timestamp("1899-12-30")).days.tolist(),
                              "values_data":chart_data.iloc[start:,offset].tolist(),
                              "line":{"color":color,"width":1.8, "dash_type":"dash" if j else "solid"}})
        chart.set_title({"name":title_text, "name_font":{"name":"Calibri","size":13,"color":NAVY}})
        chart.set_x_axis({"date_axis":True,"num_format":"yyyy-mm" if recent else "yyyy",
                          "major_unit":6 if recent else 2,"major_unit_type":"months" if recent else "years",
                          "label_position":"low","num_font":{"size":9},"line":{"color":"#91A9B6"}})
        chart.set_y_axis({"num_format":"0.0", "major_gridlines":{"visible":True,
                          "line":{"color":"#DBE6EA"}},"num_font":{"size":10},"label_position":"low"})
        chart.set_legend({"position":"bottom","font":{"size":10}})
        chart.set_chartarea({"border":{"none":True}})
        chart.set_plotarea({"layout":{"x":0.07, "y":0.14, "width":0.88, "height":0.68}})
        chart.set_size({"width":1160, "height":385})
        chart.show_hidden_data()
        summary.insert_chart(anchor,chart,{"x_offset":10})
    earliest = daily.index.get_loc(daily.three.first_valid_index())
    start = max(earliest, daily.index.searchsorted(pd.Timestamp(CHART_START)))
    if start >= len(daily)-1:
        raise ValueError("CHART_START is too late.")
    plot(max(start, daily.index.searchsorted(last-pd.DateOffset(years=3))), "A8",
         "Daily average Z    /    Recent readings", True)
    plot(start, "A25", "Three-month average Z    /    Full chart window", False)
    summary.merge_range("A42:L42","Nonfarm payrolls    /    First reported change scaled by employment",section)
    for j, heading in enumerate(["Method","Release date","Growth","Prior mean","Prior SD","Payroll Z"]):
        tile(43,j*2,2,heading,colheads[0])
    for n, (tab, frame) in enumerate([("Raw",frames["payroll_change"]),
                                      ("COVID Adjust",adjusted_frames["payroll_change"])],44):
        pay = frame.iloc[-1]
        r = int(pay.row)
        tile(n,0,2,tab,link)
        summary.write_url(n-1,0,f"internal:'{tab}'!A{r}",link,tab+" →")
        summary.set_row(n-1,25)
        for j, (field, value, mask) in enumerate([
                ("C",(pay.published-pd.Timestamp("1899-12-30")).days,DATE),
                ("G",pay.x,RATE), ("I",pay["mean"],RATE), ("J",pay.sd,RATE), ("M",pay.signed,NUM)],1):
            expr = f"'{tab}'!{field}{r}" if j<5 else f"=(E{n}-G{n})/I{n}"
            if pd.notna(value):
                tile(n,2*j,2,value,style(n,mask,"score" if n==44 else "ma"),expr)
    summary.merge_range("A46:L46", "Employment in thousands    /    The prior BLS payroll level is revised. The midpoint equals that level plus half the first reported change.", note)
    summary.set_row(45,24)
    pay = frames["payroll_change"].iloc[-1]
    for j, (label_text, field, value, mask) in enumerate([
            ("Prior level", "E", pay.prior, "#,##0"), ("First change", "D", pay.value, "#,##0"),
            ("Midpoint", "T", pay.midpoint, "#,##0.0")]):
        tile(47,j*4,2,label_text,body)
        expr = f"Raw!{field}{int(pay.row)}" if field != "T" else "C47+G47/2"
        tile(47,j*4+2,2,value,style(47,mask,"source"),expr)
    summary.merge_range("A49:L49","How to trace the difference",section)
    for n, line in enumerate([
        f"Raw uses the prior {window} valid inputs. COVID Adjust skips March 2020 through December 2021 by reference period and reaches back to fill the same number of observations.",
        "Both methods score releases during the pandemic. Compare columns I and J on the same row of each calculation tab. Column Q on COVID Adjust shows which inputs enter later estimates.",
        "Daily compares the latest signed Z-scores. The three-month average includes weekends and all other quiet days. Inputs shows coverage, transformations and the latest gap for each indicator."
    ],50):
        summary.merge_range(n-1,0,n-1,11,line,note if n%2==0 else body)
        summary.set_row(n-1,30)
    summary.print_area("A1:L52")
    book.close()


def main():
    raw = calculate()
    covid = calculate(adjusted=True)
    with TemporaryDirectory(dir=ROOT) as stage:
        path = Path(stage) / OUTPUT.name
        write_excel(path, raw, covid)
        path.replace(OUTPUT)
    for name, result in [("Raw", raw), ("COVID Adjust", covid)]:
        print(name, result[2].iloc[[-1]].to_string(), sep="\n")
    print(f"Saved {OUTPUT}")


if __name__ == "__main__":
    main()
