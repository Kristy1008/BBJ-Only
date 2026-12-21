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
OUTPUT = ROOT / "US Activity.xlsx"  # Direct keeps its original filename.
ADJUSTED_OUTPUT = ROOT / "US Activity - COVID Adjusted.xlsx"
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
    for field in ("published", "reference"):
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


def write_excel(path, items, frames, daily, held, links, *, adjusted=False):
    version = "COVID-adjusted" if adjusted else "Direct"
    fit_column = "Q" if adjusted else "G"
    policy = ("Skip Mar 2020 through Dec 2021 reference periods in prior windows only. Reach further back to fill each window."
              if adjusted else "Include all valid reference periods in prior windows, including March 2020 through December 2021.")
    chart_data = daily[["avg", "three"]].clip(-CHART_LIMIT, CHART_LIMIT)
    chart_col = 5 + len(items)
    book = xlsxwriter.Workbook(str(path), {"tmpdir": str(path.parent), "strings_to_urls": False})
    summary, days, inputs, prints = [book.add_worksheet(n) for n in ("Summary", "Daily", "Inputs", "Prints")]
    book.set_properties({"title": "US activity | Rolling Z-scores", "author": "Economic Research"})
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
            sheet.write_url(2, j, f"internal:{tab}!A1", link, tab + " →")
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
    setup(prints, "04    /    First releases and rolling Z-scores",
          f"{version}   /   Each score uses {window} earlier valid inputs from column {fit_column}. {policy}",
          ["Indicator", "Reference period", "Actual release date", "First value", "Prior value¹",
           "Rule", "Input x", "Prior count", "Prior mean", "Sample SD", "Raw Z", "Sign", "Signed Z",
           "Stage", "Date check", "Use in daily series"] + (["Fit input for later releases"] if adjusted else []),
          [37, 16, 16, 15, 14, 15, 14, 11, 13, 13, 13, 9, 14, 13, 14, 23] + ([18] if adjusted else []),
          3, {6:1, 10:1, 12:1, 16:2}, 13, [(0,"Summary"),(1,"Daily"),(2,"Inputs")])
    prints.merge_range("D3:M3", "¹ Prior first print only for growth or difference. A missing adjacent period leaves the change blank.", body)
    setup(inputs, "03    /    Inputs and data quality",
          "US ECSU review basket. Each name links to its latest print. Counts and gaps cover the daily sample. The first print and first score dates include earlier history.",
          ["Indicator → Prints","Bloomberg ticker","Frequency","Print unit","Rule","Sign","Earliest first print",
           "First score","Latest release","Prints","Latest Z","Missing reference periods"],
          [39, 21, 12, 17, 15, 10, 16, 16, 16, 10, 13, 31], 2, {4:1,10:1,11:2}, 12,
          [(0,"Summary"), (1,"Daily"),(2,"Prints")])
    setup(days, f"02    /    Daily US activity     •     {version}",
          "One vote per live series. A new score replaces the previous reading. The orange column averages daily scores over three calendar months, including quiet days.",
          ["Date","Average Z","3M average Z","Live series","Series updated", *items.indicator, "Chart only | Daily Z", "Chart only | 3M Z"],
          [16, 15, 16, 12, 12] + [21]*len(items) + [16,16], 5, {1:1, 2:2, chart_col:1, chart_col+1:2}, 10,
          [(0,"Summary"), (1,"Inputs"),(2,"Prints")])
    days.set_row(4, 58)
    days.autofilter(4, 0, end-1, chart_col + 1)
    days.print_area(f"A1:E{end}")
    prints.autofilter(4, 0, sum(map(len,frames.values()))+FIRST-2, 16 if adjusted else 15)
    inputs.autofilter(4, 0, FIRST+len(items)-2, 11)
    inputs.set_portrait()
    inputs.set_paper(8)
    inputs.fit_to_pages(1, 1)
    for pos, (key, info) in enumerate(items.iterrows()):
        i = FIRST + pos
        f = frames[key]
        base = int(f.row.iat[0])
        rule = info["transform"]
        latest = int(f.row.iat[-1])
        score_row = int(f.loc[f.signed.notna(),"row"].iloc[0])
        inputs.set_row(i-1, 32)
        inputs.write_url(i-1, 0, f"internal:Prints!A{latest}", link, info.indicator)
        for j, value in enumerate([info.ticker,info.frequency,info.unit,rule,info.sign], 1):
            put(inputs,i,j,value,kind="wrap")
        put(inputs,i,6,f.published.iloc[0],DATE,f"Prints!C{base}")
        put(inputs,i,7,f.loc[f.signed.notna(),"published"].iloc[0],DATE,f"Prints!C{score_row}")
        put(inputs,i,8,f.published.iloc[-1],DATE,f"Prints!C{latest}")
        sample = f.loc[f.published.ge(daily.index[0])]
        put(inputs,i,9,len(sample),"#,##0",f'COUNTIF(Prints!C{base}:C{latest},">="&Daily!$A$6)')
        put(inputs,i,10,held[key].iloc[-1],NUM,f"Daily!{xl_col_to_name(5+pos)}{end}","score")
        seq = pd.PeriodIndex(sample.reference, freq="W-FRI" if info.frequency=="Weekly" else "M")
        if len(seq):
            missing = pd.period_range(seq[0],seq[-1],freq=seq.freq).difference(seq)
            text = ", ".join(str(p) for p in missing)
            put(inputs,i,11,text or "—",kind="wrap")
        else:
            put(inputs,i,11,"No releases",kind="warn")
        for r in f.itertuples():
            n = int(r.row)
            prints.set_row(n-1, 28 if len(info.indicator)>33 else 19)
            put(prints,n,0,info.indicator,kind="wrap")
            put(prints,n,1,r.reference,DATE,kind="source")
            put(prints,n,2,r.published,DATE,kind="source")
            put(prints,n,3,r.value,"#,##0.000",kind="source")
            put(prints,n,4,r.prior,"#,##0.000",f"D{n-1}")
            put(prints,n,5,rule)
            expression = {"Growth":f"100*(D{n}/E{n}-1)", "Difference":f"D{n}-E{n}"}.get(rule, f"D{n}")
            put(prints,n,6,r.x,NUM,expression)
            if r.n:
                rg = f"{fit_column}{base+int(r.lo)}:{fit_column}{base+int(r.hi)}"
                put(prints,n,7,r.n,"0",f"COUNT({rg})")
                put(prints,n,8,r.mean,NUM,f"AVERAGE({rg})")
                put(prints,n,9,r.sd,NUM,f"STDEV({rg})")
            else:
                put(prints,n,7,0,"0")
            put(prints,n,10,r.z,NUM,f"(G{n}-I{n})/J{n}")
            put(prints,n,11,info.sign,"0",f"Inputs!F{i}")
            put(prints,n,12,r.signed,NUM,f"K{n}*L{n}","score")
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
                    put(prints,n,16,r.x,NUM,f"G{n}")
                else:
                    put(prints,n,16,"Excluded",kind="warn")

    notes = [
        "Reported     /     Use the first published growth rate or net change directly. Payrolls, ADP and manufacturing jobs are changes in thousands. No second difference or revised employment denominator enters the calculation.",
        "Diffusion     /     These surveys already describe changes in business activity. Standardize the published balance or PMI level. Other confidence and sentiment levels use point changes.",
        "Growth     /     For positive quantity levels, use 100 × (current / previous − 1). Difference uses point or unit changes. Reverse unemployment and both claims series so positive Z indicates stronger activity.",
        "Dates     /     Bloomberg ACTUAL_RELEASE with ECO_RELEASE_DT. Match again by release date. For reviewed joint reports the latest value confirms the date. Earlier reference periods enter history once. P marks a preliminary release.",
        "First prints only     /     Exclude known revised figures, including September 2013 new home sales and September 2025, November 2025 and February 2026 permits. No revised warm-up. Gaps exclude time before coverage starts.",
        "Daily rule     /     Keep one latest valid score per series. Remove readings older than 92 days (monthly) or 28 days (weekly) at the next score update. The active series share equal weight. The basket is fixed to the current review.",
    ]
    for j, line in enumerate(notes, 43):
        inputs.merge_range(j-1,0,j-1,11,line, note if j%2 else body)
        inputs.set_row(j-1, 33)
    inputs.print_area("A1:L48")
    values = held.to_numpy()
    targets = links.to_numpy()
    last_col = xl_col_to_name(4+len(items))
    for h, d in enumerate(daily.itertuples()):
        n = FIRST + h
        put(days,n,0,d.Index,DATE)
        span = f"F{n}:{last_col}{n}"
        put(days,n,1,d.avg,NUM,f"AVERAGE({span})","score")
        put(days,n,2,d.three,NUM,f"AVERAGE(B{FIRST+d.first}:B{n})","ma")
        put(days,n,3,d.live,"0",f"COUNT({span})")
        put(days,n,4,d.updates,"0")
        # Clip the two finished lines independently. The rolling average always uses raw B.
        for offset, col in enumerate(("B", "C")):
            put(days,n,chart_col+offset,chart_data.iat[h,offset],NUM,
                f"MAX(-{CHART_LIMIT},MIN({CHART_LIMIT},{col}{n}))")
        for j, target in enumerate(targets[h]):
            if np.isfinite(target):
                put(days,n,5+j,values[h,j],NUM,f"Prints!M{int(target)}")

    setup(summary, f"01    /    US activity     •     {version}     /     Three-month average Z-score",
          f"{last:%d %B %Y}     /     36 US indicators in the Bloomberg ECSU review basket. Each reading measures activity relative to its own history. No consensus forecasts enter the score.",
          [], [14]*12, 0, {}, 12, [(0,"Daily"), (2,"Inputs"),(4,"Prints")])
    summary.merge_range("F3:L3", f"Charts limit each line to ±{CHART_LIMIT}. Daily columns B and C retain the full scores.", note)
    summary.set_zoom(80)
    summary.set_portrait()
    summary.set_paper(9)
    summary.fit_to_pages(1,1)
    summary.center_horizontally()
    summary.set_row(3, 20)
    summary.set_row(4, 32)
    for j, heading, column, value, mask, color in [
        (0,"Three-month average Z","C",daily.three.iat[-1],NUM,GOLD),
        (3,"Daily average Z","B",daily.avg.iat[-1],NUM,TEAL),
        (6,"Live series","D",daily.live.iat[-1],'0" / 36"',NAVY),
        (9,"As of","A",(last-pd.Timestamp("1899-12-30")).days,DATE,NAVY)
    ]:
        summary.merge_range(3,j,3,j+2,heading,fmt(bg_color="#E8F1F3",bold=True,align="center",font_color=color))
        box = fmt(font_size=17,bold=True,bg_color="#F4F8FA",font_color=color,align="center",num_format=mask)
        summary.merge_range(4,j,4,j+2,"",box)
        summary.write_formula(4,j,f"=Daily!{column}{end}",box,float(value))

    def plot(start, anchor, title_text, recent):
        chart = book.add_chart({"type":"line"})
        for colno, field, title_name, color, width in [
            (chart_col, "avg", "Daily average Z", TEAL, 1.2),
            (chart_col+1, "three", "Three-month average Z", GOLD, 2.2)
        ]:
            if not recent and field=="avg":
                continue
            dates = daily.index[start:]
            chart.add_series({"name":title_name, "categories":["Daily", FIRST+start-1, 0, end-1, 0],
                              "values":["Daily", FIRST+start-1, colno, end-1, colno],
                              "categories_data":(dates - pd.Timestamp("1899-12-30")).days.tolist(),
                              "values_data":chart_data[field].iloc[start:].tolist(),
                              "line":{"color":color,"width":width}})
        chart.set_title({"name":title_text, "name_font":{"name":"Calibri","size":13,"color":NAVY}})
        chart.set_x_axis({"date_axis":True,"num_format":"yyyy-mm" if recent else "yyyy",
                          "major_unit":6 if recent else 2,"major_unit_type":"months" if recent else "years",
                          "label_position":"low","num_font":{"size":9},"line":{"color":"#91A9B6"}})
        chart.set_y_axis({"num_format":"0.0", "major_gridlines":{"visible":True,
                          "line":{"color":"#DBE6EA"}},"num_font":{"size":10},"label_position":"low"})
        chart.set_legend({"position":"bottom","font":{"size":10}} if recent else {"none":True})
        chart.set_chartarea({"border":{"none":True}})
        chart.set_plotarea({"layout":{"x":0.07, "y":0.14, "width":0.88, "height":0.68 if recent else 0.76}})
        chart.set_size({"width":1160, "height":385})
        chart.show_hidden_data()
        summary.insert_chart(anchor,chart,{"x_offset":10})
    earliest = daily.index.get_loc(daily.three.first_valid_index())
    start = max(earliest, daily.index.searchsorted(pd.Timestamp(CHART_START)))
    if start >= len(daily)-1:
        raise ValueError("CHART_START is too late.")
    plot(max(start, daily.index.searchsorted(last-pd.DateOffset(years=3))), "A7",
         "Recent readings    /    Daily score and trailing three months", True)
    plot(start, "A24", "Longer history    /    Three-month average Z", False)
    summary.merge_range("A41:L41",f"How to read the score    /    {version}",section)
    for j, line in enumerate([
        f"1     /     For each release, subtract the mean of the prior {window} valid inputs and divide by their sample standard deviation. The current bulletin stays out of its own history.",
        "2     /     A positive reading indicates stronger activity relative to recent history. Each live series has one vote. New results replace older values. Quiet days keep the daily score unchanged.",
        "3     /     The headline is the mean of daily scores from the day after the date three months earlier through today, including weekends. It starts after three complete months of daily coverage.",
        "Trace a number     /     Open Daily, select a date and follow a component to its signed Z in Prints. Inputs lists each rule, first-print coverage and missing periods."
    ],42):
        summary.merge_range(j-1,0,j-1,11,line,note if j%2==0 else body)
        summary.set_row(j-1,30)
    # A real release makes the unit choice and rolling statistics traceable.
    pay = frames["payroll_change"].iloc[-1]
    r = int(pay.row)
    summary.merge_range("A47:L47", "Worked example    /    Nonfarm payrolls     •     Jobs in thousands", section)
    for j, heading, field, mask in [(0,"Reference","B",DATE), (2,"Release date","C",DATE),
                                    (4,"Net jobs","D","#,##0"), (6,"Prior mean","I","0.0"),
                                    (8,"Prior SD","J","0.0000"), (10,"Payroll Z","M",NUM)]:
        summary.merge_range(47,j,47,j+1,heading,fmt(bold=True,bg_color="#E8F1F3",align="center"))
        box = fmt(font_size=12, bold=True, align="center", num_format=mask,
                  font_color=TEAL if j==10 else NAVY,bg_color="#F4F8FA")
        summary.merge_range(48,j,48,j+1,"",box)
        value = pay[{"B":"reference","C":"published","D":"value","I":"mean","J":"sd","M":"signed"}[field]]
        if mask == DATE:
            value = (value - pd.Timestamp("1899-12-30")).days
        expr = "=(E49-G49)/I49" if j == 10 else f"=Prints!{field}{r}"
        if pd.notna(value):
            summary.write_formula(48,j,expr,box,float(value))
    summary.set_row(48, 25)
    summary.merge_range("A50:C50","",link)
    summary.write_url("A50",f"internal:Prints!A{r}",link, "Trace payrolls in Prints →")
    summary.merge_range("D50:L50", "Net jobs already measure the monthly change. Subtract the historical mean once and divide by the historical SD.", body)
    summary.set_row(49,30)
    summary.merge_range("A52:L52","Coverage and interpretation",section)
    full = daily.index[daily.live.eq(len(items))]
    message = (f"All 36 series first have scores on {full[0]:%Y-%m-%d}." if len(full)
               else "No date has scores for all 36 series.")
    summary.merge_range("A53:L53", f"{message} Only matched first prints and reviewed joint bulletins enter the score. A missing observation never becomes zero.", note)
    summary.merge_range("A54:L54", f"{version}   /   {policy} All valid COVID releases receive their full scores.", body)
    summary.set_row(52,29)
    summary.set_row(53,33)
    summary.print_area("A1:L54")
    book.close()


def main():
    variants = [(OUTPUT, False), (ADJUSTED_OUTPUT, True)]
    with TemporaryDirectory(dir=ROOT) as stage:
        for target, adjusted in variants:
            result = calculate(adjusted=adjusted)
            print(target.name, result[2].iloc[[-1]].to_string(), sep="\n", flush=True)
            write_excel(Path(stage) / target.name, *result, adjusted=adjusted)
        for target, _ in variants:
            (Path(stage) / target.name).replace(target)
            print(f"Saved {target}")


if __name__ == "__main__":
    main()
