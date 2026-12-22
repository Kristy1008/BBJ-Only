"""Release-driven index arithmetic shared by the Raw and LEI comparison reports."""
from collections import defaultdict

from xlsxwriter.utility import xl_col_to_name as col
import numpy as np
import pandas as pd

BASE = 100.0
CAP = 3.0
WEEKLY_FACTOR = 0.25
FIRST = 6  # First row in Raw, LEI and Weights
GROUPS = {
    "Housing and real estate": "PERMIT HOUST HSN1F ETSLTOTL USPHTMOM USHBMIDX".split(),
    "Industrial sector": "ip_mom TCU MTIBCHNG durable_mom orders_mom construction_mom".split(),
    "Labor market": "ICSA CCSA payroll_change USMMMNCH UNRATE ADP".split(),
    "Personal and household": "CICRTOT PersIncome NominalPCE".split(),
    "Retail and wholesale": "retail_mom RetailNoAuto RetailEx MWINCHNG TOTALSA".split(),
    "Survey and Business Cycle Indicators": ("GACDFSA066MSFRBPHI EMPIRE Michigan ism_services_pmi "
                                  "ism_manufacturing_pmi CHICAGO BACTSAMFRBDAL RCHSINDX CONF LEImom").split(),
}
GROUP_OF = {k: name for name, keys in GROUPS.items() for k in keys}
SHORT = ["Housing", "Industrial", "Labor", "Households", "Retail", "Survey and Business Cycle Indicators"]


def compound(daily_returns, group_weights, daily_total):
    """Sum contributions before calling this function. Compound each group separately."""
    if not daily_returns.columns.equals(group_weights.index):
        raise ValueError("Group weights must match the daily return columns.")
    if (not np.isfinite(group_weights.to_numpy()).all()
            or not np.isclose(group_weights.sum(), 1, rtol=0, atol=1e-9) or not group_weights.ge(0).all()
            or not np.isfinite(daily_returns.to_numpy()).all()):
        raise ValueError("Check return inputs and group weights.")
    if daily_returns.le(-1).any().any():
        raise ValueError("A group return is at or below -100%. Check the release and scale.")
    levels = BASE * (1 + daily_returns).cumprod()
    # Weight returns each day so prior group performance cannot change tomorrow's weights.
    np.testing.assert_allclose(daily_returns.dot(group_weights), daily_total, atol=1e-13)
    overall = BASE * (1 + daily_total).cumprod()
    return levels, overall


def release_log(frames, items, dates, comparison):
    if set(GROUP_OF) != set(items.index) or sum(map(len, GROUPS.values())) != len(items):
        raise ValueError("Each ECSU indicator must belong to exactly one group.")
    fields = ["published", "reference", "value", "signed", "signed_raw", "row"]
    if comparison:
        fields.extend(["directional", "lei_x", "bounded"])
    parts = []
    for k, f in frames.items():
        # Keep all eligible periods, including earlier prints in a joint bulletin.
        eligible = f.signed.notna() & f.published.between(dates[0], dates[-1])
        block = f.loc[eligible, fields].copy()
        block["ticker"] = items.at[k, "ticker"]
        block["key"] = k
        block["indicator"] = items.at[k, "indicator"]
        block["group"] = GROUP_OF[k]
        parts.append(block)
    events = pd.concat(parts, ignore_index=True).sort_values(
        ["published", "ticker", "reference", "key"], ignore_index=True)
    return events


def build(items, frames, dates, st=None):
    """Chain contributions only on the day of publication. Never carry a score forward."""
    if not dates.equals(pd.date_range(dates[0], dates[-1])):
        raise ValueError("A complete daily calendar is required.")
    events = release_log(frames, items, dates, st is not None)
    if events.duplicated(["key","reference"]).any():
        raise ValueError("Duplicate indicator reference period.")
    model = {"events": events, "dates": dates}
    methods = ["z"] if st is None else ["z", "lei"]
    for method in methods:
        # Group shares and within-group shares factor the fixed basket weights.
        basis = pd.Series(1., index=items.index) if method == "z" else st.inv
        groups = pd.Series(GROUP_OF).reindex(basis.index)
        totals = basis.groupby(groups).sum().reindex(list(GROUPS))
        weights = totals / totals.sum()
        within = basis / groups.map(totals)
        factor = events.key.map(items.frequency).map({"Monthly":1.0, "Weekly":WEEKLY_FACTOR})
        if method == "z":
            # Add index points, independent of the previous index level.
            signal = events.signed * factor
            np.testing.assert_allclose(events.signed, events.signed_raw.clip(-CAP, CAP))
        else:
            # LEI inputs have already been bounded in transformed units, before weighting.
            signal = events.directional * factor / 100
        rates = signal * events.key.map(within)
        overall_rates = signal * events.key.map(basis / basis.sum())
        if not np.isfinite(rates).all():
            raise ValueError("Missing or non-finite release contribution.")
        moves = rates.groupby([events.published, events.group]).sum().unstack()
        moves = moves.reindex(index=dates, columns=weights.index).fillna(0.)
        daily_total = overall_rates.groupby(events.published).sum().reindex(dates, fill_value=0.)
        if method == "z":
            levels = BASE + moves.cumsum()
            overall = BASE + daily_total.cumsum()
            np.testing.assert_allclose(levels.dot(weights), overall, rtol=0, atol=1e-10)
        else:
            levels, overall = compound(moves, weights, daily_total)
        levels.insert(0, "Overall", overall)
        if not np.isfinite(levels).all().all():
            raise ValueError("Nonfinite index level.")
        changes = {}
        for label, offset in OFFSETS.items():
            prior = levels.reindex(dates - offset)
            prior.index = dates
            changes[label] = levels - prior if method == "z" and label in POINT_WINDOWS else levels / prior - 1
        prior = changes["3M"].reindex(dates - OFFSETS["3M"])
        prior.index = dates
        changes["Momentum"] = changes["3M"] - prior
        implied = levels.diff() if method == "z" else levels.pct_change()
        np.testing.assert_allclose(implied.iloc[1:,1:], moves.iloc[1:], atol=1e-12)
        np.testing.assert_allclose(implied.Overall.iloc[1:], daily_total.iloc[1:], atol=1e-12)
        quiet = moves.eq(0).all(axis=1)
        np.testing.assert_allclose(levels.diff().fillna(0).loc[quiet], 0, atol=1e-12)
        model[method] = dict(levels=levels, moves=moves, changes=changes, rates=rates,
                             weights=weights, within=within, factor=factor,
                             overall_rates=overall_rates, daily_total=daily_total)
    return model


POINT_WINDOWS = {"1W", "1M", "3M"}
OFFSETS = {"3M": pd.DateOffset(months=3), "1M": pd.DateOffset(months=1),
           "1W": pd.Timedelta(days=7), "1D": pd.Timedelta(days=1)}
# Review sheets have six pinned columns, 36 indicators, six levels and six moves.
INDICATORS = [key for members in GROUPS.values() for key in members]
MATRIX = 6
GROUP_LEVEL = MATRIX + len(INDICATORS)
GROUP_MOVE = GROUP_LEVEL + len(GROUPS)
LEVEL_COLS = [5, *range(GROUP_LEVEL, GROUP_MOVE)]
COLS = {label: GROUP_MOVE + len(GROUPS) + i*len(LEVEL_COLS)
        for i, label in enumerate([*OFFSETS, "Momentum"])}
QUOTE = COLS["Momentum"] + len(LEVEL_COLS)
TABS = {"z":"Z Calculation", "lei":"LEI Calculation"}
CHANGE_TAB = "Three Months Change"
NAMES = {"z":"Z index", "lei":"LEI-style index"}


def publish(path, output):
    """Leave locked Excel files open and preserve the finished workbook."""
    try:
        return path.replace(output)
    except PermissionError:
        alternate = output.with_name(output.stem + " - Updated.xlsx")
        if alternate.exists():
            alternate = output.with_name(output.stem + pd.Timestamp.now().strftime(" - %Y%m%d %H%M%S.xlsx"))
        print(f"Cannot replace {output.name}. Saving separately.")
        return path.rename(alternate)


def report_latest(model):
    for key in TABS:
        if key in model:
            result = model[key]
            print(NAMES[key], len(model["events"]), "releases")
            print(result["levels"].tail(1).to_string())
            print("3M change", result["changes"]["3M"].Overall.iat[-1])


def write_release_log(book, model, items):
    """Immutable inputs and contributions. Sorting this sheet cannot change a calculation."""
    events = model["events"]
    table = book.get_worksheet_by_name("Release Log")
    table.hide_gridlines(2)
    table.set_zoom(85)
    table.freeze_panes(1, 2)
    table.set_tab_color("#007C78")
    table.set_row(0, 44)
    table.repeat_rows(0)
    table.set_landscape()
    table.fit_to_pages(1, 0)
    header = book.add_format({"bg_color":"#173650","font_color":"white","bold":True,
                              "align":"left","valign":"vcenter","text_wrap":True})
    date = book.add_format({"num_format":"yyyy-mm-dd"})
    number = book.add_format({"num_format":"0.000000"})
    factor = book.add_format({"num_format":"0.00"})
    pct = book.add_format({"num_format":"0.000000%"})
    level = book.add_format({"bold":True, "num_format":"0.0000","font_color":"#006D68"})
    columns = [("Release date",17,date), ("Ticker",22,None), ("Data item",43,None),
               ("ECSU group",42,None), ("Reference date",18,date), ("Reported value",18,number),
               ("Original signed Z",18,number), ("Capped signed Z",18,number),
               ("Frequency factor",15,factor), ("Z overall points",18,number),
               ("Overall Z index after release",21,level)]
    z = model["z"]
    z_after = BASE + z["overall_rates"].cumsum()
    if "lei" in model:
        lei = model["lei"]
        columns += [("Original LEI input",18,number), ("Capped LEI input",18,number),
                    ("Capped signed LEI input",19,number), ("LEI full weight",18,pct),
                    ("LEI overall return",19,pct), ("Overall LEI index after release",21,level)]
        prior = lei["levels"].Overall.shift(fill_value=BASE)
        # A single compounding step per day, including partial sums within a day.
        running = lei["overall_rates"].groupby(events.published).cumsum()
        lei_after = events.published.map(prior) * (1 + running)
        full_weight = events.key.map(lei["within"]) * events.group.map(lei["weights"])
    for idx, (_, width, _) in enumerate(columns):
        table.set_column(idx,idx,width)
    for e in events.itertuples():
        i = e.Index
        row = [e.published, items.at[e.key,"ticker"], e.indicator, e.group, e.reference, e.value,
               e.signed_raw, e.signed, z["factor"].iat[i], z["overall_rates"].iat[i], z_after.iat[i]]
        if "lei" in model:
            row.extend([e.lei_x, e.bounded, e.directional, full_weight.iat[i],
                        lei["overall_rates"].iat[i], lei_after.iat[i]])
        for j, val in enumerate(row):
            table.write(i+1, j, val, columns[j][2])
    table.add_table(0,0,len(events),len(columns)-1, {
        "name":"ReleaseLog", "style":"Table Style Medium 2",
        "columns":[{"header":name, "header_format":header} for name,_,_ in columns]})
    hint = ("Running level in the original order (release date, ticker, reference date). "
            "No intraday timestamps are assumed. The last row of each day matches the daily close. "
            "Sorting does not recalculate these values.")
    table.write_comment("K1", hint)
    if "lei" in model:
        table.write_comment("Q1", hint+" Daily returns are added before compounding.")
    last = ~events.published.duplicated(keep="last")
    for method in TABS:
        if method in model:
            path = z_after if method=="z" else lei_after
            closes = events.loc[last, "published"].map(model[method]["levels"].Overall)
            np.testing.assert_allclose(path[last], closes, atol=1e-10, rtol=0)


def write_report(book, model, items, benchmark):
    """Render the actual release ledger, group chains and charts in both workbooks."""
    events, dates = model["events"], model["dates"]
    comparison = "lei" in model
    methods = list(TABS) if comparison else ["z"]
    write_release_log(book, model, items)
    navy, teal, gold = "#173650", "#007C78", "#BF571F"

    def fmt(**opts):
        return book.add_format({"font_name":"Calibri","font_color":navy,"font_size":10,
                                "valign":"vcenter",**opts})

    def head(color):
        return fmt(bg_color=color,font_color="white",bold=True,align="center",text_wrap=True)

    header, green, amber = map(head,[navy,teal,gold])
    title = fmt(bg_color=navy, font_color="white",bold=True,font_size=16,indent=1)
    info = fmt(bg_color="#EAF3F6",indent=1,text_wrap=True)
    date = fmt(num_format="yyyy-mm-dd")
    num = fmt(num_format="0.0000")
    pct = fmt(num_format="0.0000%;[Red](0.0000%);0.0000%")
    pts = fmt(num_format='0.00000;[Red](0.00000);0.00000')
    points = fmt(num_format='0.00" pp";[Red](0.00)" pp";0.00" pp"')
    total = fmt(bg_color="#E0F3F0",bold=True,num_format="0.0000")
    small = fmt(num_format="0.00%")

    def setup(sh, name, text, last="J"):
        sh.hide_gridlines(2)
        sh.set_default_row(18)
        sh.set_zoom(85)
        sh.set_tab_color(teal)
        sh.set_landscape()
        sh.set_margins(.24,.24,.3,.3)
        sh.fit_to_pages(1,0)
        sh.merge_range(f"A1:{last}1",name,title)
        sh.set_row(0,33)
        sh.merge_range(f"A2:{last}2",text,info)
        sh.set_row(1,32)

    # One matrix cell per release date and indicator, one log row per valid period.
    updates = defaultdict(lambda: defaultdict(list))
    for event in events.itertuples():
        updates[event.published][event.key].append(event)
    positions = {k:MATRIX+i for i,k in enumerate(INDICATORS)}
    # Both source sheets use the same row blocks, one per indicator.
    score_col = "I" if comparison else "M"
    z_formulas = {}
    lei_formulas = {}
    for k, block in events.groupby("key"):
        lo, hi = block.row.min(), block.row.max()
        published = f"Raw!$C${lo}:$C${hi}"
        scores = f"Raw!${score_col}${lo}:${score_col}${hi}"
        # A numeric zero is a release. Missing scores must stay blank.
        z_formulas[k] = (
            f'=IF(COUNTIFS({published},$A{{r}},{scores},"<>")=0,"",'
            f'SUMIF({published},$A{{r}},{scores})*{col(positions[k])}$5)'
        )
        if comparison:
            # LEI column Z contains the actual date only for eligible periods.
            eligible = f"LEI!$Z${lo}:$Z${hi}"
            inputs = f"LEI!$L${lo}:$L${hi}"
            lei_formulas[k] = (
                f'=IF(COUNTIF({eligible},$A{{r}})=0,"",'
                f'SUMIF({eligible},$A{{r}},{inputs})*{col(positions[k])}$5/100)'
            )
    first_col, last_col = col(MATRIX), col(GROUP_LEVEL-1)
    sector_colors = ["#236284", "#317360", "#675182", "#8A572F", "#275986", "#256E71"]
    section = [head(c) for c in sector_colors]
    label = fmt(bg_color="#E8EFF3", bold=True, align="center",text_wrap=True)
    stock = fmt(bg_color="#F3F6F8", font_color="#415D70", align="center", font_size=9)
    fixed = fmt(bg_color="#F0F5F8", align="center",num_format="0.00")
    adjusted = fmt(bg_color="#FFF2DC", align="center",bold=True,num_format="0.00")
    fraction = fmt(bg_color="#F0F5F8", align="center",num_format="0.000%")
    counts = fmt(num_format="0",align="center",font_color="#365A71")
    format_pts = "0.00000;[Red](0.00000);0.00000"
    format_rate = "0.00000%;[Red](0.00000%);0.00000%"
    nav = fmt(font_color="#15587B",bold=True,align="center",underline=True,bg_color="#E1EEF5")
    classic = fmt(num_format="0.0000",font_color="#567080")
    dateserial = fmt(num_format="yyyy-mm-dd",bold=True)
    warning = fmt(font_color="#8D371C",bg_color="#FFE7D5",bold=True)
    endrow = len(dates)+8
    lags = {key: dates.get_indexer(dates - delta) for key,delta in OFFSETS.items()}
    actual = benchmark.to_numpy()
    held = benchmark.ffill().to_numpy()
    for key in methods:
        result = model[key]
        z = key=="z"
        formulas = z_formulas if z else lei_formulas
        source = f"Raw!{score_col}" if z else "LEI!L"
        if not z:
            release_dates = f"LEI!$Z${FIRST}:$Z${events.row.max()}"
        sh = book.get_worksheet_by_name(TABS[key])
        ink = green if z else amber
        movement = pts if z else pct
        caption = ("Read left to right. Add the signed scores released today, divide by 36 and add the points to the previous level." if z else
                   "Sum today's weighted contributions. Multiply the previous level by one plus the daily return.")
        setup(sh, TABS[key]+"    /    Daily releases",caption,"F")
        sh.set_tab_color(teal if z else gold)
        sh.set_zoom(80)
        sh.freeze_panes(7,6)
        sh.repeat_rows(0,6)
        sh.set_column("A:F",16)
        sh.set_column(MATRIX,GROUP_LEVEL-1,20)
        sh.set_column(GROUP_LEVEL,QUOTE+2,16)
        sh.set_row(2,22)
        sh.set_row(3,22)
        sh.set_row(4,22)
        sh.set_row(5,19)
        sh.set_row(6,62)
        sh.set_row(7,22)
        sh.set_row(1,39)
        sh.set_row(0,33)
        # Jump directly to an informative release day or the latest date.
        sample = max((d for d in updates if d >= dates[-1] - pd.DateOffset(months=6)),
                     key=lambda d:(len(updates[d]),d),default=max(updates))
        example = dates.get_loc(sample)+9
        jumps = [("Summary","Summary!A1"),("Release Log","'Release Log'!A1"),
                 ("Raw" if z else "LEI inputs","Raw!A5" if z else "LEI!A5"),
                 ("Example",f"'{sh.name}'!G{example}"),("Latest",f"'{sh.name}'!G{endrow}"),
                 ("Six groups",f"'{sh.name}'!{col(GROUP_LEVEL)}8")]
        for j,(text,addr) in enumerate(jumps):
            sh.write_url(2,j,"internal:"+addr,nav,text)
        sh.write("A4","Indicators",header)
        sh.write_formula("B4",f"=COUNTA({first_col}7:{last_col}7)",counts,len(items))
        sh.write("C4","SD cap",header)
        sh.write("E4","Weekly factor",header)
        if z:
            sh.write_number("D4",CAP,fixed)
            sh.write_number("F4",WEEKLY_FACTOR,adjusted)
        else:
            sh.write_formula("D4","='Z Calculation'!D4",fixed,CAP)
            sh.write_formula("F4","='Z Calculation'!F4",adjusted,WEEKLY_FACTOR)
        sh.merge_range("A5:F5",
            "Row 5    /    Frequency factor applied to each capped Z." if z else
            "Row 5    /    Full inverse-SD weight × frequency factor.",info)
        sh.merge_range("A6:F6","A blank cell means no eligible release. A published zero still counts.",info)
        headers = ["Date","Prior level","Releases","Sum of scores" if z else "Daily return",
                   "Points added" if z else "Point change","Z index" if z else "LEI-style index"]
        for j,h in enumerate(headers):
            sh.write(6,j,h,ink if j in (3,4,5) else header)
        sh.write_datetime(7,0,dates[0]-pd.Timedelta(days=1),date)
        sh.merge_range("B8:E8","Opening level",label)
        sh.write_number("F8",BASE,total)
        # The six sector blocks are contiguous, so each subtotal is a short SUM.
        limits = []
        for j,(name,members) in enumerate(GROUPS.items()):
            left, right = positions[members[0]], positions[members[-1]]
            limits.append((col(left),col(right)))
            sh.merge_range(0,left,0,right,name,section[j])
            sh.merge_range(1,left,1,right,
                 ("Capped signed Z × frequency factor" if z else "Capped signed input × adjusted weight / 100")
                 + "    •    " + str(len(members)) + " indicators",info)
            sh.merge_range(2,left,2,right,"",nav)
            sh.write_url(2,left,f"internal:'{sh.name}'!{col(GROUP_LEVEL+j)}8",nav,"View group index")
            sh.merge_range(3,left,3,right,"Daily observations    /    Only new releases enter the row sum",label)
            for k in members:
                c = positions[k]
                weekly = items.at[k,"frequency"]=="Weekly"
                factor = WEEKLY_FACTOR if weekly else 1.
                if z:
                    if weekly:
                        sh.write_formula(4,c,"=$F$4",adjusted,factor)
                    else:
                        sh.write_number(4,c,1.,fixed)
                else:
                    wr = FIRST+items.index.get_loc(k)
                    expression = f"=Weights!F{wr}" + ("*$F$4" if weekly else "")
                    sh.write_formula(4,c,expression,fraction,
                                     result["within"][k]*result["weights"][name]*factor)
                sh.write(5,c,items.at[k,"ticker"],stock)
                sh.write(6,c,items.at[k,"indicator"],section[j])
            lc,mc = GROUP_LEVEL+j,GROUP_MOVE+j
            sh.write_formula(3,lc,f"=COUNTA({col(left)}7:{col(right)}7)",counts,len(members))
            expr = f"={col(lc)}4/$B$4" if z else f"=Weights!H{FIRST+items.index.get_loc(members[0])}"
            sh.write_formula(4,lc,expr,fraction,result["weights"][name])
            for c in (lc,mc):
                sh.write(6,c,SHORT[j],section[j])
            sh.write_number(7,lc,BASE,total)
        sh.merge_range(0,GROUP_LEVEL,0,GROUP_MOVE-1,"Six group indices    /    Base 100",title)
        sh.merge_range(1,GROUP_LEVEL,1,GROUP_MOVE-1,
                       "Row 4 shows indicator counts. Row 5 shows group weights. A quiet group keeps its last level.",info)
        sh.merge_range(2,GROUP_LEVEL,2,GROUP_MOVE-1,"",nav)
        sh.write_url(2,GROUP_LEVEL,f"internal:'{sh.name}'!G8",nav,"Back to indicators")
        sh.merge_range(5,GROUP_LEVEL,5,GROUP_MOVE-1,"Index levels",ink)
        sh.merge_range(5,GROUP_MOVE,5,GROUP_MOVE+5,"Group points" if z else "Group returns",ink)
        for field,start in COLS.items():
            if field == "Momentum":
                h = "Momentum   /   Change in 3M movement " + ("(index points)" if z else "(percentage points)")
            else:
                h = field+" change in index level " + ("(points)" if z and field in POINT_WINDOWS else "(%)")
            sh.merge_range(5,start,5,start+6,h,ink)
            for j,name in enumerate(["Overall"]+SHORT):
                sh.write(6,start+j,name,ink)
        if z:
            sh.write(6,QUOTE,"ECSURPUS quote",header)
            sh.write(6,QUOTE+1,"Chart only • held",header)
            sh.write(6,QUOTE+2,"Reconciliation gap (points)",header)
            sh.conditional_format(8,QUOTE+2,endrow-1,QUOTE+2,
                                  {"type":"cell","criteria":"!=","value":0,"format":warning})
        sh.print_area(f"A1:F{endrow}")
        sh.autofilter(6,0,endrow-1,GROUP_LEVEL-1)
        sh.write_comment("C7","Counts each eligible reference period, including multiple periods in a single cell. Filter for positive counts. Do not sort the daily chain.")
        values_fmt = fmt(bg_color="#DCF2EE" if z else "#FFECDC",font_color=teal if z else gold,
                         bold=True,num_format=format_pts if z else format_rate)
        levels = result["levels"].to_numpy()
        moves = result["moves"].to_numpy()
        changes = {k:v.to_numpy() for k,v in result["changes"].items()}
        daily = result["daily_total"].to_numpy()
        for i,day in enumerate(dates):
            r = i+9
            todays = updates.get(day,{})
            sh.write_datetime(r-1,0,day,dateserial if todays else date)
            prior = levels[i-1,0] if i else BASE
            sh.write_formula(r-1,1,f"=F{r-1}",classic,prior)
            row = f"{first_col}{r}:{last_col}{r}"
            extra = 0
            for k in INDICATORS:
                prints = todays.get(k)
                c = positions[k]
                expr = formulas[k].format(r=r)
                if not prints:
                    sh.write_formula(r-1,c,expr,None,"")
                    continue
                value = sum(ev.signed * result["factor"].iat[ev.Index] if z else
                            result["overall_rates"].iat[ev.Index] for ev in prints)
                sh.write_formula(r-1,c,expr,values_fmt,value)
                if len(prints)>1:
                    refs = [f"{source}{ev.row}" for ev in prints]
                    extra += len(prints)-1
                    lines = ["Joint release • " + ("capped signed Z" if z else "capped signed LEI input")]
                    for ev, ref in zip(prints,refs):
                        score = ev.signed if z else ev.directional
                        lines.append(f"{ev.reference:%Y-%m-%d}    {score:+.6f}    {ref}")
                    lines.append("Sum all periods, then apply the row 5 factor." if z else
                                 "Sum all periods, then apply the row 5 weight / 100.")
                    sh.write_comment(r-1,c,"\n".join(lines),{"width":320,"height":45+19*len(lines)})
            count = (f"COUNT({row})" + (f"+{extra}" if extra else "") if z else
                     f"COUNTIF({release_dates},$A{r})")
            sh.write_formula(r-1,2,f'=IF({count}=0,"",{count})',counts,
                             len(todays)+extra if todays else "")
            row_sum = daily[i]*len(items) if z else daily[i]
            sh.write_formula(r-1,3,f'=IF(C{r}="","",SUM({row}))',movement,row_sum if todays else "")
            point_expr = f"D{r}/$B$4" if z else f"B{r}*D{r}"
            point_move = daily[i] if z else prior*daily[i]
            sh.write_formula(r-1,4,f'=IF(C{r}="","",{point_expr})',pts,point_move if todays else "")
            expr = f"=SUM(B{r},E{r})" if z else f'=IF(D{r}="",B{r},B{r}*(1+D{r}))'
            sh.write_formula(r-1,5,expr,total if todays else classic,levels[i,0])
            active = {GROUP_OF[k] for k in todays}
            for j,g in enumerate(GROUPS):
                a, b = col(GROUP_LEVEL+j),col(GROUP_MOVE+j)
                lo,hi = limits[j]
                block = f"{lo}{r}:{hi}{r}"
                denom = 4 if z else 5
                sh.write_formula(r-1,GROUP_MOVE+j,
                                 f'=IF(COUNT({block})=0,"",SUM({block})/{a}${denom})',
                                 movement,moves[i,j] if g in active else "")
                expr = (f"=SUM({a}{r-1},{b}{r})" if z else
                        f'=IF({b}{r}="",{a}{r-1},{a}{r-1}*(1+{b}{r}))')
                sh.write_formula(r-1,GROUP_LEVEL+j,expr,num if g in active else classic,levels[i,j+1])
            if z:
                first, last = col(GROUP_LEVEL), col(GROUP_MOVE-1)
                expr = f"=ROUND(SUMPRODUCT({first}{r}:{last}{r},{first}$5:{last}$5)-F{r},9)"
                sh.write_formula(r-1,QUOTE+2,expr,pts,0)
            for field, start in COLS.items():
                if np.isnan(changes[field][i,0]):
                    continue
                for j in range(7):
                    x = col(LEVEL_COLS[j])
                    val = changes[field][i,j]
                    if field=="Momentum":
                        prior = 9+lags["3M"][i]
                        y = col(COLS["3M"]+j)
                        expr = f"={y}{r}-{y}{prior}" if z else f"=100*({y}{r}-{y}{prior})"
                        mask = pts if z else points
                        if not z:
                            val *= 100
                    else:
                        prior = 9+lags[field][i]
                        as_points = z and field in POINT_WINDOWS
                        expr = f"={x}{r}-{x}{prior}" if as_points else f"={x}{r}/{x}{prior}-1"
                        mask = pts if as_points else pct
                    sh.write_formula(r-1,start+j,expr,mask,val)
            if z and np.isfinite(held[i]):
                if np.isfinite(actual[i]):
                    sh.write_number(r-1,QUOTE,actual[i],num)
                    expr = f"={col(QUOTE)}{r}"
                else:
                    expr = f"={col(QUOTE+1)}{r-1}"
                sh.write_formula(r-1,QUOTE+1,expr,num,held[i])
    write_charts(book, model, benchmark, setup, header, green, amber, num, small, info)

def write_charts(book, model, benchmark, setup, header, green, amber, num, small, info):
    dates = model["dates"]
    end = len(dates)+8
    comparison = "lei" in model
    methods = ["z","lei"] if comparison else ["z"]
    colors = {"z":"#007875","lei":"#C65F24","bbg":"#627196"}
    pp = book.add_format({"font_name":"Calibri","font_color":"#173650","font_size":10,
                          "num_format":'0.000" pp";[Red](0.000)" pp";0.000" pp"'})
    zpoints = book.add_format({"font_name":"Calibri","font_color":"#173650","font_size":10,
                               "num_format":'0.000" pts";[Red](0.000)" pts";0.000" pts"'})
    level_title = "Z index and LEI-style index" if comparison else "Z index"
    headings = {"Level":level_title+"    •    Base 100", "3M":"Three-month change",
                "Momentum":"Momentum    /    Change in 3M movement"}
    explanation = ("LEI-style keeps average growth, including inflation, so its level is not comparable "
                   "with the Z index.")
    captions = {
        "Level": "Z uses the left axis. LEI-style uses the right axis. " + explanation if comparison else
                 "Z adds points to 100. The six group levels weighted by their indicator counts reconcile to the overall Z index.",
        "3M":"Z shows the point change from three calendar months earlier." +
             (" LEI-style shows percentage change on the right axis." if comparison else "") +
             " The last chart compares Z with Bloomberg.",
        "Momentum":"Current 3M change less the 3M change three months earlier. Z is in index points." +
                   (" LEI-style is in percentage points on the right axis." if comparison else ""),
    }
    for page, field in [("Summary","Level"), (CHANGE_TAB,"3M"), ("Acceleration","Momentum")]:
        sh = book.get_worksheet_by_name(page)
        level = field=="Level"
        columns = LEVEL_COLS if level else list(range(COLS[field], COLS[field]+7))
        setup(sh, "US economic activity    /    " + headings[field], captions[field], "L")
        sh.set_column("A:L",13)
        sh.set_default_row(18)
        sh.set_zoom(80)
        sh.set_tab_color(colors["z"] if level else colors["lei"] if field=="3M" else "#455C88")
        sh.set_paper(8)
        sh.set_portrait()
        sh.fit_to_pages(1,1)
        sh.write("A3","As of",header)
        sh.merge_range("B3:C3",dates[-1].strftime("%d %b %Y"),header)
        links = [n for n in ["Summary",CHANGE_TAB,"Acceleration"] if n!=page]
        links = [TABS[k] for k in methods] + links + (["Release Log","Raw","LEI","Weights"] if comparison else ["Release Log","Raw","Data Quality"])
        for j,name in enumerate(links,3):
            link_text = "3M Change" if name == CHANGE_TAB else name.replace("Calculation","Calc")
            sh.write_url(2,j,f"internal:'{name}'!A1",string=link_text)
        sh.set_row(3,55)
        for j,h in enumerate(["Method","Overall"]+SHORT):
            sh.write(3,j,h,header)
        for m,key in enumerate(methods):
            sh.write(4+m,0,"Z index" if key=="z" else "LEI-style",green if m==0 else amber)
            series = model[key]["levels"] if level else model[key]["changes"][field]
            mask = num if level else zpoints if key=="z" else small if field=="3M" else pp
            for j,v in enumerate(series.iloc[-1]):
                if pd.notna(v):
                    sh.write_formula(4+m,j+1,f"='{TABS[key]}'!{col(columns[j])}{end}",mask,
                                     v*100 if field=="Momentum" and key=="lei" else v)
        sh.merge_range(3,8,5,11,
                       "Review one day on Z Calculation. Sum the colored cells, then divide by 36. Weekly claims count ¼. Each Z is capped at ±3 before weighting.",info)
        note = ("LEI-style limits each input to its calibration mean ±3 SD before weighting. The fit excludes Mar 2020 – Dec 2021. All release dates remain in the index." if comparison else
                "Each group uses its own indicator count. See Release Log for original Z, capped Z, frequency factor and contributions. The rolling estimates use untrimmed history.")
        sh.merge_range(6,0,6,11,note,info)
        sh.set_row(6,30)
        for scope in range(8 if field=="3M" else 7):
            overlay = scope==7
            size = scope==0 or overlay
            chart = book.add_chart({"type":"line"})
            first = 8 if level else 8+dates.get_loc(model["z"]["changes"][field].first_valid_index())
            for key in (["z","bbg"] if overlay else methods):
                bbg = key=="bbg"
                tab = TABS["z"] if bbg else TABS[key]
                fieldcol = QUOTE+1 if bbg else columns[0 if overlay else scope]
                initial = first
                if overlay:
                    initial = max(initial,8+dates.get_loc(benchmark.first_valid_index()))
                legend = "ECSURPUS (right)" if bbg else NAMES[key]
                if level and comparison:
                    legend += " (left)" if key=="z" else " (right)"
                elif not level and not bbg:
                    legend = "Z (points)" if key=="z" else ("LEI-style (%, right)" if field=="3M" else "LEI-style (pp, right)")
                chart.add_series({"name":legend,
                                  "categories":[tab,initial,0,end-1,0],
                                  "values":[tab,initial,fieldcol,end-1,fieldcol],
                                  "line":{"color":colors[key],"width":1.45 if size else 1.1},
                                  "y2_axis":key!="z"})
            text = ("Z index   /   3M change vs Bloomberg US Economic Surprise Index" if overlay else
                    "Overall" if scope==0 else list(GROUPS)[scope-1])
            chart.set_title({"name":text,"name_font":{"size":13 if size else 11,"color":"#173650"}})
            chart.set_x_axis({"date_axis":True,"num_format":"yyyy","major_unit":2 if size else 4,
                              "major_unit_type":"years","label_position":"low","num_font":{"size":9}})
            primary = {"num_format":"0.0" if level else '0.0" pt"', "label_position":"low",
                       "num_font":{"size":9},"major_gridlines":{"visible":True,"line":{"color":"#E3EBF0"}}}
            if overlay:
                chart.set_y2_axis({"num_format":"0.0","major_gridlines":{"visible":False}})
            elif level and comparison:
                # Fit each axis to the full history, including the opening level.
                secondary = {"label_position":"high","major_gridlines":{"visible":False}}
                for axis,method in [(primary,"z"),(secondary,"lei")]:
                    history = model[method]["levels"].iloc[:,scope]
                    low, high = min(BASE,history.min()), max(BASE,history.max())
                    padding = max((high-low)*0.06, 1.)
                    axis.update(min=np.floor(low-padding),max=np.ceil(high+padding),
                                num_format="0",num_font={"size":9,"color":colors[method]})
                chart.set_y2_axis(secondary)
            elif comparison:
                # Use separate units and align zero. Allow for asymmetric historical ranges.
                secondary = {"num_format":"0.0%" if field=="3M" else '0.0" pp"',
                             "num_font":{"size":9},"major_gridlines":{"visible":False}}
                for axis,method in [(primary,"z"),(secondary,"lei")]:
                    series = model[method]["changes"][field].iloc[:,scope]
                    peak = max(abs(series.min()),abs(series.max()),1e-8)
                    if method=="lei" and field=="Momentum":
                        peak *= 100
                    limit = peak*1.10
                    axis.update(min=-limit,max=limit,major_unit=limit/3)
                chart.set_y2_axis(secondary)
            chart.set_y_axis(primary)
            chart.set_legend({"position":"bottom","font":{"size":9}} if comparison or overlay else {"none":True})
            chart.set_chartarea({"border":{"none":True}})
            chart.set_size({"width":1128 if size else 560,"height":330 if size else 280})
            row = 7 if scope==0 else 58 if overlay else 22+12*((scope-1)//2)
            sh.insert_chart(row,0 if size or scope%2 else 6,chart,{"x_offset":4,"y_offset":4})
        sh.print_area("A1:L73" if field=="3M" else "A1:L58")
