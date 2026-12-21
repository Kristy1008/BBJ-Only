"""Compare two daily scores on the existing BBJ-Only cache. Run after pull_data.py."""
from pathlib import Path
from tempfile import TemporaryDirectory
import json

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as col
from plotly.offline import get_plotlyjs

import main as raw

BASE = raw.ROOT / "US Activity - LEI vs Average Z"
METHOD = "https://www.conference-board.org/data/bci/index.cfm?id=2154"
START, END = "2006-01-01", "2025-12-31"
# Inclusive reference dates, used only to fit the fixed LEI-style parameters.
LEI_EXCLUSION = ("2020-03-01", "2021-12-31")
FIRST = raw.FIRST


def checked_zip(*columns):
    """Check Excel layout sizes before pairing columns, including on Python 3.9."""
    sizes = [len(column) for column in columns]
    if len(set(sizes)) != 1:
        raise ValueError(f"Excel column counts do not match: {sizes}")
    return zip(*columns)


def calibration_note():
    span = " to ".join(pd.Timestamp(day).strftime("%b %Y") for day in LEI_EXCLUSION)
    return (f"LEI-style input SDs and survey means and SDs exclude {span} from the fixed "
            f"{START[:4]}–{END[:4]} sample. Rolling Average Z and daily scores retain those months.")


def lei_input(key, info, f):
    """Adapt the earlier comparison's Step 1 to the current release ledger."""
    full = f.reference.between(START, END) & f.prior_source.ne("Same-day Default")
    fit = full & ~f.reference.between(*LEI_EXCLUSION)
    v, p = f.value, f.prior
    f["recent"], f["older"] = np.nan, np.nan
    if info.frequency == "Weekly":
        # Two non-overlapping, consecutive four-week windows.
        contiguous = f.reference.diff(7).eq(pd.Timedelta(weeks=7))
        recent = v.rolling(4).mean().where(contiguous)
        older = v.shift(4).rolling(4).mean().where(contiguous)
        f["recent"], f["older"] = recent, older
        x, rule = 200 * (recent - older) / (recent + older), "4w vs prior 4w, symmetric %"
    elif info["transform"] == "Diffusion" or key in {"USHBMIDX", "Michigan", "CONF"}:
        sample = v[fit]
        x, rule = (v - sample.mean()) / sample.std(), "Standardized survey level"
    elif info["transform"] == "Growth":
        x, rule = 200 * (v - p) / (v + p), "Symmetric %"
    elif info["transform"] == "Payroll %":
        x, rule = f.x, "Payroll change / midpoint, %"
    elif key in {"UNRATE", "TCU"}:
        x, rule = v - p, "Change in percentage points"
    elif key == "CICRTOT":
        x, rule = v, "Reported change, USD bn"
    elif info["transform"] == "Reported" and info.unit == "%":
        x, rule = 200 * v / (200 + v), "MoM to symmetric %"
    else:
        raise ValueError(f"Unclassified input {key}")
    # Keep the inclusive comparison on its own survey normalization.
    full &= x.notna()
    fit &= x.notna()
    inclusive = x
    if rule == "Standardized survey level":
        inclusive = (v - v[full].mean()) / v[full].std()
    f["inclusive_x"] = inclusive.where(full)
    sigma_full = f.inclusive_x.std()
    f["fit"], f["lei_x"] = fit, x
    sigma = x[fit].std()
    if not (0 < sigma < np.inf and 0 < sigma_full < np.inf) or not np.isfinite(x[f.signed.notna()]).all():
        raise ValueError(f"Missing volatility or live score for {key}")
    if rule == "Standardized survey level":
        np.testing.assert_allclose([sigma, sigma_full], 1, atol=1e-12)
    f["directional"] = info.sign * x
    return dict(rule=rule, n=fit.sum(), start=f.reference[fit].min(), end=f.reference[fit].max(),
                mean=v[fit].mean(), sd=v[fit].std(), sigma=sigma, inv=1/sigma, sigma_full=sigma_full)


def add_acceleration(frames, daily, links, st):
    """Difference signed scores by reference period before holding them on the calendar."""
    z_changes, x_changes = {}, {}
    for k, f in frames.items():
        # For a joint bulletin the newest period uses the earlier period in that
        # same bulletin. Do not take a difference across forward-filled days.
        valid = f.loc[f.signed.notna()]
        f["prev_row"] = valid.row.shift()
        f["prev_ref"] = valid.reference.shift()
        f["dz"] = valid.signed.diff()
        f["dx"] = valid.directional.diff()
        indexed = f.set_index("row")
        z_changes[k] = links[k].map(indexed.dz)
        x_changes[k] = links[k].map(indexed.dx)

    dz, dx = pd.DataFrame(z_changes), pd.DataFrame(x_changes)
    pd.testing.assert_frame_equal(dz.notna(), dx.notna())
    daily["pairs"] = dz.count(axis=1)
    daily["change_den"] = dx.notna().mul(st.inv).sum(axis=1)
    if daily.pairs.min() < 1:
        raise ValueError("Need at least one pair of scores at the start of the chart.")
    daily["az"] = dz.mean(axis=1)
    daily["ax"] = dx.mul(st.inv).sum(axis=1) / daily.change_den
    for field in ("az", "ax"):
        values = daily[field].to_numpy()
        daily[field+"3"] = [values[j:i+1].mean() if pd.notna(daily.three.iat[i]) else np.nan
                            for i, j in enumerate(daily["first"])]
    quiet = daily.updates.eq(0) & (daily.index != daily.index[0])
    np.testing.assert_allclose(daily[["az","ax"]].diff().loc[quiet], 0, atol=1e-12)
    return dz, dx


def calculate():
    items, frames, daily, z, links = raw.calculate()
    if len(items) != 36:
        raise ValueError("Expected the 36 BBJ-Only series.")
    stats, inputs = {}, {}
    for k, info in items.iterrows():
        f = frames[k]
        stats[k] = lei_input(k, info, f)
        # Use identical as-of release rows for both scores, including joint bulletins.
        inputs[k] = links[k].map(f.set_index("row").directional)
    st = pd.DataFrame.from_dict(stats, orient="index")
    x = pd.DataFrame(inputs)
    pd.testing.assert_frame_equal(x.notna(), z.notna())
    active = x.notna().mul(st.inv)
    daily["den"] = active.sum(axis=1)
    weights = active.div(daily.den, axis=0)
    np.testing.assert_allclose(weights.sum(axis=1), 1)
    daily["lei"] = (x * weights).sum(axis=1)
    daily["lei3"] = [daily.lei.iloc[j:i+1].mean() if pd.notna(daily.three.iat[i]) else np.nan
                     for i, j in enumerate(daily["first"])]
    quiet = daily.updates.eq(0) & (daily.index != daily.index[0])
    np.testing.assert_allclose(daily.lei.diff()[quiet], 0, atol=1e-12)
    dz, dx = add_acceleration(frames, daily, links, st)
    # External overlay only. Quotes never participate in the composites.
    daily["bbg"] = raw.load_benchmark(daily.index)
    if daily.loc[daily.three.notna(), "bbg"].count() < 2:
        raise ValueError(f"Insufficient matched dates for {raw.BENCHMARK}.")
    return items, frames, daily, z, links, st, x, weights, dz, dx


# Independent agency releases in the same units as the Bloomberg input.
# One random row per selected series, followed by a targeted joint bulletin.
# Sorted by reference, NumPy default_rng(20261221), pandas sample(1) sequentially.
CHECKS = [
    ("payroll_change","2025-04-30","2025-05-02",177,"BLS",
     "https://www.bls.gov/news.release/archives/empsit_05022025.htm", "April was revised to +147 thousand on June 6. The cache retains +177."),
    ("UNRATE","2025-03-31","2025-04-04",4.2,"BLS",
     "https://www.bls.gov/news.release/archives/empsit_04042025.htm", "Civilian unemployment rate, seasonally adjusted."),
    ("PersIncome","2024-03-31","2024-04-26",0.5,"BEA",
     "https://www.bea.gov/news/2024/personal-income-and-outlays-march-2024", "Personal income, monthly growth."),
    ("NominalPCE","2023-05-31","2023-06-30",0.1,"BEA",
     "https://www.bea.gov/news/2023/personal-income-and-outlays-may-2023", "Current-dollar spending growth, not the PCE price index."),
    ("ICSA","2025-05-23","2025-05-29",240,"DOL",
     "https://www.dol.gov/sites/dolgov/files/OPA/newsreleases/ui-claims/20250914.pdf",
     "Bloomberg labels Friday. DOL week ended Saturday, May 24. Revised to 239 thousand on June 5."),
    ("ip_mom","2025-01-31","2025-02-14",0.5,"Fed G.17",
     "https://www.federalreserve.gov/releases/g17/20250214/", "Total industrial production, monthly growth."),
    ("PERMIT","2025-04-30","2025-05-16",1412,"Census / HUD",
     "https://www.census.gov/construction/nrc/pdf/newresconst_202504.pdf", "Preliminary authorizations, seasonally adjusted annual rate."),
    ("payroll_change","2025-10-31","2025-12-16",-105,"BLS",
     "https://www.bls.gov/news.release/archives/empsit_12162025.htm", "Joint release, total nonfarm row. October enters the history."),
    ("payroll_change","2025-11-30","2025-12-16",64,"BLS",
     "https://www.bls.gov/news.release/archives/empsit_12162025.htm", "Joint release. November sets the December 16 daily score."),
]


def excel(path, data):
    items, frames, d, z, links, st, x, weights, dz, dx = data
    end, last = FIRST + len(d) - 1, d.index[-1]
    book = xlsxwriter.Workbook(path, {"strings_to_urls": False})
    summary, accel, daily, prints, lei, ws, checks = [book.add_worksheet(n) for n in
        ("Summary", "Acceleration", "Comparison", "Raw", "LEI", "Weights", "Spot Checks")]
    navy, teal, orange = "#15354B", "#007875", "#BA531B"
    num, pct, date = "0.0000;[Red](0.0000);0.0000", "0.00%", "yyyy-mm-dd"

    def fmt(**opts):
        return book.add_format(dict({"font_name":"Calibri","font_size":10,"font_color":navy,
                                     "valign":"vcenter"}, **opts))

    title = fmt(bg_color=navy, font_color="white", bold=True, font_size=16, indent=1)
    bar = fmt(bg_color="#EAF2F5", indent=1, text_wrap=True)
    link = fmt(font_color="#246095", underline=1, indent=1)
    heads = [fmt(bg_color=color, font_color="white", bold=True, align="center", text_wrap=True)
             for color in (navy, teal, orange)]
    formats = {}

    def style(mask, tint, stripe):
        key = mask, tint, stripe
        if key not in formats:
            bg = ["#F1F6F9" if stripe else "#FFFFFF", "#E2F4F0", "#FFF0E4"]
            formats[key] = fmt(num_format=mask or "General", bg_color=bg[tint],
                               font_color=[navy,teal,orange][tint], bold=bool(tint),
                               indent=1, text_wrap=not mask)
        return formats[key]

    def cell(sheet, r, j, value, formula=None, mask=num, tint=0):
        if pd.isna(value):
            return
        form = style(mask, tint, r % 2)
        if formula:
            sheet.write_formula(r-1, j, "=" + formula, form, float(value))
        else:
            sheet.write(r-1, j, value, form)

    for sh in book.worksheets():
        sh.hide_gridlines(2)
        sh.set_tab_color(teal if sh in (summary, daily) else orange)
        sh.set_zoom(85)
        sh.set_landscape()
        sh.set_margins(.25,.25,.25,.25)
        sh.fit_to_pages(1, 1 if sh in (summary, accel, ws) else 0)
        sh.set_default_row(18)

    def setup(sh, text, note, columns, widths, colors):
        sh.merge_range("A1:H1", text, title)
        sh.set_row(0, 33)
        sh.merge_range("A2:H2", note, bar)
        sh.set_row(1, 35)
        for j, dest in enumerate(book.worksheets()):
            sh.write_url(2, j, f"internal:{dest.name}!A1", link, dest.name)
        sh.freeze_panes(FIRST-1, 1)
        sh.repeat_rows(0, FIRST-2)
        sh.set_row(FIRST-2, 50)
        for j, (name, wid) in enumerate(checked_zip(columns, widths)):
            sh.set_column(j,j,wid)
            sh.write(FIRST-2,j,name,heads[colors.get(j,0)])

    count = len(items)
    start_a, start_b, start_dz, start_dx = [15 + j * count for j in range(4)]
    setup(daily, "01    /    Daily comparison     •     Raw vs LEI-style",
          "Latest valid release held until replaced. Both methods use the same active inputs. The three-month mean includes every calendar day after the date three months earlier.",
          ["Date","Raw • Average Z","LEI-style","Raw • 3M","LEI-style • 3M","Active","Updates","Sum of live inverse SDs",
           "Average ΔZ","LEI-style Δ","3M average ΔZ","3M LEI-style Δ","Paired inputs","Paired inverse SD sum",f"Bloomberg US Economic Surprise\n{raw.BENCHMARK}",
           *list(items.indicator)*4], [17,16,16,16,16,12,12,17,15,15,15,15,13,16,26]+[24]*count*4,
          {1:1,2:2,3:1,4:2,8:1,9:2,10:1,11:2,**{j:1+(j-start_a)//count%2 for j in range(start_a,start_dx+count)}})
    daily.outline_settings(True,True,False,True)
    daily.set_column(start_a,start_dx+count-1,24,None,{"level":1,"hidden":True})
    daily.set_column(14,14,26,None,{"collapsed":True})
    daily.merge_range(3,start_a,3,start_b-1,"Average Z   /   Signed Z by indicator",heads[1])
    daily.merge_range(3,start_dz,3,start_dx-1,"Acceleration   /   Change in signed Z",heads[1])
    daily.merge_range("A4:H4","Levels    /    Expand the grouped columns for inputs and inverse SDs.",heads[0])
    daily.merge_range("I4:N4","Acceleration    /    Latest change by release",heads[0])
    daily.write("O4","Benchmark only",fmt(bg_color="#4852A4",bold=True,font_color="white",align="center"))
    daily.autofilter(4,0,end-1, start_dx+count-1)
    daily.print_area(f"A1:O{end}")

    setup(ws, f"04    /    Weights and contributions     •     {last:%d %b %Y}",
          "Click an indicator for Raw or its treatment for LEI. LEI-style weights equal inverse SD divided by the live sum. The Average Z weight is 1 divided by the live count.",
          ["Indicator","Sign","LEI-style treatment","SD of input","Inverse SD","LEI-style weight","Signed Z","Z contribution",
           "Signed LEI input","LEI contribution","Fit count","Survey mean","Survey SD","Fit start","Fit end",
           "Bloomberg ticker","Average Z treatment","Payroll denominator","Release date","Print unit","Change in Z","ΔZ contribution","Change in LEI input","Paired LEI weight","LEI Δ contribution"],
          [37,10,28,14,14,15,14,15,15,16,12,14,14,16,16,22,21,22,16,18,16,16,16,16,16],
          {5:2,6:1,7:1,8:2,9:2,16:1,20:1,21:1,22:2,23:2,24:2})
    ws.set_paper(8)
    ws.write_url("A4","internal:Weights!A51",link,"COVID weight comparison  ↓")
    ws.merge_range("B4:J4","Rows 51–97 compare fixed LEI-style weights and input volatility with and without the excluded period.",bar)
    setup(prints, "02    /    Raw     •     Rolling Z by release",
          "Read D to I. The mean and sample SD use only earlier release days. Blank signed scores need more history or a valid input. The same row on LEI uses the same first print.",
          ["Indicator","Reference date","Actual release","First print","Prior basis","Raw input","Rolling mean","Rolling SD","Signed Z","Z before sign","Sign","Prior inputs",
           "Raw treatment","Bloomberg match","Stage","Prior source","Print unit","Bloomberg ticker","Prior reference"],
          [36,16,16,15,15,15,15,15,15,15,10,12,18,15,13,24,16,22,16],
          {j:1 for j in (5,6,7,8,9)})
    setup(lei, "03    /    LEI-style     •     Transformed inputs and inverse volatility",
          "A to E mirror Raw. J is the transformed input, L applies the sign and N gives the inverse SD before daily normalization. O and P contain only the fixed calibration sample.",
          ["Indicator","Reference date","Actual release","First print","Prior basis","Last 4w","Prior 4w","Survey mean","Survey SD","LEI input","Sign","Signed input",
           "Input SD","Inverse SD","Fit input","Fit print","LEI-style treatment","Print unit","Bloomberg ticker"],
          [36,16,16,15,15,14,14,14,14,15,10,15,14,14,14,14,28,16,22],
          {j:2 for j in (9,11,12,13)})
    for sh, dest, color in [(prints,lei,1),(lei,prints,2)]:
        for j, label in enumerate(["Previous signed score","Change in signed score","Previous reference"],19):
            sh.write(4,j,label,heads[color])
            sh.set_column(j,j,17)
        sh.set_tab_color([navy,teal,orange][color])
        sh.set_default_row(28)
        sh.set_row(2,20)
        sh.set_row(3,20)
        sh.write_url("A4",f"internal:{dest.name}!A6",link,f"Open {dest.name} calculations")
        sh.merge_range("B4:H4","Columns T–V show acceleration. Filter by indicator and keep the original row order.",bar)
        sh.autofilter(4,0,sum(map(len,frames.values()))+FIRST-2,21)
        sh.print_area(f"A1:{'L' if sh == prints else 'N'}{sum(map(len,frames.values()))+FIRST-1}")
        sh.set_paper(8)
    for j, label in enumerate(["Fit input incl. COVID","Survey print incl. COVID"],22):
        lei.write(4,j,label,heads[0])
        lei.set_column(j,j,18)
    for pos, (k, info) in enumerate(items.iterrows()):
        f, stat, i = frames[k], st.loc[k], FIRST + pos
        a, b = int(f.row.iloc[0]), int(f.row.iloc[-1])
        target = int(links[k].iat[-1])
        ca, cb = col(start_a+pos), col(start_b+pos)
        ws.set_row(i-1, 29)
        ws.write_url(i-1,0,f"internal:Raw!A{target}",link,info.indicator)
        cell(ws,i,1,info.sign,mask="+0;-0")
        ws.write_url(i-1,2,f"internal:LEI!A{target}",fmt(text_wrap=True,underline=1,font_color=orange,indent=1),stat.rule)
        cell(ws,i,3,stat.sigma,f"STDEV(LEI!O{a}:O{b})")
        cell(ws,i,4,stat.inv,f"1/D{i}")
        cell(ws,i,5,weights[k].iat[-1],f"E{i}/Comparison!H{end}",pct,2)
        cell(ws,i,6,z[k].iat[-1],f"Comparison!{ca}{end}",num,1)
        cell(ws,i,7,z[k].iat[-1]/d.live.iat[-1],f"G{i}/Comparison!F{end}",num,1)
        cell(ws,i,8,x[k].iat[-1],f"Comparison!{cb}{end}",num,2)
        cell(ws,i,9,x[k].iat[-1]*weights[k].iat[-1],f"I{i}*F{i}",num,2)
        cell(ws,i,10,stat.n,f"COUNT(LEI!O{a}:O{b})","0")
        survey = stat.rule == "Standardized survey level"
        if survey:
            cell(ws,i,11,stat["mean"],f"AVERAGE(LEI!P{a}:P{b})")
            cell(ws,i,12,stat.sd,f"STDEV(LEI!P{a}:P{b})")
        for j, val in enumerate([stat.start,stat.end,info.ticker,info["transform"],
                                 f.level_ticker.iat[0],f.published.iloc[target-a],info.unit],13):
            cell(ws,i,j,val,mask=date if j in (13,14,18) else None)
        cell(daily,4,start_b+pos,stat.inv,f"Weights!E{i}",num,2)
        cell(daily,4,start_dx+pos,stat.inv,f"Weights!E{i}",num,2)
        if pd.notna(dz[k].iat[-1]):
            cell(ws,i,20,dz[k].iat[-1],f"Comparison!{col(start_dz+pos)}{end}",num,1)
            cell(ws,i,21,dz[k].iat[-1]/d.pairs.iat[-1],f"U{i}/Comparison!M{end}",num,1)
            cell(ws,i,22,dx[k].iat[-1],f"Comparison!{col(start_dx+pos)}{end}",num,2)
            pair_weight = stat.inv / d.change_den.iat[-1]
            cell(ws,i,23,pair_weight,f"E{i}/Comparison!N{end}",pct,2)
            cell(ws,i,24,dx[k].iat[-1]*pair_weight,f"W{i}*X{i}",num,2)
        sign = f"Weights!$B${i}"
        for row in f.itertuples():
            r = row.row
            for j, val in enumerate([info.indicator, row.reference, row.published, row.value, row.prior]):
                if pd.isna(val):
                    continue
                mask = [None,date,date,num,num][j]
                prior_link = f"D{r-1}" if j == 4 and row.prior_source.startswith("Prior print") else None
                cell(prints,r,j,val,prior_link,mask)
                cached = (val - pd.Timestamp("1899-12-30")).days if j in (1,2) else val
                lei.write_formula(r-1,j,f"=Raw!{col(j)}{r}",style(mask,0,r%2),cached)

            # Raw uses the release input and a strictly preceding rolling sample.
            base = {"Growth":f"100*(D{r}/E{r}-1)", "Difference":f"D{r}-E{r}",
                    "Payroll %":f"100*D{r}/(E{r}+D{r}/2)"}.get(info["transform"],f"D{r}")
            cell(prints,r,5,row.x,base)
            if row.n:
                roll = f"F{a+int(row.lo)}:F{a+int(row.hi)}"
                cell(prints,r,6,row.mean,f"AVERAGE({roll})")
                cell(prints,r,7,row.sd,f"STDEV({roll})")
                cell(prints,r,11,row.n,f"COUNT({roll})","0")
            cell(prints,r,8,row.signed,f"J{r}*K{r}",num,1)
            cell(prints,r,9,row.z,f"(F{r}-G{r})/H{r}")
            cell(prints,r,10,info.sign,sign,"+0;-0")
            for j, val in enumerate([info["transform"],row.status,row.stage,row.prior_source,info.unit,info.ticker],12):
                cell(prints,r,j,val,mask=None)
            cell(prints,r,18,row.prior_reference,mask=date)

            # LEI uses the common source fields only. No rolling Z enters this formula.
            if info.frequency == "Weekly":
                cell(lei,r,5,row.recent,f"AVERAGE(D{r-3}:D{r})")
                cell(lei,r,6,row.older,f"AVERAGE(D{r-7}:D{r-4})")
                expr = f"200*(F{r}-G{r})/(F{r}+G{r})"
            elif survey:
                cell(lei,r,7,stat["mean"],f"Weights!L{i}")
                cell(lei,r,8,stat.sd,f"Weights!M{i}")
                expr = f"(D{r}-H{r})/I{r}"
            elif info["transform"] == "Growth":
                expr = f"200*(D{r}-E{r})/(D{r}+E{r})"
            elif stat.rule == "MoM to symmetric %":
                expr = f"200*D{r}/(200+D{r})"
            else:
                expr = base
            cell(lei,r,9,row.lei_x,expr)
            cell(lei,r,10,info.sign,sign,"+0;-0")
            cell(lei,r,11,row.directional,f"J{r}*K{r}",num,2)
            cell(lei,r,12,stat.sigma,f"Weights!D{i}")
            cell(lei,r,13,stat.inv,f"1/M{r}")
            if row.fit:
                cell(lei,r,14,row.lei_x,f"J{r}")
                cell(lei,r,15,row.value,f"D{r}")
            if pd.notna(row.inclusive_x):
                inclusive_formula = f"J{r}"
                if survey:
                    cell(lei,r,23,row.value,f"D{r}")
                    sample = f"X${a}:X${b}"
                    inclusive_formula = f"(D{r}-AVERAGE({sample}))/STDEV({sample})"
                cell(lei,r,22,row.inclusive_x,inclusive_formula)
            for j, val in enumerate([stat.rule,info.unit,info.ticker],16):
                cell(lei,r,j,val,mask=None)
            if pd.notna(row.prev_row):
                prev = int(row.prev_row)
                for sh, letter, delta, ink, field in [(prints,"I",row.dz,1,"signed"),(lei,"L",row.dx,2,"directional")]:
                    cell(sh,r,19,f.at[prev-a,field],f"{letter}{prev}")
                    cell(sh,r,20,delta,f"{letter}{r}-T{r}",num,ink)
                    serial = (row.prev_ref-pd.Timestamp("1899-12-30")).days
                    cell(sh,r,21,serial,f"B{prev}",date)
    ws.write("A42","Total contribution",heads[0])
    for j,val,mask in [(5,1,pct),(7,d.avg.iat[-1],num),(9,d.lei.iat[-1],num),
                       (21,d.az.iat[-1],num),(23,1,pct),(24,d.ax.iat[-1],num)]:
        cell(ws,42,j,val,f"SUM({col(j)}6:{col(j)}41)",mask,1 if j in (7,21) else 2)
    for i, text in enumerate([
        calibration_note(),
        "Levels use symmetric growth. A reported monthly change p in percent becomes 200p / (200 + p). The 10 survey levels use their fixed mean and SD. Weekly claims compare two four-week means.",
        "Payrolls use the first change divided by prior employment plus half the change. Revised BLS levels supply the denominators, including private payrolls as an ADP proxy.",
        "A same-day prior can supply the permit growth base. The published LEI monthly change is one input in both baskets. The LEI-style score has no trend adjustment, chaining or rebasing.",
        "Average Z uses the previous 60 monthly or 260 weekly inputs. For both methods the latest valid period in a joint bulletin replaces the old reading. Quiet days carry it forward."
    ],44):
        ws.merge_range(f"A{i}:J{i}",text,bar)
        ws.set_row(i-1,26)
    ws.write_url("A49",METHOD,link,"Conference Board methodology")
    # Both columns refer to the full 36-series basket, independent of early coverage.
    inc_inv = 1 / st.sigma_full
    inc_w = inc_inv / inc_inv.sum()
    exc_w = st.inv / st.inv.sum()
    surveys = st.rule.eq("Standardized survey level")
    focus = ["payroll_change", "ADP", "UNRATE", "PersIncome"]
    multiple = '0.00"x"'
    pp = '+0.00;-0.00;0.00'
    ws.merge_range("A51:J51","LEI-style weights     /     Impact of excluding COVID",title)
    ws.set_row(50,32)
    ws.merge_range("A59:J59","All 36 indicators    /    Each weight is the inverse input SD divided by the sum of inverse SDs in its column.",bar)
    for r in (52,60):
        ws.set_row(r-1,43)
        for j, header in enumerate(["Indicator","Survey","Weight incl. COVID","Weight excl. COVID",
                                    "Change (pp)","SD ratio incl. / excl.","SD incl. COVID","SD excl. COVID",
                                    "Inverse SD incl. COVID","Inverse SD excl. COVID"]):
            ws.write(r-1,j,header,heads[1 if j==2 else 2 if j==3 else 0])
    masks = [pct,pct,pp,multiple,num,num,num,num]
    for pos, (k, info) in enumerate(items.iterrows()):
        r = 61 + pos
        src = FIRST + pos
        a, b = int(frames[k].row.iat[0]), int(frames[k].row.iat[-1])
        ws.set_row(r-1,27)
        cell(ws,r,0,info.indicator,mask=None)
        cell(ws,r,1,"Yes" if surveys[k] else "No",mask=None)
        values = [inc_w[k],exc_w[k],100*(exc_w[k]-inc_w[k]),st.sigma_full[k]/st.sigma[k],
                  st.sigma_full[k],st.sigma[k],inc_inv[k],st.inv[k]]
        formulas = [f"I{r}/SUM(I$61:I$96)",f"J{r}/SUM(J$61:J$96)",f"100*(D{r}-C{r})",
                    f"G{r}/H{r}",f"STDEV(LEI!W{a}:W{b})",f"D{src}",f"1/G{r}",f"E{src}"]
        if k in focus:
            top = 53 + focus.index(k)
            ws.set_row(top-1,28)
            cell(ws,top,0,info.indicator,mask=None)
            cell(ws,top,1,"No",mask=None)
        for j,(value,expr,mask) in enumerate(checked_zip(values,formulas,masks),2):
            tint = {2:1,3:2}.get(j,0)
            cell(ws,r,j,value,expr,mask,tint)
            if k in focus:
                cell(ws,top,j,value,f"{col(j)}{r}",mask,tint)
    ws.write("A57",f"Survey indicators ({surveys.sum()})",heads[0])
    ws.write("A97","Total weight",heads[0])
    for j, wgt in [(2,inc_w),(3,exc_w)]:
        letter = col(j)
        cell(ws,57,j,wgt[surveys].sum(),f'SUMIF(B61:B96,"Yes",{letter}61:{letter}96)',pct,j-1)
        cell(ws,97,j,wgt.sum(),f"SUM({letter}61:{letter}96)",pct,j-1)
    cell(ws,57,4,100*(exc_w[surveys].sum()-inc_w[surveys].sum()),"100*(D57-C57)",pp)
    ws.merge_range("F57:J57","Each survey has unit SD after normalization.",bar)
    ws.merge_range("A58:J58","Change is the new weight minus the old weight in percentage points. An SD ratio above 1 means including COVID raised input volatility.",bar)
    ws.set_row(56,26)
    ws.set_row(57,25)
    ws.merge_range("A98:J98",calibration_note(),bar)
    ws.set_row(97,28)
    ws.repeat_rows(0,2)
    ws.set_portrait()
    # Excel ignores manual page breaks with fit-to-page scaling.
    ws.set_print_scale(73)
    ws.set_h_pagebreaks([50])
    ws.print_area("A1:J98")
    refs, za, xb = links.to_numpy(), z.to_numpy(), x.to_numpy()
    delta_z, delta_x = dz.to_numpy(), dx.to_numpy()
    inv_delta = f"{col(start_dx)}$4:{col(start_dx+count-1)}$4"
    inv = f"{col(start_b)}$4:{col(start_b+count-1)}$4"
    for h, p in enumerate(d.itertuples()):
        r = FIRST+h
        rng = f"{col(start_a)}{r}:{col(start_b-1)}{r}"
        bx = f"{col(start_b)}{r}:{col(start_b+count-1)}{r}"
        cell(daily,r,0,p.Index,mask=date)
        cell(daily,r,1,p.avg,f"AVERAGE({rng})",num,1)
        cell(daily,r,2,p.lei,f"SUMPRODUCT({bx},{inv})/H{r}",num,2)
        cell(daily,r,3,p.three,f"AVERAGE(B{FIRST+p.first}:B{r})",num,1)
        cell(daily,r,4,p.lei3,f"AVERAGE(C{FIRST+p.first}:C{r})",num,2)
        cell(daily,r,5,p.live,f"COUNT({rng})","0")
        cell(daily,r,6,p.updates,mask="0")
        cell(daily,r,7,p.den,f"SUMPRODUCT(--ISNUMBER({bx}),{inv})")
        vz = f"{col(start_dz)}{r}:{col(start_dx-1)}{r}"
        vx = f"{col(start_dx)}{r}:{col(start_dx+count-1)}{r}"
        cell(daily,r,8,p.az,f"AVERAGE({vz})",num,1)
        cell(daily,r,9,p.ax,f"SUMPRODUCT({vx},{inv_delta})/N{r}",num,2)
        cell(daily,r,10,p.az3,f"AVERAGE(I{FIRST+p.first}:I{r})",num,1)
        cell(daily,r,11,p.ax3,f"AVERAGE(J{FIRST+p.first}:J{r})",num,2)
        cell(daily,r,12,p.pairs,f"COUNT({vz})","0")
        cell(daily,r,13,p.change_den,f"SUMPRODUCT(--ISNUMBER({vx}),{inv_delta})")
        cell(daily,r,14,p.bbg)
        for j, row in enumerate(refs[h]):
            if np.isfinite(row):
                cell(daily,r,start_a+j,za[h,j],f"Raw!I{int(row)}")
                cell(daily,r,start_b+j,xb[h,j],f"LEI!L{int(row)}")

                cell(daily,r,start_dz+j,delta_z[h,j],f"Raw!U{int(row)}")
                cell(daily,r,start_dx+j,delta_x[h,j],f"LEI!U{int(row)}")

    setup(checks, "05    /    First-print spot checks",
          "Seven random releases and two joint-release checks. Click an agency for the original bulletin. Compare actual release dates and first values in matching units, separately.",
          ["Indicator → Raw","Reference date","Bloomberg release","Official release","Date check","Bloomberg print","Official print","Value check","Unit","Source","LEI row","Review note"],
          [36,16,16,16,14,15,14,14,18,17,13,45],{2:1,3:1,5:2,6:2})
    checks.merge_range("A4:L4","Rows 6–12 sample one record per selected series from January 2023 through September 2025 by release date. Permits use preliminary prints. Rows 13–14 test a joint release.",bar)
    checks.set_row(3,29)
    checks.set_paper(8)
    checks.fit_to_pages(1,1)
    checks.print_area("A1:L21")
    verdict = fmt(bold=True,font_color=teal,align="center",bg_color="#E2F4F0")
    alert = fmt(bold=True,font_color="#982620",bg_color="#FDE7E5")
    for i,(key,ref,day,number,agency,url,comment) in enumerate(CHECKS,FIRST):
        checks.set_row(i-1,46)
        f = frames[key]
        hits = f[f.reference.eq(pd.Timestamp(ref))]
        if len(hits) != 1:
            checks.write(i-1,0,items.at[key,"indicator"],bar)
            checks.write(i-1,4,"Missing",alert)
            checks.write(i-1,7,"Missing",alert)
            continue
        rec = hits.iloc[0]
        target = int(rec.row)
        checks.write_url(i-1,0,f"internal:Raw!A{target}",link,items.at[key,"indicator"])
        cell(checks,i,1,rec.reference,mask=date)
        serial = (rec.published-pd.Timestamp("1899-12-30")).days
        cell(checks,i,2,serial,f"Raw!C{target}",date)
        cell(checks,i,3,pd.Timestamp(day),mask=date)
        cell(checks,i,5,rec.value,f"Raw!D{target}")
        cell(checks,i,6,number)
        for j, condition, ok in [(4,f"C{i}=D{i}",rec.published==pd.Timestamp(day)),
                                 (7,f"ABS(F{i}-G{i})<0.00000001",abs(rec.value-number)<1e-8)]:
            checks.write_formula(i-1,j,f'=IF({condition},"Match","Review")',verdict,"Match" if ok else "Review")
        cell(checks,i,8,items.at[key,"unit"],mask=None)
        checks.write_url(i-1,9,url,link,agency)
        checks.write_url(i-1,10,f"internal:LEI!A{target}",link,str(target))
        cell(checks,i,11,comment,mask=None)
    checks.conditional_format("E6:H14",{"type":"text","criteria":"containing","value":"Review","format":alert})
    for i, text in enumerate([
        "Source fields    /    ACTUAL_RELEASE supplies the print. ECO_RELEASE_DT supplies the publication date. Matched means a second release-date query returned the same value.",
        "Joint    /    Several reference periods shared one release date. The release-date query checks the latest period only. The original BLS report confirms both payroll periods shown here.",
        "Scope    /    These checks cover the listed events only. Payroll levels used as denominators may be revised. The daily composite retains only the latest valid score per series.",
        "Sampling    /    Fixed seed 20261221. The random draws use the December 18, 2026 cache. The two targeted rows are outside the random sample."
    ],16):
        checks.merge_range(f"A{i}:L{i}",text,bar)
        checks.set_row(i-1,25)
    checks.write_url("A21","https://www.bls.gov/news.release/archives/empsit_06062025.htm",link,"BLS • Payroll revision")
    checks.write_url("D21","https://www.dol.gov/sites/dolgov/files/OPA/newsreleases/ui-claims/20250942.pdf",link,"DOL • Claims revision")

    def charts(sheet, changes):
        fields = ("az","ax","az3","ax3") if changes else ("avg","lei","three","lei3")
        letters = "IJKL" if changes else "BCDE"
        labels = ["Avg ΔZ","LEI-style Δ","3M ΔZ","3M LEI Δ"] if changes else ["Daily Z","Daily LEI-style","3M Z","3M LEI-style"]
        heading = "US activity acceleration" if changes else "US economic activity"
        sheet.set_paper(9)
        sheet.set_portrait()
        sheet.set_column("A:L",14)
        sheet.center_horizontally()
        sheet.merge_range("A1:L1",f"{heading}     /     36 indicators                                      {last:%d %b %Y}",title)
        sheet.set_row(0,34)
        sheet.merge_range("A2:L2","Positive values indicate improving momentum. Negative values indicate slowing momentum. Each change compares two valid scores for the same indicator." if changes else "Same release dates and active inputs. Average Z measures deviations from recent history. LEI-style retains average growth, so its zero has a different meaning.",bar)
        for j,(lbl,field,letter) in enumerate(zip(labels,fields,letters)):
            sheet.write(2,j*2,lbl,heads[1+j%2])
            cell(sheet,3,j*2+1,d[field].iat[-1],f"Comparison!{letter}{end}",num,1+j%2)
        for j, (lbl, a1,b1) in enumerate([("Daily corr.",*letters[:2]),("3M corr.",*letters[2:])]):
            sheet.write(2,8+j*2,lbl,heads[0])
            cell(sheet,3,9+j*2,d[fields[2*j]].corr(d[fields[2*j+1]]),
                 f"CORREL(Comparison!{a1}6:{a1}{end},Comparison!{b1}6:{b1}{end})")
        sheet.set_row(2,26)
        titles = ("Daily acceleration", "Acceleration   /   Trailing three-month averages") if changes else ("Daily scores", "Trailing three-month averages")
        names = ["Average ΔZ","LEI-style change"] if changes else ["Average Z","LEI-style"]
        overlay = f"3M {names[0]} vs Bloomberg US Economic Surprise Index"
        for j, (anchor,lbl) in enumerate(zip(["A4","A19","A34"],[*titles,overlay])):
            if j == 2:
                pairs = [(10 if changes else 3, d[fields[2]]), (14, d.bbg)]
                legend = [f"3M {names[0]}", f"Bloomberg US Economic Surprise  /  {raw.BENCHMARK}"]
            else:
                pairs = [((8 if changes else 1)+i,d[fields[i]]) for i in (2*j,2*j+1)]
                legend = names
            chart = book.add_chart({"type":"line"})
            first = d.index.get_loc(pairs[0][1].first_valid_index())
            dates = (d.index[first:] - pd.Timestamp("1899-12-30")).days.tolist()
            for (ix,values),name,color in zip(pairs,legend,[teal,"#4852A4" if j == 2 else orange]):
                chart.add_series({"name":name,"categories":["Comparison",FIRST+first-1,0,end-1,0],
                                  "categories_data":dates, "values":["Comparison",FIRST+first-1,ix,end-1,ix],
                                  "values_data":[None if pd.isna(v) else v for v in values.iloc[first:]],"line":{"color":color,"width":1.3}})
            if j == 2:
                chart.show_blanks_as("span")
            chart.set_title({"name":lbl,"name_font":{"size":13,"color":navy}})
            chart.set_legend({"position":"bottom"})
            chart.set_x_axis({"date_axis":True,"min":d.index[0].to_pydatetime(),"max":last.to_pydatetime(),
                              "num_format":"yyyy","major_unit":2,"major_unit_type":"years","label_position":"low"})
            limit = 0.75 if changes and j == 1 else 1.5
            chart.set_y_axis({"min":-limit,"max":limit,"major_unit":limit/3,"num_format":"0.00" if limit < 1 else "0.0","label_position":"low",
                              "major_gridlines":{"visible":True,"line":{"color":"#E3ECF0"}}})
            chart.set_chartarea({"border":{"none":True}})
            chart.set_size({"width":1160,"height":347})
            chart.show_hidden_data()
            sheet.insert_chart(anchor,chart,{"x_offset":12,"y_offset":4})
        sheet.merge_range("A49:J49","Bloomberg PX_LAST is shown as published. Lines connect available quotes. Benchmark correlation uses only dates with both values.",bar)
        sheet.write("K49","BBG corr.",heads[0])
        cell(sheet,49,11,d[fields[2]].corr(d.bbg),
             f"CORREL(Comparison!{letters[2]}6:{letters[2]}{end},Comparison!O6:O{end})")
        if changes:
            sheet.merge_range("A50:L50","Raw averages changes in signed Z. LEI-style weights changes in signed inputs by inverse SD. Both use only indicators with two valid scores.",bar)
            sheet.merge_range("A51:L51","On a joint release the latest period uses the preceding one in the bulletin. The change is held until replaced. This is a separate diagnostic and never enters the original scores.",bar)
            sheet.merge_range("A52:L52","Axes ±1.5, except the middle chart at ±0.75. All values are retained. See Comparison I–N for daily results, Raw and LEI T–V for changes, and Weights U–Y for contributions.",bar)
        else:
            sheet.merge_range("A50:L50","The charts show ±1.5 for readability. See Comparison or select Full scale in the HTML for all values. Correlations use every paired date.",bar)
            sheet.merge_range("A51:L51",calibration_note(),bar)
            sheet.set_row(50,30)
            sheet.merge_range("A52:L52","The published US LEI monthly change is one of the 36 inputs. The orange line is our weighted score before trend adjustment or chaining.",bar)
        for j, dest in enumerate([summary if changes else accel,daily,prints,lei,ws,checks]):
            sheet.write_url(52,2*j,f"internal:{dest.name}!A1",link,dest.name)
        sheet.write_url("K54",METHOD,link,"Official methodology")
        sheet.print_area("A1:L54")
    charts(summary, False)
    charts(accel, True)
    book.close()


def dashboard(path, data):
    items, frames, d, z, links, st, x, weights, dz, dx = data
    # Only store events in the drill-down. The browser looks up the last release as of a date.
    events = []
    for k, info in items.iterrows():
        f = frames[k].dropna(subset="signed").drop_duplicates("published", keep="last")
        records = [[str(r.published.date()), str(r.reference.date()), r.signed, r.directional,
                    None if pd.isna(r.dz) else r.dz, None if pd.isna(r.dx) else r.dx,
                    None if pd.isna(r.prev_ref) else str(r.prev_ref.date())]
                   for r in f.itertuples()]
        events.append([info.indicator, info.ticker, st.at[k,"rule"], st.at[k,"inv"], records])
    payload = dict(dates=d.index.strftime("%Y-%m-%d").tolist(), events=events)
    for name in ("avg","lei","three","lei3","az","ax","az3","ax3","bbg"):
        payload[name] = [None if pd.isna(a) else a for a in d[name]]
    source = Path(__file__).with_name("lei_view.html.in").read_text(encoding="utf8")
    source = source.replace("@@CALIBRATION@@", calibration_note())
    source = source.replace("@@START@@", d.index[0].strftime("%d %b %Y"))
    source = source.replace("@@THREE@@", d.three.first_valid_index().strftime("%d %b %Y"))
    source = source.replace("@@FULL@@", d.index[d.live.eq(len(items))][0].strftime("%d %b %Y"))
    page = source.replace("@@DATA@@", json.dumps(payload, allow_nan=False, separators=(",",":")))
    path.write_text(page.replace("@@METHOD@@",METHOD).replace("@@PLOT@@",get_plotlyjs()),encoding="utf8")


def main():
    data = calculate()
    with TemporaryDirectory(dir=BASE.parent) as tmp:
        files = [Path(tmp) / (BASE.name + ext) for ext in (" - Bloomberg.xlsx", ".html")]
        excel(files[0], data)
        dashboard(files[1], data)
        for file in files:
            print(file.replace(BASE.parent / file.name))
    print(data[2][["avg","lei","three","lei3","az","ax","az3","ax3","pairs"]].tail(1).to_string())


if __name__ == "__main__":
    main()
