"""Compare two base-100 release indices on the existing BBJ-Only cache. Run after pull_data.py."""
from pathlib import Path
from tempfile import TemporaryDirectory

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as col

import main as raw
import activity_index
from activity_index import GROUP_OF

BASE = raw.ROOT / "US Activity - Z vs LEI Index - Review"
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
            f"{START[:4]}–{END[:4]} sample. Rolling Z and the daily indices include those releases.")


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
    # Estimate the bounds from the same unmodified transformed inputs used for weights.
    center = x[fit].mean()
    lower, upper = center - activity_index.CAP * sigma, center + activity_index.CAP * sigma
    f["bounded"] = x.clip(lower, upper)
    f["directional"] = info.sign * f.bounded
    return dict(rule=rule, center=center, lower=lower, upper=upper, n=fit.sum(), start=f.reference[fit].min(), end=f.reference[fit].max(),
                mean=v[fit].mean(), sd=v[fit].std(), sigma=sigma, inv=1/sigma, sigma_full=sigma_full)


def calculate():
    items, frames, dates = raw.calculate()
    stats = {k: lei_input(k, info, frames[k]) for k, info in items.iterrows()}
    st = pd.DataFrame.from_dict(stats, orient="index")
    model = activity_index.build(items, frames, dates, st)
    return items, frames, st, model, raw.load_benchmark(dates)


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
     "https://www.bls.gov/news.release/archives/empsit_12162025.htm", "Joint release, total nonfarm row. October and November both contribute on December 16."),
    ("payroll_change","2025-11-30","2025-12-16",64,"BLS",
     "https://www.bls.gov/news.release/archives/empsit_12162025.htm", "Both October and November enter the December 16 index"),
]


def excel(path, data):
    items, frames, st, model, benchmark = data
    book = xlsxwriter.Workbook(path, {"strings_to_urls": False})
    summary, daily, lei_index, changes, acceleration, log, prints, lei, ws, checks = [
        book.add_worksheet(n) for n in ("Summary", "Z Calculation", "LEI Calculation", activity_index.CHANGE_TAB, "Acceleration", "Release Log",
                                         "Raw", "LEI", "Weights", "Spot Checks")]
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
        sh.fit_to_pages(1, 1 if sh in (summary, changes, ws) else 0)
        sh.set_default_row(18)

    def setup(sh, text, note, columns, widths, colors):
        sh.merge_range("A1:H1", text, title)
        sh.set_row(0, 33)
        sh.merge_range("A2:H2", note, bar)
        sh.set_row(1, 35)
        for j, dest in enumerate(book.worksheets()):
            sh.write_url(2, j, f"internal:'{dest.name}'!A1", link, {"Z Calculation":"Z Calc", "LEI Calculation":"LEI Calc", activity_index.CHANGE_TAB:"3M Change", "Acceleration":"Accel.", "Release Log":"Log", "Spot Checks":"Checks"}.get(dest.name, dest.name))
        sh.freeze_panes(FIRST-1, 1)
        sh.repeat_rows(0, FIRST-2)
        sh.set_row(FIRST-2, 50)
        for j, (name, wid) in enumerate(checked_zip(columns, widths)):
            sh.set_column(j,j,wid)
            sh.write(FIRST-2,j,name,heads[colors.get(j,0)])

    setup(ws, "LEI-style   /   Fixed weights and input volatility",
          "D and U use untrimmed calibration inputs. V and W bound each release before weighting. F is the full weight before the weekly adjustment.",
          ["Indicator","Sign","LEI-style treatment","SD of input","Inverse SD","Full weight","Within group","Group weight",
           "Group","Frequency","Fit count","Survey mean","Survey SD","Fit start","Fit end",
           "Bloomberg ticker","Z treatment","Payroll denominator","Latest print date","Print unit","Fit input mean","Lower bound","Upper bound"],
          [37,10,28,14,14,15,15,16,40,16,12,14,14,16,16,22,21,22,16,18,16,16,16],{5:2,6:2,7:2,16:1})
    ws.set_paper(8)
    ws.write_url("A4","internal:Weights!A51",link,"COVID weight comparison  ↓")
    ws.merge_range("B4:J4","Rows 51–97 compare fixed LEI-style weights and input volatility with and without the excluded period.",bar)
    setup(prints, "02    /    Raw     •     Rolling Z by release",
          "J shows the original Z. I applies the sign and the ±3 cap. The rolling mean and SD use only earlier releases, without clipping the historical inputs.",
          ["Indicator","Reference date","Actual release","First print","Prior basis","Raw input","Rolling mean","Rolling SD","Capped signed Z","Raw Z before sign","Sign","Prior inputs",
           "Raw treatment","Bloomberg match","Stage","Prior source","Print unit","Bloomberg ticker","Prior reference"],
          [36,16,16,15,15,15,15,15,15,15,10,12,18,15,13,24,16,22,16],
          {j:1 for j in (5,6,7,8,9)})
    setup(lei, "03    /    LEI-style     •     Transformed inputs and inverse volatility",
          "J is the original input. T–V show its fixed mean and bounds. Y caps J at the mean ±3 SD. L applies the sign. O retains the original fit sample for weights.",
          ["Indicator","Reference date","Actual release","First print","Prior basis","Last 4w","Prior 4w","Survey mean","Survey SD","Original LEI input","Sign","Capped signed input",
           "Input SD","Inverse SD","Fit input","Fit print","LEI-style treatment","Print unit","Bloomberg ticker"],
          [36,16,16,15,15,14,14,14,14,15,10,15,14,14,14,14,28,16,22],
          {j:2 for j in (9,11,12,13)})
    for sh, dest, color in [(prints,lei,1),(lei,prints,2)]:
        sh.set_tab_color([navy,teal,orange][color])
        sh.set_default_row(28)
        sh.set_row(2,28)
        sh.set_row(3,20)
        sh.write_url("A4",f"internal:{dest.name}!A6",link,f"Open {dest.name} calculations")
        sh.merge_range("B4:H4","Use Release Log for contributions by date. Keep the original row order.",bar)
        sh.autofilter(4,0,sum(map(len,frames.values()))+FIRST-2,18 if sh == prints else 25)
        sh.print_area(f"A1:{'L' if sh == prints else 'N'}{sum(map(len,frames.values()))+FIRST-1}")
        sh.set_paper(8)
    for j, label in enumerate(["Fit input mean","Lower bound","Upper bound","Fit input incl. COVID",
                               "Survey print incl. COVID","Capped input before sign","Index release date"],19):
        lei.write(4,j,label,heads[0])
        lei.set_column(j,j,18)
    lei.write_comment("Z5","Actual release date for each period in the shared index sample. Warm-up and excluded rows stay blank.")
    eligible_rows = set(model["events"].row)
    for pos, (k, info) in enumerate(items.iterrows()):
        f, stat, i = frames[k], st.loc[k], FIRST + pos
        a, b = int(f.row.iloc[0]), int(f.row.iloc[-1])
        target = int(f.loc[f.signed.notna(), "row"].iat[-1])
        ws.set_row(i-1, 29)
        ws.write_url(i-1,0,f"internal:Raw!A{target}",link,info.indicator)
        cell(ws,i,1,info.sign,mask="+0;-0")
        ws.write_url(i-1,2,f"internal:LEI!A{target}",fmt(text_wrap=True,underline=1,font_color=orange,indent=1),stat.rule)
        cell(ws,i,3,stat.sigma,f"STDEV(LEI!O{a}:O{b})")
        cell(ws,i,4,stat.inv,f"1/D{i}")
        cell(ws,i,20,stat.center,f"AVERAGE(LEI!O{a}:O{b})")
        cell(ws,i,21,stat.lower,f"U{i}-'Z Calculation'!$D$4*D{i}")
        cell(ws,i,22,stat.upper,f"U{i}+'Z Calculation'!$D$4*D{i}")
        group = GROUP_OF[k]
        cell(ws,i,5,stat.inv/st.inv.sum(),f"E{i}/SUM(E$6:E$41)",pct,2)
        cell(ws,i,6,model["lei"]["within"][k],f"F{i}/H{i}",pct,2)
        cell(ws,i,7,model["lei"]["weights"][group],f"SUMIF(I$6:I$41,I{i},F$6:F$41)",pct,2)
        cell(ws,i,8,group,mask=None)
        cell(ws,i,9,info.frequency,mask=None)
        cell(ws,i,10,stat.n,f"COUNT(LEI!O{a}:O{b})","0")
        survey = stat.rule == "Standardized survey level"
        if survey:
            cell(ws,i,11,stat["mean"],f"AVERAGE(LEI!P{a}:P{b})")
            cell(ws,i,12,stat.sd,f"STDEV(LEI!P{a}:P{b})")
        for j, val in enumerate([stat.start,stat.end,info.ticker,info["transform"],
                                 f.level_ticker.iat[0],f.published.iloc[target-a],info.unit],13):
            cell(ws,i,j,val,mask=date if j in (13,14,18) else None)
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
            cell(prints,r,8,row.signed,f"MAX(-'Z Calculation'!$D$4,MIN('Z Calculation'!$D$4,J{r}*K{r}))",num,1)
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
            cell(lei,r,19,stat.center,f"Weights!U{i}")
            cell(lei,r,20,stat.lower,f"Weights!V{i}")
            cell(lei,r,21,stat.upper,f"Weights!W{i}")
            cell(lei,r,24,row.bounded,f"MAX(U{r},MIN(V{r},J{r}))",num,2)
            cell(lei,r,11,row.directional,f"Y{r}*K{r}",num,2)
            if r in eligible_rows:
                serial = (row.published - pd.Timestamp("1899-12-30")).days
                cell(lei,r,25,serial,f'IF(ISNUMBER(L{r}),C{r},"")',date)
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
    ws.write("A42","Full basket",heads[0])
    cell(ws,42,5,1,"SUM(F6:F41)",pct,2)
    for i, text in enumerate([
        calibration_note(),
        "Levels use symmetric growth. A reported monthly change p in percent becomes 200p / (200 + p). The 10 survey levels use their fixed mean and SD. Weekly claims compare two four-week means.",
        "Payrolls use the first change divided by prior employment plus half the change. Revised BLS levels supply the denominators, including private payrolls as an ADP proxy.",
        "A same-day prior can supply the permit growth base. The published LEI monthly change is one input in both baskets. LEI-style compounds after capping each input at its fit mean ±3 SD.",
        "Z uses the previous 60 monthly or 260 weekly inputs. Both methods include each valid period in a joint bulletin once. Quiet days preserve index levels."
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
        "Scope    /    These checks cover the listed events only. Payroll levels used as denominators may be revised. Each series contributes once per release date.",
        "Sampling    /    Fixed seed 20261221. The random draws use the December 18, 2026 cache. The two targeted rows are outside the random sample."
    ],16):
        checks.merge_range(f"A{i}:L{i}",text,bar)
        checks.set_row(i-1,25)
    checks.write_url("A21","https://www.bls.gov/news.release/archives/empsit_06062025.htm",link,"BLS • Payroll revision")
    checks.write_url("D21","https://www.dol.gov/sites/dolgov/files/OPA/newsreleases/ui-claims/20250942.pdf",link,"DOL • Claims revision")

    activity_index.write_report(book, model, items, benchmark)
    book.close()


def main():
    data = calculate()
    output = BASE.with_suffix(".xlsx")
    with TemporaryDirectory(dir=BASE.parent) as tmp:
        file = Path(tmp) / output.name
        excel(file, data)
        print(activity_index.publish(file, output))
    activity_index.report_latest(data[3])


if __name__ == "__main__":
    main()
