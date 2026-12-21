"""Run with Bloomberg Desktop open. Output has one row per GICS sector."""
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from math import isclose, isfinite
from pathlib import Path
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import blpapi
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill

INDEX_NAME = "SPW Index"  # SPW = equal weight, SPX = market-cap weight
LABEL = {"SPW Index": "S&P 500 Equal Weight", "SPX Index": "S&P 500"}
# GICS code, output label, market-cap sector ticker (SPX only).
SECTORS = [
    (50, "Comm Svcs", "S5TELS"), (25, "Cons Disc", "S5COND"),
    (30, "Cons Staples", "S5CONS"), (10, "Energy", "S5ENRS"),
    (40, "Financials", "S5FINL"), (35, "Health Care", "S5HLTH"),
    (20, "Industrials", "S5INDU"), (15, "Materials", "S5MATR"),
    (45, "Technology", "S5INFT"), (55, "Utilities", "S5UTIL"),
    (60, "Real Estate", "S5RLST"),
]


def fetch(session, securities, fields, day=None):
    kind = "HistoricalDataRequest" if day else "ReferenceDataRequest"
    request = session.getService("//blp/refdata").createRequest(kind)
    for ticker in securities:
        request.append("securities", ticker)
    for field in fields:
        request.append("fields", field)
    if day:
        for key in ("startDate", "endDate"):
            request.set(key, day.strftime("%Y%m%d"))
        request.set("adjustmentFollowDPDF", False)
        request.set("adjustmentSplit", True)
        request.set("adjustmentAbnormal", True)
        request.set("adjustmentNormal", False)
    session.sendRequest(request)
    result = {}
    while True:
        event = session.nextEvent(30000)
        if event.eventType() == blpapi.Event.TIMEOUT:
            raise TimeoutError("Bloomberg request timed out.")
        if event.eventType() not in (blpapi.Event.PARTIAL_RESPONSE, blpapi.Event.RESPONSE):
            continue
        for msg in event:
            reply = msg.toPy()
            if reply.get("responseError"):
                raise RuntimeError(reply["responseError"])
            rows = reply["securityData"]
            for row in ([rows] if day else rows):
                name = row["security"]
                data = row.get("fieldData", [])
                if row.get("securityError") or not data:
                    raise ValueError(f"No Bloomberg data for {name} {day or ''}: {row.get('securityError', '')}")
                if day and data[0]["date"] != day:
                    raise ValueError(f"Unexpected reference date for {name}")
                result[name] = data[0] if day else data
        if event.eventType() == blpapi.Event.RESPONSE:
            return result


def reference_day(today):
    # S&P U.S. Indices Methodology, Equal Weight U.S. Indices. Use the Wednesday
    # before the second Friday once the third Friday's rebalance has taken effect.
    for month in (12, 9, 6, 3):
        first = today.replace(month=month, day=1)
        third_friday = first + timedelta(days=14 + (4 - first.weekday()) % 7)
        if today > third_friday:
            return third_friday - timedelta(days=9)
    return reference_day(today.replace(year=today.year - 1, month=12, day=31))


def positive(value):
    return value is not None and isfinite(value) and value > 0


def equal_weight(session):
    fields = fetch(session, [INDEX_NAME], ["INDX_MEMBERS", "INDX_MWEIGHT"])[INDEX_NAME]
    key = "Member Ticker and Exchange Code"
    names = [r[key] + " Equity" for r in fields["INDX_MEMBERS"]]
    direct = {r[key] + " Equity": r.get("Percentage Weight") for r in fields.get("INDX_MWEIGHT", [])}
    if len(names) != len(set(names)) or len(names) < 500:
        raise ValueError("Incomplete or duplicate SPW membership.")
    weights = defaultdict(float)
    if direct.keys() == set(names) and all(positive(w) for w in direct.values()):
        rows = fetch(session, names, ["GICS_SECTOR"])
        for name in names:
            weights[int(rows[name]["GICS_SECTOR"])] += direct[name] / 100
        return weights, "Bloomberg SPW Index member weights grouped by GICS sector."

    # Bloomberg can return a placeholder for all member weights. Sector-index
    # INDX_WEIGHT is 100% for each standalone equal-weight index and cannot be used.
    rows = fetch(session, names, ["GICS_SECTOR", "ID_BB_GLOBAL_COMPANY", "PX_LAST", "EQY_FLOAT"])
    try:
        eastern = ZoneInfo("America/New_York")
    except ZoneInfoNotFoundError:  # Windows installations without the tzdata package.
        eastern = timezone(timedelta(hours=-5))
    day = reference_day(datetime.now(eastern).date())
    prices = fetch(session, names, ["PX_LAST"], day)
    companies = defaultdict(list)
    for name in names:
        company = rows[name].get("ID_BB_GLOBAL_COMPANY")
        if not company or not positive(rows[name].get("PX_LAST")) or not positive(prices[name].get("PX_LAST")):
            raise ValueError(f"Missing company or price for {name} on {day} or today.")
        companies[company].append(name)
    if len(companies) != 500:
        raise ValueError(f"Expected 500 SPW companies, received {len(companies)}. Check index membership.")
    for classes in companies.values():
        # Each company starts at one unit. Split it by reference float value across share classes.
        base = current = 0.0
        codes = {int(rows[name]["GICS_SECTOR"]) for name in classes}
        if len(codes) != 1:
            raise ValueError(f"Conflicting GICS classifications for {classes}")
        for name in classes:
            shares = rows[name].get("EQY_FLOAT") if len(classes) > 1 else 1
            if not positive(shares):
                raise ValueError(f"Missing share class float for {name}")
            base += shares * prices[name]["PX_LAST"]
            current += shares * rows[name]["PX_LAST"]
        weights[codes.pop()] += current / base
    total = sum(weights.values())
    note = (f"Estimated from {len(names)} Bloomberg SPW securities across 500 companies. "
            f"Equal company weights at {day} adjusted for price moves through the latest quote. "
            "Uses current members and current float for multiple share classes. "
            "Intra-quarter replacements and float changes can cause differences from official weights.")
    return {k: v / total for k, v in weights.items()}, note


def get_weights():
    session = blpapi.Session()
    try:
        if not session.start() or not session.openService("//blp/refdata"):
            raise ConnectionError("Sign in to Bloomberg Desktop and check API access.")
        if INDEX_NAME == "SPW Index":
            return equal_weight(session)
        tickers = [t + " Index" for _, _, t in SECTORS]
        data = fetch(session, tickers, ["INDX_WEIGHT"])
        return {code: data[t + " Index"]["INDX_WEIGHT"] / 100 for code, _, t in SECTORS}, "Bloomberg SPX sector weights."
    finally:
        session.stop()


def main():
    label = LABEL[INDEX_NAME]
    weights, note = get_weights()
    if (set(weights) != {code for code, _, _ in SECTORS} or not all(map(positive, weights.values()))
            or not isclose(sum(weights.values()), 1, abs_tol=0.001)):
        raise ValueError("Bloomberg data failed the 11-sector or 100% weight check.")
    book = Workbook()
    sheet = book.active
    sheet.title = "Sector Weights"
    header = f"Weight in {label} Index" + (" (est.)" if note.startswith("Estimated") else "")
    sheet.append(["Sectors", header])
    sheet["B1"].comment = Comment(note, "Research", width=380, height=120)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="15354B")
    for code, name, _ in SECTORS:
        sheet.append([name, weights[code]])
        sheet.cell(sheet.max_row, 2).number_format = "0.00%"
    sheet.column_dimensions["A"].width = 20
    sheet.column_dimensions["B"].width = 47
    output = Path(__file__).with_name(f"{label} Sector Weights.xlsx")
    book.save(output)
    print(note)
    print(f"Saved {output}")


if __name__ == "__main__":
    main()
