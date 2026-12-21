"""Run with Bloomberg Desktop signed in. Set INPUT_FILE or pass the Excel path on the command line."""
import math
import sys
from datetime import date, timedelta
from pathlib import Path
from statistics import mean
from time import monotonic

import blpapi
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill

INPUT_FILE = r""  # Paste the full workbook path here, e.g. r"C:\Research\Stocks.xlsx"


def read_sedols(path):
    book = load_workbook(path, read_only=True, data_only=True)
    codes = []
    try:
        for (value,) in book.worksheets[0].iter_rows(max_col=1, values_only=True):
            if value is None:
                continue
            if isinstance(value, float) and value.is_integer():
                value = int(value)
            code = str(value).strip().upper()
            if not code or (not codes and code.replace("_", " ") in
                            {"SEDOL", "CEDOL", "SEDOLS", "SEDOL CODE", "SEDOL ID", "ID SEDOL1", "SEDOL1"}):
                continue
            # Excel drops leading zeros when SEDOLs are stored as numbers.
            codes.append(code.zfill(7) if code.isdigit() else code)
    finally:
        book.close()
    if not codes:
        raise ValueError("No SEDOLs in column A of the first worksheet.")
    return codes


def dollar_adv(rows):
    # Use reported turnover, or daily VWAP times shares when turnover is unavailable.
    days = {row["date"]: row for row in rows}
    if len(days) < 30:
        return None
    amounts = []
    for day in sorted(days)[-30:]:
        row = days[day]
        value = row.get("TURNOVER")
        if value is None:
            volume, vwap = row.get("VOLUME"), row.get("EQY_WEIGHTED_AVG_PX")
            if volume is None or (volume != 0 and vwap is None):
                return None
            value = 0 if volume == 0 else vwap * volume
        if not math.isfinite(value) or value < 0:
            return None
        amounts.append(value)
    return mean(amounts)


def fetch_tickers(session, service, batch):
    req = service.createRequest("ReferenceDataRequest")
    for security in batch:
        req.append("securities", security)
    req.append("fields", "TICKER")
    session.sendRequest(req)
    tickers = {}
    deadline = monotonic() + 60
    while monotonic() < deadline:
        event = session.nextEvent(1000)
        if event.eventType() not in (blpapi.Event.PARTIAL_RESPONSE, blpapi.Event.RESPONSE):
            continue
        for msg in event:
            reply = msg.toPy()
            if reply.get("responseError"):
                raise RuntimeError(reply["responseError"])
            for data in reply["securityData"]:
                security = data.get("security")
                if security not in batch:
                    index = data.get("sequenceNumber", -1)
                    if not 0 <= index < len(batch):
                        raise ValueError("Cannot match Bloomberg ticker to a SEDOL.")
                    security = batch[index]
                ticker = data.get("fieldData", {}).get("TICKER")
                if ticker:
                    tickers[security] = str(ticker).strip()
        if event.eventType() == blpapi.Event.RESPONSE:
            return tickers
    raise TimeoutError("Bloomberg ticker request timed out.")


def fetch(securities):
    end = date.today() - timedelta(days=1)
    session = blpapi.Session()
    result = {}
    try:
        if not session.start() or not session.openService("//blp/refdata"):
            raise ConnectionError("Sign in to Bloomberg Desktop and check Desktop API access.")
        service = session.getService("//blp/refdata")
        for start in range(0, len(securities), 50):
            batch = securities[start:start + 50]
            req = service.createRequest("HistoricalDataRequest")
            for security in batch:
                req.append("securities", security)
            for field in ("TURNOVER", "EQY_WEIGHTED_AVG_PX", "VOLUME"):
                req.append("fields", field)
            req.set("currency", "USD")
            req.set("startDate", (end - timedelta(days=89)).strftime("%Y%m%d"))
            req.set("endDate", end.strftime("%Y%m%d"))
            req.set("periodicitySelection", "DAILY")
            req.set("nonTradingDayFillOption", "ACTIVE_DAYS_ONLY")
            session.sendRequest(req)
            history = {security: [] for security in batch}
            deadline = monotonic() + 120
            while True:
                if monotonic() > deadline:
                    raise TimeoutError("Bloomberg historical request timed out.")
                event = session.nextEvent(1000)
                if event.eventType() not in (blpapi.Event.PARTIAL_RESPONSE, blpapi.Event.RESPONSE):
                    continue
                for msg in event:
                    reply = msg.toPy()
                    if reply.get("responseError"):
                        raise RuntimeError(reply["responseError"])
                    data = reply["securityData"]
                    security = data.get("security")
                    if security not in history:
                        index = data.get("sequenceNumber", -1)
                        if not 0 <= index < len(batch):
                            raise ValueError("Cannot match Bloomberg response to an input security.")
                        security = batch[index]
                    if data.get("securityError"):
                        print(security, data["securityError"].get("message", "Security error"))
                    history[security].extend(data.get("fieldData", []))
                if event.eventType() == blpapi.Event.RESPONSE:
                    break
            tickers = fetch_tickers(session, service, batch)
            for security, rows in history.items():
                adv = dollar_adv(rows)
                result[security] = (adv, tickers.get(security, "N/A"))
                if adv is None:
                    print(f"{security}: check security, permissions or missing trading history.")
    finally:
        session.stop()
    return result


def main(path):
    if not str(path).strip():
        raise SystemExit("Set INPUT_FILE to the full Excel path or pass it on the command line.")
    path = Path(str(path).strip().strip('"')).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Input workbook not found: {path}")
    output = path.with_name("V4 ADV.xlsx")
    if output == path:
        raise ValueError("Rename the input workbook to avoid overwriting it.")
    codes = read_sedols(path)
    identifiers = {code: "/sedol1/" + code for code in codes
                   if len(code) == 7 and code.isascii() and code.isalnum()}
    if not identifiers:
        raise ValueError("Expected seven-character SEDOLs in column A.")
    values = fetch(list(identifiers.values()))
    book = Workbook()
    sheet = book.active
    sheet.title = "ADV"
    sheet.append(["SEDOL", "30-Day ADV (USD)", "Ticker"])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="15354B")
    sheet["B1"].comment = Comment("Mean daily USD turnover over the last 30 trading dates through yesterday. Missing turnover uses daily VWAP × shares traded.", "Research")
    for code in codes:
        value, ticker = values.get(identifiers.get(code), (None, "N/A"))
        sheet.append([code, value if value is not None else "N/A", ticker])
        sheet.cell(sheet.max_row, 1).data_type = "s"
        sheet.cell(sheet.max_row, 3).data_type = "s"
        sheet.cell(sheet.max_row, 2).number_format = '"$"#,##0.00'
    sheet.column_dimensions["A"].width = 26
    sheet.column_dimensions["B"].width = 28
    sheet.column_dimensions["C"].width = 18
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    book.save(output)
    print(f"Saved {output}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE)
