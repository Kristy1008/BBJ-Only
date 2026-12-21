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

INPUT_FILE = r""  # Example: r"C:\Research\Stocks.xlsx". Leave blank to try three US stocks.


def example_file():
    path = Path(__file__).with_name("Example Tickers.xlsx")
    if not path.exists():
        book = Workbook()
        for ticker in ("Ticker", "AAPL US Equity", "MSFT US Equity", "NVDA US Equity"):
            book.active.append([ticker])
        book.active.column_dimensions["A"].width = 24
        book.save(path)
    print(f"Using example input: {path}")
    return path


def read_tickers(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        values = book.worksheets[0].iter_rows(max_col=1, values_only=True)
        names = [str(v).strip() for (v,) in values if v is not None and str(v).strip()]
    finally:
        book.close()
    if names and names[0].lower() in {"ticker", "tickers", "symbol", "bloomberg ticker", "bbg ticker"}:
        names.pop(0)
    if not names:
        raise ValueError("No tickers in column A of the first worksheet.")
    return names


def security(name):
    code = " ".join(name.upper().split())
    if code.endswith(" EQUITY"):
        return code[:-7] + " Equity"
    return code + (" Equity" if " " in code else " US Equity")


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


def fetch(tickers):
    end = date.today() - timedelta(days=1)
    session = blpapi.Session()
    result = {}
    try:
        if not session.start() or not session.openService("//blp/refdata"):
            raise ConnectionError("Sign in to Bloomberg Desktop and check Desktop API access.")
        service = session.getService("//blp/refdata")
        for start in range(0, len(tickers), 50):
            batch = tickers[start:start + 50]
            req = service.createRequest("HistoricalDataRequest")
            for ticker in batch:
                req.append("securities", ticker)
            for field in ("TURNOVER", "EQY_WEIGHTED_AVG_PX", "VOLUME"):
                req.append("fields", field)
            req.set("currency", "USD")
            req.set("startDate", (end - timedelta(days=89)).strftime("%Y%m%d"))
            req.set("endDate", end.strftime("%Y%m%d"))
            req.set("periodicitySelection", "DAILY")
            req.set("nonTradingDayFillOption", "ACTIVE_DAYS_ONLY")
            session.sendRequest(req)
            history = {ticker: [] for ticker in batch}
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
                    ticker = data.get("security")
                    if ticker not in history:
                        index = data.get("sequenceNumber", -1)
                        if not 0 <= index < len(batch):
                            raise ValueError("Cannot match Bloomberg response to an input ticker.")
                        ticker = batch[index]
                    if data.get("securityError"):
                        print(ticker, data["securityError"].get("message", "Security error"))
                    history[ticker].extend(data.get("fieldData", []))
                if event.eventType() == blpapi.Event.RESPONSE:
                    break
            for ticker, rows in history.items():
                result[ticker] = dollar_adv(rows)
                if result[ticker] is None:
                    print(f"{ticker}: check ticker, permissions or missing trading history.")
    finally:
        session.stop()
    return result


def main(path):
    path = Path(path).expanduser().resolve()
    output = path.with_name("V4 ADV.xlsx")
    if output == path:
        raise ValueError("Rename the input workbook to avoid overwriting it.")
    names = read_tickers(path)
    values = fetch(list(dict.fromkeys(map(security, names))))
    book = Workbook()
    sheet = book.active
    sheet.title = "ADV"
    sheet.append(["Ticker", "30-Day ADV (USD)"])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="15354B")
    sheet["B1"].comment = Comment("Mean daily USD turnover over the last 30 trading dates through yesterday. Missing turnover uses daily VWAP × shares traded.", "Research")
    for name in names:
        value = values[security(name)]
        sheet.append([name, value if value is not None else "N/A"])
        sheet.cell(sheet.max_row, 1).data_type = "s"
        sheet.cell(sheet.max_row, 2).number_format = '"$"#,##0.00'
    sheet.column_dimensions["A"].width = 26
    sheet.column_dimensions["B"].width = 28
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    book.save(output)
    print(f"Saved {output}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE or example_file())
