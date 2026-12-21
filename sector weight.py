"""Run with Bloomberg Desktop signed in to export the latest S&P 500 sector weights."""
from pathlib import Path

import blpapi
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

SECTORS = {
    "S5INFT Index": "Information Technology",
    "S5COND Index": "Consumer Discretionary",
    "S5CONS Index": "Consumer Staples",
    "S5ENRS Index": "Energy",
    "S5FINL Index": "Financials",
    "S5HLTH Index": "Health Care",
    "S5INDU Index": "Industrials",
    "S5MATR Index": "Materials",
    "S5RLST Index": "Real Estate",
    "S5TELS Index": "Communication Services",
    "S5UTIL Index": "Utilities",
}


def get_weights():
    session = blpapi.Session()
    weights = {}
    try:
        if not session.start() or not session.openService("//blp/refdata"):
            raise ConnectionError("Sign in to Bloomberg Desktop and check API access.")
        request = session.getService("//blp/refdata").createRequest("ReferenceDataRequest")
        for ticker in SECTORS:
            request.append("securities", ticker)
        request.append("fields", "INDX_WEIGHT")
        session.sendRequest(request)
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
                for row in reply["securityData"]:
                    value = row.get("fieldData", {}).get("INDX_WEIGHT")
                    if value is None or not 0 < value < 100:
                        raise ValueError(f"Invalid INDX_WEIGHT for {row['security']}: {value}")
                    weights[SECTORS[row["security"]]] = value / 100
            if event.eventType() == blpapi.Event.RESPONSE:
                break
    finally:
        session.stop()
    if len(weights) != 11 or abs(sum(weights.values()) - 1) > 0.001:
        raise ValueError(f"Check Bloomberg data: {len(weights)} sectors, total {sum(weights.values()):.4%}")
    return weights


def main():
    weights = get_weights()
    book = Workbook()
    sheet = book.active
    sheet.title = "Sector Weights"
    sheet.append(["Sector Name", "S&P 500 Weight"])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="15354B")
    for name in sorted(weights, key=weights.get, reverse=True):
        sheet.append([name, weights[name]])
        sheet.cell(sheet.max_row, 2).number_format = "0.00%"
    sheet.column_dimensions["A"].width = 30
    sheet.column_dimensions["B"].width = 21
    output = Path(__file__).with_name("S&P 500 Sector Weights.xlsx")
    book.save(output)
    print(f"Saved {output}")


if __name__ == "__main__":
    main()
