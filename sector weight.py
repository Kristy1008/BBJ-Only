"""Export current S&P 500 Equal Weight sector weights with Bloomberg Desktop signed in."""
from collections import defaultdict
from math import isclose
from pathlib import Path

import blpapi
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

INDEX_NAME = "SPW Index"  # S&P 500 Equal Weight. Use "SPX Index" for market-cap weights.
LABEL = {"SPW Index": "S&P 500 Equal Weight", "SPX Index": "S&P 500"}

# S&P U.S. Indices Methodology, Bloomberg price index tickers by GICS sector.
SECTORS = [
    "Energy", "Materials", "Industrials", "Consumer Discretionary", "Consumer Staples",
    "Health Care", "Financials", "Information Technology", "Communication Services",
    "Utilities", "Real Estate",
]
TICKERS = {
    "SPW Index": "S10 S15 S20 S25 S30 S35 S40 S45 S50 S55 SPXEREUP",
    "SPX Index": "S5ENRS S5MATR S5INDU S5COND S5CONS S5HLTH S5FINL S5INFT S5TELS S5UTIL S5RLST",
}


def reference(session, securities, field):
    request = session.getService("//blp/refdata").createRequest("ReferenceDataRequest")
    for ticker in securities:
        request.append("securities", ticker)
    request.append("fields", field)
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
            for row in reply["securityData"]:
                result[row["security"]] = row.get("fieldData", {}).get(field)
        if event.eventType() == blpapi.Event.RESPONSE:
            return result


def valid(weights):
    return (len(weights) == 11 and all(w is not None and 0 < w < 1 for w in weights.values())
            and isclose(sum(weights.values()), 1, abs_tol=0.001))


def get_weights(index):
    session = blpapi.Session()
    try:
        if not session.start() or not session.openService("//blp/refdata"):
            raise ConnectionError("Sign in to Bloomberg Desktop and check API access.")
        # Retain drift since rebalancing and Bloomberg's allocation across share classes.
        members = reference(session, [index], "INDX_MWEIGHT").get(index) or []
        if members and all((m.get("Percentage Weight") or 0) > 0 for m in members):
            names = [m["Member Ticker and Exchange Code"] + " Equity" for m in members]
            sectors = reference(session, names, "GICS_SECTOR_NAME")
            if all(sectors.get(name) for name in names):
                weights = defaultdict(float)
                for name, member in zip(names, members):
                    weights[sectors[name]] += member["Percentage Weight"] / 100
                if valid(weights):
                    print(f"{index} | INDX_MWEIGHT by GICS sector")
                    return weights

        # Some accounts only have weights on the corresponding sector indices.
        tickers = [t + " Index" for t in TICKERS[index].split()]
        data = reference(session, tickers, "INDX_WEIGHT")
        weights = {sector: (data.get(t) or 0) / 100 for sector, t in zip(SECTORS, tickers)}
        if not valid(weights):
            raise ValueError(f"{index} weights unavailable or incomplete. Check Bloomberg access to "
                             f"INDX_MWEIGHT and sector INDX_WEIGHT. Total: {sum(weights.values()):.4%}")
        print(f"{index} | Sector INDX_WEIGHT")
        return weights
    finally:
        session.stop()


def main():
    label = LABEL[INDEX_NAME]
    weights = get_weights(INDEX_NAME)
    book = Workbook()
    sheet = book.active
    sheet.title = "Sector Weights"
    sheet.append(["Sector Name", f"Weight in {label} Index"])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="15354B")
    for name in sorted(weights, key=weights.get, reverse=True):
        sheet.append([name, weights[name]])
        sheet.cell(sheet.max_row, 2).number_format = "0.00%"
    sheet.column_dimensions["A"].width = 30
    sheet.column_dimensions["B"].width = 40
    output = Path(__file__).with_name(f"{label} Sector Weights.xlsx")
    book.save(output)
    print(f"Saved {output}")


if __name__ == "__main__":
    main()
