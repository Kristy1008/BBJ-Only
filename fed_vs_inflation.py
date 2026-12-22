"""Run with Bloomberg Desktop signed in. Use --check for an offline import check."""
import sys
from datetime import date
from pathlib import Path

FED = "BENLPFED Index"      # Bloomberg Economics Fed Speak
SWAP = "USSWIT1 Curncy"    # USD zero-coupon inflation swap, 1 year
FIELD = "PX_LAST"
START = "19000101"  # Request all available history. Each series starts at its first quote.
END = date.today().strftime("%Y%m%d")
OUTPUT = Path(__file__).with_name("Fed Speak vs 1Y Inflation Swap - Full History.xlsx")


def pull():
    import blpapi
    import pandas as pd

    session = blpapi.Session()
    rows = []
    try:
        if not session.start() or not session.openService("//blp/refdata"):
            raise ConnectionError("Sign in to Bloomberg Desktop and check API access.")
        request = session.getService("//blp/refdata").createRequest("HistoricalDataRequest")
        for ticker in (FED, SWAP):
            request.append("securities", ticker)
        request.append("fields", FIELD)
        request.set("startDate", START)
        request.set("endDate", END)
        request.set("periodicitySelection", "DAILY")
        request.set("nonTradingDayFillOption", "ACTIVE_DAYS_ONLY")
        session.sendRequest(request)

        # Bloomberg may split the two histories across several responses.
        while True:
            event = session.nextEvent(30000)
            kind = event.eventType()
            if kind == blpapi.Event.TIMEOUT:
                raise TimeoutError("Bloomberg did not respond within 30 seconds.")
            if kind == blpapi.Event.REQUEST_STATUS:
                raise RuntimeError("Bloomberg request failed: " + " ".join(map(str, event)))
            if kind not in (blpapi.Event.PARTIAL_RESPONSE, blpapi.Event.RESPONSE):
                continue
            for msg in event:
                data = msg.toPy().get("securityData", {})
                if not data or data.get("securityError") or data.get("fieldExceptions"):
                    raise RuntimeError(str(msg))
                for row in data["fieldData"]:
                    if row.get(FIELD) is not None:
                        rows.append((row["date"], data["security"], row[FIELD]))
            if kind == blpapi.Event.RESPONSE:
                break
    finally:
        session.stop()

    raw = pd.DataFrame(rows, columns=["date", "security", "value"])
    if set(raw["security"]) != {FED, SWAP}:
        raise ValueError(f"Check Bloomberg coverage. Received {raw['security'].unique()}")
    # Match observations by date. No smoothing, date shift or forward fill.
    df = raw.pivot(index="date", columns="security", values="value")
    return df[[FED, SWAP]].sort_index().rename_axis("Date")


def save(df):
    import pandas as pd

    with pd.ExcelWriter(OUTPUT, engine="xlsxwriter", date_format="yyyy-mm-dd") as writer:
        df.reset_index().to_excel(writer, sheet_name="Daily", index=False, freeze_panes=(1, 1))
        book, sheet = writer.book, writer.sheets["Daily"]
        sheet.set_column("A:A", 15)
        sheet.set_column("B:B", 22, book.add_format({"num_format": "0.00"}))
        # Bloomberg quotes 1.68 for 1.68%. Keep the original number.
        sheet.set_column("C:C", 22, book.add_format({"num_format": '0.0000"%"'}))
        sheet.write("E1", f"Bloomberg   |   {FIELD}   |   Daily observations on original dates")
        chart = book.add_chart({"type": "line"})
        for col, name, color in [(1, "Fed Speak (left)", "#17365D"),
                                 (2, "1Y USD inflation swap (right)", "#1199BF")]:
            chart.add_series({"name": name, "categories": ["Daily", 1, 0, len(df), 0],
                              "values": ["Daily", 1, col, len(df), col],
                              "y2_axis": col == 2, "line": {"color": color, "width": 1.5}})
        chart.set_title({"name": "Fed Speak vs. 1-Year US Inflation Swap"})
        chart.set_x_axis({"date_axis": True, "num_format": "yyyy", "major_unit": 2,
                          "major_unit_type": "years", "label_position": "low"})
        chart.set_y_axis({"name": "Fed sentiment", "major_gridlines": {"visible": False}})
        chart.set_y2_axis({"name": "Swap rate", "num_format": '0.0"%"'})
        chart.set_legend({"position": "bottom"})
        chart.show_blanks_as("span")
        sheet.insert_chart("E3", chart, {"x_scale": 1.95, "y_scale": 1.6})


if __name__ == "__main__":
    # Print before loading any third-party modules, even if an import fails.
    print("Fed Speak | Bloomberg Desktop API v2", flush=True)
    print("Script:", Path(__file__).resolve(), flush=True)
    print("Python:", sys.executable, flush=True)
    if "--check" in sys.argv:
        from importlib import import_module
        for name in ("blpapi", "pandas", "xlsxwriter"):
            print(name, import_module(name).__file__)
        print("Offline import check passed. No Bloomberg session opened.")
        sys.exit(0)
    prices = pull()
    save(prices)
    print(prices.tail(), OUTPUT, sep="\n")
