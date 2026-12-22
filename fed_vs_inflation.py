"""Download two daily Bloomberg series and draw one Excel chart."""
from datetime import date
from pathlib import Path

import pandas as pd
import xbbg  # Tested with xbbg 1.9.0
from xbbg import blp

FED = "BENLPFED Index"      # Bloomberg Economics Fed Speak
SWAP = "USSWIT1 Curncy"    # USD zero-coupon inflation swap, 1 year
FIELD = "PX_LAST"
START = "19000101"  # Request all available history. Each series starts at its first quote.
END = date.today().strftime("%Y%m%d")
OUTPUT = Path(__file__).with_name("Fed Speak vs 1Y Inflation Swap - Full History.xlsx")


def pull():
    xbbg.configure(key_column="security")
    raw = blp.bdh([FED, SWAP], FIELD, start_date=START, end_date=END, backend="pandas")
    if set(raw["security"]) != {FED, SWAP} or not raw["field"].eq(FIELD).all():
        raise ValueError("Check Bloomberg tickers, field and permissions.")
    # Match observations by date. No smoothing, date shift or forward fill.
    df = raw.pivot(index="date", columns="security", values="value")
    return df[[FED, SWAP]].sort_index().rename_axis("Date")


def save(df):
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
    prices = pull()
    save(prices)
    print(prices.tail(), OUTPUT, sep="\n")
