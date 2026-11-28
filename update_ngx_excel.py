"""
update_ngx_excel.py
Adds today's NGX prices to the DATA table of your workbook by driving real Excel
(so formulas, pivots, slicers and charts are all kept), refreshes the pivots, saves.

WORKBOOK below is your MAIN file. Keep a dated backup copy before running.
Needs:  pip install pywin32 requests pandas
Excel desktop must be installed. Close the workbook in Excel before running.
"""
import datetime
import sys

import pandas as pd
import requests
import win32com.client as win32

# ---------------- EDIT THESE ----------------
WORKBOOK = r"C:\Users\DELL\OneDrive\Desktop\Data analyst\PROJECTS\NGX project\NGX PROJECT SHEET.xlsx"
SHEET = "Data sheet"
TABLE = "DATA"
# --------------------------------------------

URL = ("https://doclib.ngxgroup.com/REST/api/statistics/equities/"
       "?market=&sector=&orderby=&pageSize=300&pageNo=0")

# The 11 INPUT columns, in the order they sit in your table (Company ... Date).
INPUT_COLS = ["Company", "Prev_closing_price", "Opening_Price", "High", "Low",
              "Closing_price", "Price_change", "Trades", "Volume", "Value", "Date"]
# The FORMULA columns. Their formulas are copied down from the last row.
FORMULA_COLS = ["Ticker", "Sector", "Type", "Return_pct", "Range_pct",
                "Range_Status", "Return_Direction"]


def fetch_feed():
    r = requests.get(URL, headers={"User-Agent": "Mozilla/5.0"}, timeout=30)
    print("Feed status:", r.status_code)
    r.raise_for_status()
    df = pd.DataFrame(r.json())
    print("Records in feed:", len(df))
    df["TradeDate"] = pd.to_datetime(df["TradeDate"]).dt.date
    dates = list(df["TradeDate"].unique())
    if len(dates) != 1:
        sys.exit(f"STOP: feed has several dates {dates}. Nothing changed.")
    if not 100 <= len(df) <= 200:
        sys.exit(f"STOP: expected about 146 records, got {len(df)}. Nothing changed.")
    out = pd.DataFrame({
        "Company": df["Symbol"].astype(str).str.strip(),
        "Prev_closing_price": df["PrevClosingPrice"],
        "Opening_Price": df["OpeningPrice"],
        "High": df["HighPrice"],
        "Low": df["LowPrice"],
        "Closing_price": df["ClosePrice"],
        "Price_change": df["Change"],      # left blank when the feed is blank, as in your history
        "Trades": df["Trades"],
        "Volume": df["Volume"],
        "Value": df["Value"],
        "Date": pd.to_datetime(df["TradeDate"]),
    })
    out = out.sort_values("Company").reset_index(drop=True)
    return dates[0], out


def excel_serial(d):
    """Excel stores a date as a day number (1 Jan 1900 = 1). No timezone involved."""
    return (d - datetime.date(1899, 12, 30)).days


def serial_to_date(x):
    return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(x))


def to_rows(df):
    """DataFrame -> tuple of tuples that Excel accepts (NaN -> empty cell)."""
    rows = []
    for rec in df.itertuples(index=False):
        row = []
        for v in rec:
            if isinstance(v, pd.Timestamp):
                row.append(excel_serial(v.date()))
            elif pd.isna(v):
                row.append(None)
            elif hasattr(v, "item"):
                row.append(v.item())
            else:
                row.append(v)
        rows.append(tuple(row))
    return tuple(rows)


def main():
    trade_date, new = fetch_feed()
    print("Trade date in feed:", trade_date)

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = None
    try:
        wb = excel.Workbooks.Open(WORKBOOK)
        if wb.ReadOnly:
            sys.exit("STOP: the workbook is open somewhere else (read-only). Close it and retry.")
        ws = wb.Worksheets(SHEET)
        lo = ws.ListObjects(TABLE)

        # ---- guards: never add a date twice, never go backwards ----
        date_body = lo.ListColumns("Date").DataBodyRange.Value2
        have = set()
        for (v,) in date_body:
            if isinstance(v, (int, float)):
                have.add(serial_to_date(v))
        if trade_date in have:
            sys.exit(f"STOP: {trade_date} is already in the table. Nothing changed.")
        if have and trade_date < max(have):
            sys.exit(f"STOP: feed date {trade_date} is older than your latest {max(have)}. Nothing changed.")

        # ---- the table must not end with empty rows ----
        comp = lo.ListColumns("Company").DataBodyRange.Value2
        comp = [r[0] for r in comp] if isinstance(comp, tuple) else [comp]
        filled = [i for i, v in enumerate(comp) if v not in (None, "")]
        if not filled:
            sys.exit("STOP: the table has no data rows. Nothing was changed.")
        trailing = len(comp) - 1 - filled[-1]
        body_top = lo.DataBodyRange.Row
        if trailing > 0:
            r1 = body_top + filled[-1] + 1
            sys.exit(f"STOP: the table has {trailing} empty rows at the bottom "
                     f"(sheet rows {r1} to {r1 + trailing - 1}). Delete them "
                     f"(right-click > Delete > Table Rows), save, close and run again. "
                     f"Nothing was changed.")
        if len(comp) - len(filled):
            print(f"Note: {len(comp) - len(filled)} empty rows inside the table (not at the bottom).")
        print(f"Table has {len(filled)} data rows; last data row is sheet row {body_top + filled[-1]}.")

        # ---- grow the table by n rows ----
        n = len(new)
        top, left = lo.Range.Row, lo.Range.Column
        ncols = lo.Range.Columns.Count
        old_last = lo.Range.Row + lo.Range.Rows.Count - 1      # last sheet row of the table now
        first_new, last_new = old_last + 1, old_last + n
        lo.Resize(ws.Range(ws.Cells(top, left), ws.Cells(last_new, left + ncols - 1)))
        print("Table range after growing:", lo.Range.Address)
        if lo.Range.Row + lo.Range.Rows.Count - 1 != last_new:
            sys.exit("STOP: the table did not grow as expected. Nothing was saved.")

        def block(col_name, r1, r2):
            c = lo.ListColumns(col_name).Range.Column
            return ws.Range(ws.Cells(r1, c), ws.Cells(r2, c))

        def values_of(col_name):
            v = block(col_name, first_new, last_new).Value2
            if v is None:
                return [None] * n
            if not isinstance(v, tuple):
                return [v]
            return [row[0] for row in v]

        # ---- write the 11 input columns ----
        first_in = lo.ListColumns(INPUT_COLS[0]).Range.Column
        dest = ws.Range(ws.Cells(first_new, first_in),
                        ws.Cells(last_new, first_in + len(INPUT_COLS) - 1))
        dest.Value2 = to_rows(new)

        # date cells: same display format as the row above, then verify the day
        dcol = lo.ListColumns("Date").Range.Column
        ws.Range(ws.Cells(first_new, dcol), ws.Cells(last_new, dcol)).NumberFormat = \
            ws.Cells(old_last, dcol).NumberFormat
        got = ws.Cells(first_new, dcol).Value2
        if not isinstance(got, (int, float)) or serial_to_date(got) != trade_date:
            wb.Close(SaveChanges=False)
            wb = None
            sys.exit(f"STOP: the date in Excel is {got}, expected {trade_date}. Nothing was saved.")
        print("Date written to Excel:", serial_to_date(got))

        # ---- make sure every formula column is filled down ----
        for name in FORMULA_COLS:
            c = lo.ListColumns(name).Range.Column
            ws.Range(ws.Cells(first_new, c), ws.Cells(last_new, c)).FormulaR1C1 = \
                ws.Cells(old_last, c).FormulaR1C1

        excel.Calculate()

        # ---- checks on the new rows ----
        problems = []
        for name in ("Ticker", "Sector", "Type", "Return_Direction", "Range_Status"):
            vals = values_of(name)
            print(f"  check {name}: first values ->", vals[:3])
            bad = [v for v in vals if not isinstance(v, str) or v in ("", "ERROR")]
            if bad:
                problems.append(f"{name}: {len(bad)} bad cells")
        tick = values_of("Ticker")
        sec = values_of("Sector")
        unmatched = [t for t, v in zip(tick, sec) if v == "UNMATCHED"]

        if problems:
            wb.Close(SaveChanges=False)
            wb = None
            sys.exit("STOP: checks failed (" + "; ".join(problems) + "). Nothing was saved.")

        # ---- refresh pivots (slicers and charts follow) and save ----
        wb.RefreshAll()
        excel.CalculateUntilAsyncQueriesDone()
        wb.Save()

        print(f"Added {n} rows for {trade_date}. Table now has {lo.DataBodyRange.Rows.Count} rows (sheet rows {first_new}-{last_new}).")
        if unmatched:
            print("WARNING: these stocks are not in your SECTORS sheet yet (Sector = UNMATCHED):")
            print("   ", ", ".join(unmatched))
        print("Saved. Pivots refreshed.")
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        excel.Quit()


if __name__ == "__main__":
    main()