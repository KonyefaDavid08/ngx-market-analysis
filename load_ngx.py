import pandas as pd
from sqlalchemy import create_engine, text
from urllib.parse import quote_plus

# ---- EDIT THESE ----
EXCEL_FILE = "NGX PROJECT SHEET.xlsx"
SHEET = "Data sheet"
MYSQL_USER = "root"
MYSQL_PASSWORD = os.environ["NGX_MYSQL_PASSWORD"]
MYSQL_HOST = "localhost"
DATABASE = "ngx_db"
# --------------------

# Excel header -> MySQL column
COLUMNS = {
    "Range_Status": "range_status",
    "Company": "company",
    "Prev_closing_price": "prev_close",
    "Opening_Price": "open_price",
    "High": "high",
    "Low": "low",
    "Closing_price": "close_price",
    "Price_change": "price_change",
    "Trades": "trades",
    "Volume": "volume",
    "Value": "value",
    "Date": "trade_date",
    "Ticker": "ticker",
    "Sector": "sector",
    "Type": "type",
    "Return_pct": "return_pct",
    "Range_pct": "range_pct",
    "Return_Direction": "direction",
}
df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET)
df.columns = [str(c).strip() for c in df.columns]

missing = [c for c in COLUMNS if c not in df.columns]
if missing:
    print("These headings were not found in your sheet:", missing)
    print("Your sheet has:", list(df.columns))
    raise SystemExit("Fix the COLUMNS list or the Excel headings, then run again.")

df = df[list(COLUMNS)].rename(columns=COLUMNS)
df = df.dropna(subset=["company", "trade_date"])

# text junk like "-" or "--" becomes blank (NULL), numbers stay numbers
num_cols = ["prev_close", "open_price", "high", "low", "close_price",
            "price_change", "trades", "volume", "value", "return_pct", "range_pct"]
for c in num_cols:
    df[c] = pd.to_numeric(df[c], errors="coerce")

df["trade_date"] = pd.to_datetime(df["trade_date"], errors="coerce").dt.date
df = df.dropna(subset=["trade_date"])

pw = quote_plus(MYSQL_PASSWORD)
engine = create_engine(f"mysql+pymysql://{MYSQL_USER}:{pw}@{MYSQL_HOST}/{DATABASE}")

with engine.begin() as conn:
    conn.execute(text("TRUNCATE TABLE prices"))
    df.to_sql("prices", conn, if_exists="append", index=False)

print(f"Done. Loaded {len(df)} rows.")
print("Dates loaded:", sorted(df['trade_date'].unique()))