# NGX Stock Market Analysis: Automated Pipeline, MySQL, Excel and Power BI

A project I built to track the Nigerian Exchange (NGX) every trading day. One double-click pulls the day's prices from the NGX data feed, adds them to my Excel workbook (formulas, pivots, slicers and charts all stay intact) and reloads a MySQL database. The data feeds two Excel dashboards and a Power BI report.

> **Status:** The automation, Excel dashboards and MySQL part are done. Power BI is still in progress.
> **Data so far:** 11 trading days (13 to 27 November 2026), 146 securities per day (138 equities, 8 funds/REITs), 1,606 rows.
> **This project is never really finished.** I add new data every trading day, so the dashboards, scores and findings keep changing. I built it to help anyone starting out in investing, and to give a market analyst a quick feel for what is going on in the market.
> **Disclaimer:** This is a learning and portfolio project, not financial advice. The history is short, so treat the results as a way to build a shortlist, not a prediction.

---

## 1. Project aim

Most market pages only show today's prices. I wanted to see **how stocks and the market change as the daily data builds up**. It started with a simple question I had: *"I have ₦10,000 to invest. Which 2 stocks should I look at, based on the trend data I have collected?"*

| Output | Audience | Main question |
|---|---|---|
| Investors Dashboard (Excel) | Someone deciding what to buy | Which stocks and sectors show promising performance over time? |
| Market Dashboard (Excel) | An analyst | What market trends and trading patterns are emerging? |
| MySQL database and queries | Analyst | Sector returns, liquidity, concentration, volatility, stock scores |
| Power BI report | Both | Interactive version with slicers (in progress) |

## Dashboard previews

**Investors Guide** (Excel)

![Investors Guide: gainers, losers, most active, daily price range](screenshots/investors_dashboard_rankings.png)
![Investors Guide: sector trend and daily return for a selected stock](screenshots/investors_dashboard_trends.png)
![Investors Guide: Return vs Risk scatter (volatility against cumulative return)](screenshots/return_vs_risk_scatter.png)

**Market Analyst Guide** (Excel)

![Market Analyst Guide: daily return trend, trading value trend, market breadth](screenshots/market_dashboard_overview.png)
![Market Analyst Guide: sector performance trend](screenshots/market_dashboard_sector_trend.png)
![Market Analyst Guide: winners and losers by sector, trade status by sector](screenshots/market_dashboard_winners_losers_no_trades.png)

## 2. Architecture

```
NGX data feed (REST API)
        │  daily_update.bat  (double-click once a day)
        │
        ├─ Step 1: update_ngx_excel.py ──► Excel workbook (DATA table)
        │                                   formulas, pivots, slicers, charts refresh
        │                                          │
        │                                          └──► Power BI (reads the Excel file;
        │                                               refreshed manually in the app)
        │
        └─ Step 2: load_ngx.py ──► MySQL: ngx_db.prices ──► queries.sql
```

One file, `daily_update.bat`, runs the whole pipeline. Power BI reads the Excel workbook directly, not MySQL. I use MySQL for the SQL analysis.

## 3. Tools

Python (requests, pandas, pywin32, SQLAlchemy, PyMySQL), Windows batch scripting, Microsoft Excel (Tables, PivotTables, slicers, timeline, XLOOKUP, array formulas), MySQL, Power BI Desktop with DAX.

## 4. Data sources

| Source | Role |
|---|---|
| **NGX equities price list**: https://ngxgroup.com/exchange/data/equities-price-list/ | Main daily source. The automation reads the JSON feed behind this page (`doclib.ngxgroup.com/REST/api/statistics/equities/`) |
| **African Financials**: https://africanfinancials.com/nigerian-stock-exchange-share-prices/ | Cross-reference data (price, % change, value, volume, YTD %, sector), kept on the `African financials sheet` |

Data collection began on 13 November 2026. The first days were collected by hand (copy the NGX table, paste, clean) while the automation was being written. **The automation has run since 23 November 2026.** The workbook sheets `NGX equities price list` and `African financials sheet` hold the early raw data.

## 5. Automation

### 5.1 `update_ngx_excel.py`: feed to Excel
Calls the NGX feed, then controls the desktop Excel app (so formulas, pivots, slicers and charts are not lost) to add the new day to the `DATA` table.

Step by step:
1. Downloads up to 300 records and builds the 11 input columns (Company, Prev_closing_price, Opening_Price, High, Low, Closing_price, Price_change, Trades, Volume, Value, Date).
2. **Safety checks before anything is changed:** the feed must contain exactly one trade date, and about 100 to 200 records; the date must not already be in the table; it must not be older than the latest date; the table must have no empty rows at the bottom.
3. Grows the table, writes the new rows, applies the same date format as the row above, and verifies the date written to Excel.
4. Fills the formula columns down (Ticker, Sector, Type, Return_pct, Range_pct, Range_Status, Return_Direction) and recalculates.
5. Checks the new rows have valid tickers, sectors, types and directions. If any check fails, it closes the workbook **without saving**.
6. Warns about any ticker missing from the `SECTORS` sheet (`UNMATCHED`).
7. Refreshes all pivots (slicers and charts follow) and saves.

### 5.2 `load_ngx.py`: Excel to MySQL
Reads the `Data sheet`, checks the headings exist, renames them to SQL-safe names, converts text such as `-` to NULL, converts dates, and reloads `ngx_db.prices` (truncate then insert inside one transaction, so a failure does not leave a half-loaded table).

| Excel heading | MySQL column |
|---|---|
| Company, Ticker, Sector, Type | company, ticker, sector, type |
| Prev_closing_price, Opening_Price, High, Low, Closing_price | prev_close, open_price, high, low, close_price |
| Price_change, Return_pct, Range_pct | price_change, return_pct, range_pct |
| Trades, Volume, Value | trades, volume, value |
| Date | trade_date |
| Return_Direction, Range_Status | direction, range_status |

### 5.3 `daily_update.bat`: the one-click daily run
This is the only file I run each day. It runs the two scripts above in order and stops with a plain message if one of them fails ("Excel and MySQL were not changed", or "Excel was updated, MySQL was not"). At the end it reminds me to refresh Power BI.

While building this I wrote a few earlier scripts (a prototype that saved the feed to `today.csv`, and a stand-alone MySQL reload). I no longer use them, so they are not in this repository.

### 5.4 Daily routine
1. Close the workbook, then double-click `daily_update.bat` after the market closes (trading is 9:30am to 2:30pm, Monday to Friday). The Excel data sheet, pivots, dashboards and MySQL all update.
2. Open Power BI and click **Refresh**. This is the only step I do by hand.

### 5.5 Setup
```
pip install requests pandas pywin32 sqlalchemy pymysql openpyxl
set NGX_MYSQL_PASSWORD=your_password       (Windows; never put it in the code)
```
You need Windows with desktop Excel, and MySQL running with a database `ngx_db` and a `prices` table. The workbook has to sit in the same folder as the scripts, and I keep a dated backup.

## 6. Data preparation (Excel)

| Problem | Fix |
|---|---|
| Volume and Value stored as text, `--` for missing values | Cleaned during manual collection; the feed returns proper numbers |
| Tags in names, e.g. `AFRINSURE [MRF]` | `Ticker` formula: `=TRIM(LEFT(A2,FIND("[",A2&"[")-1))` |
| Funds and REITs mixed with companies | `SECTORS` sheet flags AVAIF, MOFIREIF, NIDF, CNIF, NREIT, SFSREIT, UHREIT, UPDCREIT as `Fund/REIT` |
| Tickers missing from the sector list | Filter for `UNMATCHED`, add to `SECTORS` (146 tickers, 23 sectors); the automation now warns about new ones |

Calculated columns: Ticker, Sector, Type (XLOOKUP on `SECTORS`), Return_pct, Range_pct, Range_Status, Return_Direction, Trade Status, Trade_Pct.

## 7. MySQL layer

Database `ngx_db`, table `prices`, reloaded by `load_ngx.py`. All queries are in [`sql/queries.sql`](sql/queries.sql) and use the latest date in the table, so nothing is edited each day.

| # | Query | Question answered |
|---|---|---|
| 0 | Data checks | Rows per date, tickers with no sector match |
| 1 | Sector summary | How did each sector do today? |
| 2 | Top 10 by value traded | Where is the money going? |
| 3 | Winners and losers by sector | How many stocks rose, fell or were flat? |
| 4 | No-trade stocks, with **rate** by sector | Which stocks are hard to sell, and which sectors are least liquid? |
| 5 | Concentration | What share of trading value came from the top 5 stocks? |
| 6 | Daily market trend | Average and value-weighted return, breadth, no-trade rate, value, volume per day |
| 7 | Sector trend | Which sectors are gaining momentum? |
| 8 | Cumulative return per stock | First close to latest close |
| 9 | Volatility per stock | Standard deviation of daily returns, average range |
| 10 | Stock score | The SQL version of the Excel `STOCK SCORE` sheet |

Compared with my first version of the queries: they now run on MySQL, use `trade_date = (SELECT MAX(trade_date) ...)` instead of a typed date, use `STDDEV_SAMP` for volatility and `trades = 0` for no-trade stocks. I also added multi-day trend, no-trade rate, cumulative return and stock score queries, now that the table holds several days of data.

Here is the stock score query as an example (liquidity, consistency, momentum and risk side by side):

```sql
WITH bounds AS (SELECT MIN(trade_date) AS d0, MAX(trade_date) AS d1 FROM prices),
stats AS (
  SELECT ticker, MAX(sector) AS sector,
         SUM(trades > 0) AS days_traded, SUM(return_pct > 0) AS positive_days,
         AVG(`value`) AS avg_daily_value, STDDEV_SAMP(return_pct) AS volatility
  FROM prices WHERE `type` = 'Equity' GROUP BY ticker
)
SELECT s.ticker, s.sector, s.days_traded, s.positive_days,
       ROUND((p1.close_price / NULLIF(p0.close_price, 0) - 1) * 100, 2) AS cumulative_return_pct,
       ROUND(s.volatility * 100, 2) AS volatility_pct
FROM stats s
JOIN bounds b  ON 1 = 1
JOIN prices p1 ON p1.ticker = s.ticker AND p1.trade_date = b.d1
JOIN prices p0 ON p0.ticker = s.ticker AND p0.trade_date = b.d0
ORDER BY s.days_traded DESC, cumulative_return_pct DESC;
```

SQL analysis of the results is still in progress, alongside the Power BI report.

## 8. Excel dashboards

Workbook sheets: `African financials sheet`, `NGX equities price list`, `Data sheet`, `STOCK SCORE sheet`, `SECTORS`, `ANALYSIS`, `Market Dashboard`, `investors Dashboard`.

14 PivotTables named by dashboard (`-INV` or `-MAR`):

| Investors dashboard | Market dashboard |
|---|---|
| Actively traded stocks (top 10) | Daily return trend |
| Biggest gainers | Daily market breadth (advancers vs decliners) |
| Biggest losers | Total trading value trend |
| Sector trend | Sector trend |
| Stocks daily range (top 10) | Winners and losers by sector |
| Daily return trend (select your stock) | Stocks with no trades (by sector) |

Separate Date slicers (`Date-Investor`, `Date-MAR`) and a timeline control each dashboard independently.

### Stock scoring and Return vs Risk scatter
`STOCK SCORE sheet` has one row per ticker: Days Traded (liquidity), Positive Days (consistency), Cumulative Return (momentum), Latest Close, Avg Daily Value, Volatility and Avg Range (risk), and shares purchasable for ₦5,000. Colour scales flag good and bad values. The scatter **"Return vs Risk, since 13 Nov 2026"** plots Volatility against Cumulative Return with ticker labels. Excel cannot make a scatter PivotChart, so it reads the formula sheet and covers the whole period.

**How I shortlist:** liquidity first, then momentum, then risk, spread across two sectors, and finally a check on the return trend chart to make sure the gain was steady.

## 9. Power BI (in progress)

Two pages built: **Market Overview** (cards, slicers, value-weighted vs average return, sector return, trading value by sector, top 10 table) and **Liquidity and Risk** (no-trade stocks, volume by sector, return vs value scatter). DAX measures: Total Value, Total Volume, Avg Return, Advancers, Decliners, No Trade Stocks, Value Weighted Return.

Power BI reads the Excel workbook directly (not MySQL), and I refresh it by hand in the app after each daily run.

Next: date table, trend line charts, latest close and cumulative return in place of `Sum`, stock comparison table.

## 10. Problems I ran into and how I fixed them

| Issue | Fix |
|---|---|
| Duplicate days or old dates could corrupt the data | Automation refuses duplicate or older dates |
| Bad feed responses | Record-count and single-date checks stop the run before any change |
| Half-loaded database | Truncate and insert in one transaction |
| Pivots with Type `(All)` | Filter to Equity |
| Raw no-trade counts misleading | Added no-trade rate |
| `Sum` of price and return in Power BI | Latest close, average or cumulative return |
| Two slicers sharing one connection | Inserted a genuinely new slicer from a pivot |
| One pivot feeding both dashboards | Independent pivot per dashboard |

## 11. Limitations and roadmap

- 11 trading days is only enough for short-term patterns. Rolling 20-day measures need 20 sessions.
- Cumulative return uses only the first and last dates.
- Power BI is refreshed manually in the app.

- [x] Automated daily pull from the NGX feed to Excel
- [x] Automated Excel to MySQL load
- [x] MySQL queries
- [x] Excel dashboards, stock score, scatter
- [ ] Power BI trend pages and measures
- [ ] Rolling 20-day return and volatility

## 12. Repository structure

```
ngx-market-analysis/
├── README.md
├── .gitignore
├── automation/   daily_update.bat, update_ngx_excel.py, load_ngx.py
├── sql/          queries.sql
├── excel/        NGX PROJECT SHEET.xlsx
├── powerbi/      NGX_Dashboard.pbix
├── screenshots/
└── docs/
```

## 13. Author

**Konyefa Ebimi David**

[LinkedIn](https://www.linkedin.com/in/ebimi-konyefa-56361923a/) | [GitHub](https://github.com/KonyefaDavid08)
