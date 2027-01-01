# Technical notes

How the figures are worked out and checked. The findings are in the [README](../README.md).

## The workbook

![The Dashboard sheet](../figures/main_dashboard.png)

*Totals in this picture are about $1 below those in the saved workbook.*

| Sheet | What it holds |
|---|---|
| Ledger | The 112 trades: 80 buys and 32 sells. Everything else is worked out from here |
| Dashboard | Holdings, value, profit, sectors and rebalancing |
| Analytics | Cost, profit and yearly return of each stock |
| Risk Analytics | Risk measures and the money at risk |
| Price History, Portfolio Series | 12 months of daily prices, and what today's holdings would have been worth each day |
| Validation | 26 checks inside the workbook |
| Watchlist and stock sheets | Ten stocks to compare with. AMD is also a holding, and XOM did not load |

One cell, `ValuationDate`, sets the end date for every return.

## How the main figures are worked out

- **Units held:** bought minus sold.
- **Cost:** units held × the average price of all purchases of that stock.
- **Profit:** value today + money from sales - money spent on purchases.
- **Yearly return:** Excel's `XIRR`, which counts the date of every trade.

## Comparing with the market

`market_check.py` uses `market_prices.csv`: prices from Yahoo Finance for the first trading day of each year, adjusted for share splits and spin-offs. Final values use the closing prices of 28 September 2026.

| | Value | Profit | Return a year | With dividends |
|---|---:|---:|---:|---:|
| Whole portfolio | $211,335 | $183,363 | 32.2% | 32.7% |
| Without NVIDIA | $116,049 | $89,937 | 22.4% | |
| Without NVIDIA and AMD | $79,735 | $55,189 | 17.1% | 19.2% |
| Same money in SPY | $88,771 | $60,799 | 16.7% | 18.2% |
| Whole portfolio, prices corrected | $205,983 | $178,011 | 31.7% | |
| Without NVIDIA and AMD, prices corrected | $81,085 | $56,539 | 17.3% | |

- **Same money in SPY:** every trade is replaced by the same dollars, on the same date, in SPY. The value and profit cover the money from all 16 stocks, so compare them with the first row. The yearly return can be compared with every row.
- **Wrong price:** more than 1% outside the range of that first trading day and the close before it. Of the 22, 5 are AMD, 5 Honda, 4 Toyota and 3 RTX. RTX is held through its London listing (`0R2N`) and compared with its US price.
- **RTX:** it split off two companies in 2020, and Yahoo lowers its older prices to match. The 2020 price is counted as wrong only for that reason. The 2019 price is too high either way.
- **With dividends:** assumes every dividend buys more of the same stock. It uses market prices for all trades.
- **Prices corrected:** each trade keeps its dollar amount, and the units are worked out again from the market's closing price.

## Risk measures

These value today's holdings over the last 251 trading days. They describe the risk now, not what the portfolio earned. RTX has no price history in Excel (2.1% of the value) and is left out.

| Measure | Value | Meaning |
|---|---:|---|
| Return over 12 months | 35.7% | SPY returned 15.4% |
| Volatility | 26.0% | How much the value swings in a year. SPY: 13.0% |
| Worst fall | -14.8% | Largest drop from a high point, $25,279 |
| Value at risk, one day | $5,645 | On 95% of days, the loss was smaller than this |
| Beta against SPY | 1.64 | On average, when SPY moved 1%, this moved 1.6%. The workbook also shows 1.82, which uses the betas Excel supplies |
| Sharpe ratio | 1.21 | Return above a 4.25% safe rate, for each unit of volatility |
| Effective number of holdings | 4.1 | The 16 stocks are as concentrated as 4 equal ones |

![Line chart of today's holdings and SPY over 12 months, both starting at 100](../figures/portfolio_vs_spy.png)

![Bar chart of value by sector, with chip companies at 62.3%](../figures/sector_exposure.png)

## The safer options

`scenarios.py` keeps the total value the same and moves money from the limited stocks to the others, in proportion to their size.

| | Now | NVIDIA 25% | Every stock 20% | Chips 40% |
|---|---:|---:|---:|---:|
| Largest stock | 45.1% | 25.0% | 20.0% | 29.0% |
| Loss if chips fall 30% | $39,480 | $30,730 | $25,360 | $25,360 |
| Volatility | 26.0% | 23.3% | 21.0% | 20.0% |
| Worst fall over 12 months | $25,279 | $22,256 | $22,185 | $22,698 |
| Tax and fees | 0 | $6,131 | $7,657 | $6,724 |

Limiting only NVIDIA works less well because part of the money moves into AMD.

## How it is checked

`validate_portfolio.py` works out 55 figures from the trades and prices, and compares them with Excel. It runs on GitHub after every change. The tests break a copy of the workbook, one value at a time, and check that the validator names the broken figure.

## Mistakes I found and fixed

- **Sales were added instead of subtracted.** The value showed $302,909 when the right answer that day was $158,654.
- **The yearly return assumed all the money went in on day one.** It now counts each trade's date.
- **Excel's `XIRR` showed 0% for Boeing** when it could not find an answer. The real figure is a loss of 13.6% a year. It now gets a starting guess, and shows an error if it still fails.
- **GOOG's price row was reading AMZN's prices.**
- **Volatility was estimated from beta.** It is now measured from daily prices.

## Other limits

- The workbook uses the average price of all purchases, including those after a sale. A running average gives $15,686 of profit on past sales instead of $14,944. Total profit is the same.
- The tables hold 16 stocks. Adding another means extending them by hand.
- Live prices need Excel 365. Other versions show `#VALUE!` in those cells.

## Power BI

`export_powerbi_data.py` writes the files in `powerbi-data/`. Open `StockPortfolio.pbip` in Power BI Desktop, set the `DataFolder` parameter to that folder on your computer, and refresh.
