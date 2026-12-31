# Good stock picking, or one lucky bet?

I built an Excel workbook that follows a practice portfolio of 16 stocks. It shows a return of **32.2% a year**, which looks like great stock picking.

It wasn't. Two chip companies, NVIDIA and AMD, made 70% of the profit. **Without them, the other 14 stocks returned 17.1% a year. The same money in SPY, a fund that follows the US market, returned 16.7%.**

[![workbook validated](https://github.com/alvenyuka/Stock-Portfolio-Tracker-Analytics-Engine/actions/workflows/ci.yml/badge.svg)](https://github.com/alvenyuka/Stock-Portfolio-Tracker-Analytics-Engine/actions/workflows/ci.yml)

![Bar chart of yearly returns. Whole portfolio 32.2%, without NVIDIA 22.4%, without NVIDIA and AMD 17.1%, same money in SPY 16.7%](figures/return_with_and_without_chips.png)

The portfolio is not real money. It is 112 practice trades from 2019 to 2025, valued on 29 September 2026.

## Where the profit came from

![Bar chart of profit by stock. NVIDIA made $93,426 and AMD $34,748. No other stock made more than $10,000, and Boeing lost $1,641](figures/profit_by_stock.png)

The portfolio is worth $211,335 and has made $183,363. The winners also grew until they took over: NVIDIA is now 45.1% of the money, and the two chip companies together are 62.3%.

## What it would cost to be safer

If chip companies fell 30%, the portfolio would lose $39,480. Selling some would lower that, but it costs tax and fees.

| Option | Money in chip companies | Loss if chips fall 30% | Cost of switching |
|---|---:|---:|---:|
| Do nothing | 62.3% | $39,480 | 0 |
| Limit NVIDIA to 25% | 48.5% | $30,730 | $6,131 |
| Limit every stock to 20% | 40.0% | $25,360 | $7,657 |
| Limit chip companies to 40% | 40.0% | $25,360 | $6,724 |

**What I would do:** limit chip companies to 40%. It cuts that loss as much as limiting every stock, and costs $933 less.

## I checked the records first

- **22 of the 112 trade prices don't match the market.** For example, AMD is recorded at $30.98 for January 2020, when it closed at $49.10. With the same dollars at market prices, the return is 31.7% a year instead of 32.2%, so the main finding stands.
- **An early version added sales when it should have subtracted them.** It showed $302,909 where the answer is $211,335. There is now a test for that mistake.
- **Python works out 55 of the workbook's figures again.** All 55 match Excel.

The [notebook](https://nbviewer.org/github/alvenyuka/Stock-Portfolio-Tracker-Analytics-Engine/blob/main/Portfolio_Check.ipynb) goes through these checks step by step.

## Choices I made

- **I compare with a market fund, not only with zero.** A profit means little until you know what doing nothing clever would have made.
- **The return counts the date of every trade instead of growing one total from start to end.** Money added in 2024 has not been growing since 2019.
- **I left the 22 wrong prices in the workbook rather than quietly changing them.** The corrected result is shown beside the original.

## Limits

- The trades are made up, so this is a lesson in reading returns, not a track record.
- Dividends are left out for both the stocks and SPY.
- All trades are dated 1 January, when markets are closed. I compare them with the first trading day.
- The 30% fall is a "what if". The switching cost assumes 15% tax on gains and a 0.10% fee.

## How to run it

Open `Stock Portfolio.xlsx` in Excel 365. It refreshes prices, so the totals will move away from the ones above. The Python scripts read the saved values:

```bash
pip install -r requirements.txt
python validate_portfolio.py   # works out the 55 figures again
python market_check.py         # compares prices and returns with the market
python scenarios.py            # the options in the table above
python -m pytest               # runs the tests
```

There is also a Power BI report, `StockPortfolio.pbip`. The [technical notes](docs/TECHNICAL_NOTES.md) cover the risk measures and its setup.

## License

MIT, see [LICENSE](LICENSE).

Alven Yuka · [LinkedIn](https://www.linkedin.com/in/alven-yuka-610b78174/) · [Email](mailto:alvenyuka2@gmail.com)
