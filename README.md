# Good stock picking, or one lucky bet?

I built an Excel workbook that follows a practice portfolio of 16 stocks. It shows a return of **32.2% a year**, which looks like great stock picking.

Most of it came from two stocks. NVIDIA and AMD, both chip companies, made 70% of the profit. Without them, the other 14 stocks returned **17.1% a year**. The same money in SPY, a fund that follows the US market, returned **16.7%**.

So the big gain over the market rests on two stocks. That can be skill or luck, and one portfolio can't tell which.

[![workbook validated](https://github.com/alvenyuka/Stock-Portfolio-Tracker-Analytics-Engine/actions/workflows/ci.yml/badge.svg)](https://github.com/alvenyuka/Stock-Portfolio-Tracker-Analytics-Engine/actions/workflows/ci.yml)

![Bar chart of yearly returns. Whole portfolio 32.2%, without NVIDIA 22.4%, without NVIDIA and AMD 17.1%, same money in SPY 16.7%](figures/return_with_and_without_chips.png)

The portfolio is not real money. It is 112 practice trades from 2019 to 2025, valued at the closing prices of 28 September 2026.

## Where the profit came from

![Bar chart of profit by stock. NVIDIA made $93,426 and AMD $34,748. No other stock made more than $10,000, and Boeing lost $1,641](figures/profit_by_stock.png)

The portfolio is worth $211,335 and has made $183,363. The winners also grew until they took over: NVIDIA is now 45.1% of the money, and the two chip companies together are 62.3%.

## What it would cost to be safer

If chip companies fell 30%, the portfolio would lose $39,480. Selling some would lower that, but it costs tax and fees.

| Option | Largest stock | Money in chip companies | Loss if chips fall 30% | Cost of switching |
|---|---:|---:|---:|---:|
| Do nothing | 45.1% | 62.3% | $39,480 | 0 |
| Limit NVIDIA to 25% | 25.0% | 48.5% | $30,730 | $6,131 |
| Limit every stock to 20% | 20.0% | 40.0% | $25,360 | $7,657 |
| Limit chip companies to 40% | 29.0% | 40.0% | $25,360 | $6,724 |

The last two options lose the same amount because both leave 40% in chip companies.

**What I would do:** limit every stock to 20%. It costs $933 more than the last option, but no single company can then hurt as much. The limits are my judgement. Doing nothing is also fair for someone who can live with the $39,480 loss.

## I checked the records first

- **22 of the 112 trade prices are more than 1% outside the market's range.** For example, AMD is recorded at $30.98 for January 2020, when it closed at $49.10. With the same dollars at market prices, the return is 31.7% a year instead of 32.2%, so the main finding stands.
- **An early version added sales when it should have subtracted them.** It showed $302,909 when the right answer that day was $158,654. There is now a test for that mistake.
- **Python works out 55 of the workbook's figures again.** All 55 match Excel.

## From 112 trades to one answer

1. **Inspected the trades.** Nothing was missing or repeated, and no stock was sold more than it was bought. But every trade is dated 1 January, when markets are closed, so I had to ask where the prices came from. That is how I found the 22 above.
2. **Worked out the profit.** For each stock: what it is worth today, plus money from sales, minus money spent.
3. **Worked out the yearly return** with Excel's `XIRR` function.
4. **Took out the biggest winner, then the next.** The return fell from 32.2% to 22.4%, then to 17.1%.
5. **Gave the market the same chance.** I replaced every trade with the same dollars, on the same date, in SPY.
6. **Tested the risk.** I worked out what a fall in chip companies would cost under each option, along with the tax and fees to get there.

The [notebook](https://nbviewer.org/github/alvenyuka/Stock-Portfolio-Tracker-Analytics-Engine/blob/main/Portfolio_Check.ipynb) shows the price check, the returns and the comparison with SPY.

## Choices I made

- **I compare with a market fund, not only with zero.** A profit means little until you know what doing nothing clever would have made.
- **The return follows each trade's date instead of growing one total from start to end.** Money added in 2024 has not been growing since 2019.
- **I left the 22 wrong prices in the workbook rather than quietly changing them.** The corrected result is shown beside the original.

## Limits

- The trades are made up, so this is a lesson in reading returns, not a track record.
- I removed the two winners after seeing the results, and SPY still holds both of them.
- Dividends are left out. With them, the other 14 stocks return 19.2% a year and SPY 18.2%.
- I compare each 1 January trade with the first trading day of that year.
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
