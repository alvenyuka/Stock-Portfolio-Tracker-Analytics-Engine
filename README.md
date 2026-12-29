# Stock Portfolio Tracker

An Excel workbook that follows a practice portfolio of 16 stocks and shows how well it is doing, how risky it is, and what it would cost to make it safer.

[![workbook validated](https://github.com/alvenyuka/Stock-Portfolio-Tracker-Analytics-Engine/actions/workflows/ci.yml/badge.svg)](https://github.com/alvenyuka/Stock-Portfolio-Tracker-Analytics-Engine/actions/workflows/ci.yml)

![The Excel dashboard: total value, return, holdings, sectors and rebalancing](figures/main_dashboard.png)

*Totals in this picture are about $1 below those in the final workbook.*

## The problem

You bought some shares years ago and a few did very well. Now most of your money sits in one or two companies. Sell some and you pay tax. Keep them and one bad year could hurt a lot.

A broker statement shows your gain, but not how exposed you are. This tracker puts both sides in dollars.

The portfolio is not real money. It is 112 practice trades from 2019 to 2025, valued at market prices on 29 September 2026.

## What I found

**1. How is it doing?** It is worth $211,335. Taking into account when each trade happened, it has returned 32.2% a year.

**2. Is it well spread?** No. NVIDIA alone is 45.1% of the money, and computer-chip companies together are 62.3%.

**3. What could go wrong?** If chip companies fell 30%, the portfolio would lose $39,480.

**4. What would it cost to be safer?** Holding chip companies to 40% would cost $6,723 in tax and fees, and would cut that possible loss to $25,360.

| Option | Money in chip companies | Loss if chips fall 30% | Cost of switching |
|---|---:|---:|---:|
| Do nothing | 62.3% | $39,480 | 0 |
| Limit NVIDIA to 25% | 48.5% | $30,730 | $6,131 |
| Limit every stock to 20% | 40.0% | $25,360 | $7,657 |
| Limit chip companies to 40% | 40.0% | $25,360 | $6,723 |

![Bar chart of portfolio value by sector, with semiconductors far ahead of the rest](figures/sector_exposure.png)

## How I built it

1. I listed every buy and sell in one Excel sheet and worked out what is still held and what it cost.
2. I checked the list for mistakes: every amount equals price times units, no holding goes below zero, and every share held has a price.
3. I measured the yearly return, taking the date of each trade into account.
4. I used a year of daily prices to see how much the value moves up and down.
5. I wrote a Python script that recalculates 55 figures and compares them with Excel. All 55 match.
6. I built a Power BI report from the same numbers.

## Choices I made

- **The return counts the date of every purchase instead of growing one total from start to end.** Money added in 2025 has not been growing since 2019.
- **I show risk in dollars, not only in percentages.** "You could lose $39,480" is easier to act on.
- **Python rechecks the numbers rather than trusting the spreadsheet.** An early version added sales when it should have subtracted them, and showed $302,909 where the answer is $211,335. There is now a test for that mistake.

## Limits

- The trades are made up and all dated 1 January, and past fees and taxes are not included.
- The 30% fall is a "what if", not a prediction.
- The switching cost assumes 15% tax on gains and a 0.10% trading fee. Yours may differ.

## How to run it

Open `Stock Portfolio.xlsx` in Excel 365. To recheck the numbers in Python:

```bash
pip install -r requirements.txt
python validate_portfolio.py   # recalculates the 55 figures
python scenarios.py            # works out the options in the table above
python -m pytest               # runs the tests
```

## Where things are

Start with `Stock Portfolio.xlsx`. The Python check is `validate_portfolio.py`, and the Power BI report is `StockPortfolio.pbip`. For the risk measures, setup and errors I fixed, see the [technical notes](docs/TECHNICAL_NOTES.md).

## License

MIT, see [LICENSE](LICENSE).

Alven Yuka · [LinkedIn](https://www.linkedin.com/in/alven-yuka-610b78174/) · [Email](mailto:alvenyuka2@gmail.com)
