"""Write Portfolio_Check.ipynb. Edit this file, not the notebook, then run:

    python build_notebook.py
    python -m jupyter nbconvert --to notebook --execute --inplace Portfolio_Check.ipynb
"""
import nbformat as nbf

NOTEBOOK = "Portfolio_Check.ipynb"
cells = []


def md(text):
    cells.append(nbf.v4.new_markdown_cell(text.strip()))


def code(text):
    cells.append(nbf.v4.new_code_cell(text.strip()))


md("""
# Good stock picking, or one lucky bet?

My practice portfolio of 16 stocks shows a return of 32.2% a year. Before believing that, I check the trades, find where the profit came
from, and compare it with putting the same money into SPY, a fund that follows the US market.

**Result:** NVIDIA and AMD made 70% of the profit. The other 14 stocks did about as well as the market.

## 1. Inspect the trades
""")
code("""
import matplotlib.pyplot as plt
import pandas as pd

from market_check import find_wrong_prices, measure, read_market_prices, read_workbook, reprice, without
from scenarios import run as run_scenarios

pd.options.display.float_format = "{:,.2f}".format

trades, latest, valuation_date = read_workbook()
ledger = pd.DataFrame(trades)
ledger["date"] = pd.to_datetime(ledger["date"])
print("Trades:", len(ledger), " Stocks:", ledger["ticker"].nunique())
ledger.head()
""")
code("""
print("Missing values:", ledger.isna().sum().sum())
print("Repeated trades:", ledger.duplicated().sum())
gap = (ledger["price"] * ledger["units"] - ledger["amount"]).abs().max()
print("Largest gap between price x units and the amount:", round(gap, 6))
print("Dates used:", ", ".join(ledger["date"].dt.strftime("%d %B").unique()))

bought = ledger[ledger["kind"] == "buy"].groupby("ticker")["units"].sum()
sold = ledger[ledger["kind"] == "sell"].groupby("ticker")["units"].sum()
print("Stocks with more sold than bought:", (sold > bought).sum())
""")
md("""
The sums are fine. But every trade is dated 1 January, when markets are closed. My note in the workbook says the prices are closing prices from the
first trading day of each year, so I can check that.

## 2. Compare the prices with the market
""")
code("""
market = read_market_prices()
wrong = pd.DataFrame(find_wrong_prices(trades, market))
wrong["difference, %"] = (wrong["recorded"] / wrong["market"] - 1) * 100
print(f"{len(wrong)} of {len(trades)} prices are more than 1% outside the market's range that day")
print(wrong["ticker"].value_counts().to_string())
wrong.sort_values("difference, %", key=abs, ascending=False).head(8)
""")
md("""
**22 prices are wrong, and some by a lot.** RTX in January 2019 is recorded at nearly twice the market price.

## 3. Correct them and see if the answer changes

I keep the dollars spent on each trade and work out the units again at the market price.
""")
code("""
corrected = reprice(trades, market)
versions = {"As recorded": measure(trades, latest, valuation_date),
            "Prices corrected": measure(corrected, latest, valuation_date)}
table = pd.DataFrame(versions).T
table["yearly_return"] *= 100
table.columns = ["Value, $", "Profit, $", "Return a year, %"]
table
""")
md("""
The return drops by half a percentage point. That is too small to change the story, so I go on with the trades as recorded and check the corrected version
again at the end.

## 4. Where did the profit come from?
""")
code("""
profits = {}
for ticker in latest:
    others = [name for name in latest if name != ticker]
    profits[ticker] = measure(without(trades, others), latest, valuation_date)["profit"]
profits = pd.Series(profits).sort_values()

colors = ["#2b6cb0" if ticker in ["NVDA", "AMD"] else "#a0aec0" for ticker in profits.index]
ax = profits.plot.barh(figsize=(8, 4.5), color=colors)
ax.set_title("Profit from each stock, $", loc="left")
ax.spines[["top", "right"]].set_visible(False)
plt.show()

share = profits[["NVDA", "AMD"]].sum() / profits.sum()
print(f"NVIDIA and AMD: {share:.0%} of the ${profits.sum():,.0f} profit")
""")
md("""
Two stocks out of 16 made most of the money. So how good were the other 14?

## 5. Compare with the market

I replace every trade with the same dollars, on the same date, in SPY.
""")
code("""
latest["SPY"] = market[("SPY", valuation_date.isoformat())]["close"]
in_spy = measure(reprice(trades, market, "SPY"), latest, valuation_date)

rows = {
    "Whole portfolio": measure(trades, latest, valuation_date),
    "Without NVIDIA": measure(without(trades, ["NVDA"]), latest, valuation_date),
    "Without NVIDIA and AMD": measure(without(trades, ["NVDA", "AMD"]), latest, valuation_date),
    "Without both, prices corrected": measure(without(corrected, ["NVDA", "AMD"]), latest, valuation_date),
    "Same money in SPY": in_spy,
}
returns = pd.DataFrame(rows).T["yearly_return"] * 100
returns.rename("Return a year, %").to_frame()
""")
md("""
**The other 14 stocks returned 17.1% a year and the market 16.7%.** That is nearly the same. The big return came from two chip companies, not from
picking 16 good stocks.

## 6. What the bet puts at risk

The winners grew so much that chip companies are now 62.3% of the money. I look at what a 30% fall in them would cost, and what it would cost to
hold less.
""")
code("""
options = pd.DataFrame(run_scenarios()["scenarios"]).T
options = options[["semiconductor_share", "semiconductor_shock_loss", "total_cost"]].astype(float)
options["semiconductor_share"] *= 100
options.columns = ["In chip companies, %", "Loss if chips fall 30%, $", "Tax and fees to switch, $"]
options
""")
md("""
Limiting chip companies to 40% cuts that loss as much as limiting every stock to 20%, and costs less.

## 7. What I take from this

- Compare a return with the market before calling it good.
- Look at where the profit came from. An average over 16 stocks can hide two.
- Check recorded prices against the market. Here the errors were small in total, but I could not know that without looking.

**Limits**

- The trades are made up, so this is not a track record.
- Dividends are left out for both the stocks and SPY.
- The 30% fall, 15% tax and 0.10% fee are my assumptions.
""")

notebook = nbf.v4.new_notebook(cells=cells)
notebook.metadata["kernelspec"] = {"display_name": "Python 3", "language": "python", "name": "python3"}
for number, cell in enumerate(notebook.cells):
    cell["id"] = f"cell-{number:02d}"
nbf.write(notebook, NOTEBOOK)
print(f"wrote {NOTEBOOK} with {len(cells)} cells")
