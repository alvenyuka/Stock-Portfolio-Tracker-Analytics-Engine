"""Compare the portfolio with the market: are the trade prices right, and where did the profit come from?

Reads the trades from the workbook and past prices from market_prices.csv.
Writes outputs/market_check.json and two charts in figures/.

Run: python market_check.py
"""
import csv
import json
from pathlib import Path

from validate_portfolio import DASH_FIRST, DASH_LAST, DEFAULT, as_date, load, num, read_ledger, xirr

ROOT = Path(__file__).parent
MARKET_FUND = "SPY"
CHIP_STOCKS = ["NVDA", "AMD"]
TOLERANCE = 0.01  # a price may be 1% outside the day's range before I call it wrong


def read_market_prices(path=ROOT / "market_prices.csv"):
    """Market prices around each trade date, by ticker and date."""
    prices = {}
    with open(path, encoding="utf-8") as file:
        for row in csv.DictReader(file):
            prices[(row["ticker"], row["trade_date"])] = {
                "low": min(float(row["day_low"]), float(row["previous_close"])),
                "high": max(float(row["day_high"]), float(row["previous_close"])),
                "close": float(row["day_close"]),
                "close_with_dividends": float(row["close_with_dividends"]),
            }
    return prices


def read_workbook(path=DEFAULT):
    """The trades, the latest price of each stock, and the valuation date."""
    workbook = load(path)
    trades = read_ledger(workbook["Ledger"])
    dashboard = workbook["Dashboard"]
    latest = {}
    for row in range(DASH_FIRST, DASH_LAST + 1):
        latest[dashboard.cell(row, 13).value] = num(dashboard.cell(row, 5).value)
    return trades, latest, as_date(workbook["Portfolio Series"]["B24"].value)


def find_wrong_prices(trades, market):
    """Trades priced outside the market's range on the first trading day of that year and the close before it."""
    wrong = []
    for trade in trades:
        day = market[(trade["ticker"], trade["date"].isoformat())]
        if trade["price"] < day["low"] * (1 - TOLERANCE) or trade["price"] > day["high"] * (1 + TOLERANCE):
            wrong.append({"ticker": trade["ticker"], "date": trade["date"].isoformat(),
                          "recorded": trade["price"], "market": day["close"]})
    return wrong


def reprice(trades, market, ticker=None, price_column="close"):
    """The same dollars on the same dates, at the market price. Give a ticker to put it all in that one."""
    repriced = []
    for trade in trades:
        name = ticker or trade["ticker"]
        price = market[(name, trade["date"].isoformat())][price_column]
        repriced.append({**trade, "ticker": name, "price": price, "units": trade["amount"] / price})
    return repriced


def without(trades, tickers):
    kept = []
    for trade in trades:
        if trade["ticker"] not in tickers:
            kept.append(trade)
    return kept


def measure(trades, latest, valuation_date):
    """Value today, profit, and yearly return for a set of trades."""
    value = profit = 0.0
    flows = []
    for trade in trades:
        sign = 1 if trade["kind"] == "buy" else -1
        value += sign * trade["units"] * latest[trade["ticker"]]
        profit -= sign * trade["amount"]
        flows.append((trade["date"], -sign * trade["amount"]))
    flows.append((valuation_date, value))
    return {"value": value, "profit": profit + value, "yearly_return": xirr(flows)}


def run():
    trades, latest, valuation_date = read_workbook()
    market = read_market_prices()
    latest[MARKET_FUND] = market[(MARKET_FUND, valuation_date.isoformat())]["close"]

    profit_by_stock = {}
    for ticker in latest:
        if ticker != MARKET_FUND:
            others = [name for name in latest if name != ticker]
            profit_by_stock[ticker] = measure(without(trades, others), latest, valuation_date)["profit"]

    corrected = reprice(trades, market)
    return {
        "trades": len(trades),
        "wrong_prices": find_wrong_prices(trades, market),
        "profit_by_stock": profit_by_stock,
        "whole_portfolio": measure(trades, latest, valuation_date),
        "without_nvidia": measure(without(trades, ["NVDA"]), latest, valuation_date),
        "without_chips": measure(without(trades, CHIP_STOCKS), latest, valuation_date),
        "same_money_in_spy": measure(reprice(trades, market, MARKET_FUND), latest, valuation_date),
        "corrected_whole_portfolio": measure(corrected, latest, valuation_date),
        "corrected_without_chips": measure(without(corrected, CHIP_STOCKS), latest, valuation_date),
        "return_with_dividends": {
            "whole_portfolio": with_dividends(trades, market, valuation_date),
            "without_chips": with_dividends(without(trades, CHIP_STOCKS), market, valuation_date),
            "same_money_in_spy": with_dividends(trades, market, valuation_date, MARKET_FUND),
        },
    }


def with_dividends(trades, market, valuation_date, ticker=None):
    """Yearly return if every dividend had been put back into the same stock."""
    latest = {}
    for name, date in market:
        if date == valuation_date.isoformat():
            latest[name] = market[(name, date)]["close_with_dividends"]
    repriced = reprice(trades, market, ticker, "close_with_dividends")
    return measure(repriced, latest, valuation_date)["yearly_return"]


def draw_returns(result, path):
    import matplotlib.pyplot as plt

    rows = [("Whole portfolio", "whole_portfolio", "#2b6cb0"), ("Without NVIDIA", "without_nvidia", "#7fa8d1"),
            ("Without NVIDIA and AMD", "without_chips", "#7fa8d1"),
            ("Same money in SPY", "same_money_in_spy", "#a0aec0")]
    figure, axis = plt.subplots(figsize=(8.5, 3))
    for i, (label, key, color) in enumerate(reversed(rows)):
        percent = result[key]["yearly_return"] * 100
        axis.barh(label, percent, color=color)
        axis.text(percent + 0.4, i, f"{percent:.1f}%", va="center")
    axis.set_title("Return a year, 2019 to September 2026", loc="left")
    axis.set_xticks([])
    axis.spines[["top", "right", "bottom"]].set_visible(False)
    figure.tight_layout()
    figure.savefig(path, dpi=150)
    plt.close(figure)


def draw_profit(result, path):
    import matplotlib.pyplot as plt

    profit_by_stock = result["profit_by_stock"]
    figure, axis = plt.subplots(figsize=(8.5, 4.6))
    for i, ticker in enumerate(sorted(profit_by_stock, key=profit_by_stock.get)):
        profit = profit_by_stock[ticker]
        axis.barh("RTX" if ticker == "0R2N" else ticker, profit, color="#2b6cb0" if ticker in CHIP_STOCKS else "#a0aec0")
        axis.text(max(profit, 0) + 800, i, f"${profit:,.0f}" if profit >= 0 else f"-${-profit:,.0f}", va="center", fontsize=9)
    axis.set_title("Profit from each stock", loc="left")
    axis.set_xticks([])
    axis.spines[["top", "right", "bottom"]].set_visible(False)
    figure.tight_layout()
    figure.savefig(path, dpi=150)
    plt.close(figure)


if __name__ == "__main__":
    results = run()
    for name in ["whole_portfolio", "without_nvidia", "without_chips", "same_money_in_spy", "corrected_whole_portfolio",
                 "corrected_without_chips"]:
        row = results[name]
        print(f"{name:<28} value ${row['value']:>9,.0f}   profit ${row['profit']:>9,.0f}   {row['yearly_return']:.1%} a year")
    print(f"{len(results['wrong_prices'])} of {results['trades']} trade prices do not match the market")
    (ROOT / "outputs" / "market_check.json").write_text(json.dumps(results, indent=2) + "\n", encoding="utf-8")
    draw_returns(results, ROOT / "figures" / "return_with_and_without_chips.png")
    draw_profit(results, ROOT / "figures" / "profit_by_stock.png")
