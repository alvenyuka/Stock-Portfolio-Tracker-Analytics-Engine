"""Tests for the comparison with the market, and for the numbers in the README and notes."""
import datetime as dt
import json
from pathlib import Path

import pytest

from market_check import find_wrong_prices, measure, reprice, run, with_dividends, without

ROOT = Path(__file__).resolve().parent.parent
START, END = dt.date(2020, 1, 1), dt.date(2021, 1, 1)
MARKET = {("AAA", "2020-01-01"): {"low": 9.0, "high": 11.0, "close": 10.0},
          ("SPY", "2020-01-01"): {"low": 95.0, "high": 105.0, "close": 100.0}}


@pytest.fixture
def trade():
    return {"date": START, "kind": "buy", "ticker": "AAA", "price": 20.0, "units": 5.0, "amount": 100.0}


@pytest.fixture(scope="module")
def results():
    return run()


def test_price_outside_the_range_is_found(trade):
    assert len(find_wrong_prices([trade], MARKET)) == 1
    assert find_wrong_prices([{**trade, "price": 11.05}], MARKET) == []  # within 1%


def test_repricing_keeps_the_dollars(trade):
    corrected = reprice([trade], MARKET)[0]
    assert (corrected["amount"], corrected["units"]) == (100.0, 10.0)
    in_fund = reprice([trade], MARKET, "SPY")[0]
    assert (in_fund["ticker"], in_fund["units"]) == ("SPY", 1.0)


def test_measure_by_hand(trade):
    result = measure([trade], {"AAA": 30.0}, END)
    assert result["value"] == 150 and result["profit"] == 50
    assert result["yearly_return"] == pytest.approx(0.5, abs=0.005)  # 366 days


def test_sale_reduces_the_value_but_counts_as_profit(trade):
    sale = {**trade, "kind": "sell", "units": 2.0, "amount": 60.0}
    result = measure([trade, sale], {"AAA": 30.0}, END)
    assert result["value"] == 90 and result["profit"] == 50


def test_without(trade):
    assert without([trade], ["AAA"]) == []


def test_saved_results_match_a_fresh_run(results):
    saved = json.loads((ROOT / "outputs" / "market_check.json").read_text(encoding="utf-8"))
    assert saved["wrong_prices"] == results["wrong_prices"]
    for name, value in results.items():
        if isinstance(value, dict):
            assert saved[name] == pytest.approx(value), name


def test_dividends_raise_the_return(trade):
    market = {("AAA", "2020-01-01"): {"close_with_dividends": 8.0}, ("AAA", "2021-01-01"): {"close_with_dividends": 10.0}}
    assert with_dividends([trade], market, END) == pytest.approx(0.25, abs=0.005)


def test_profits_add_up(results):
    assert sum(results["profit_by_stock"].values()) == pytest.approx(results["whole_portfolio"]["profit"])


def assert_says(file_name, phrases):
    text = " ".join((ROOT / file_name).read_text(encoding="utf-8").split())
    for phrase in phrases:
        assert phrase in text, f"{file_name} should say: {phrase}"


def test_readme_numbers(results):
    whole, chips = results["whole_portfolio"], results["without_chips"]
    fund, corrected = results["same_money_in_spy"], results["corrected_whole_portfolio"]
    profit = results["profit_by_stock"]
    options = json.loads((ROOT / "outputs" / "scenarios.json").read_text(encoding="utf-8"))["scenarios"]
    dividends = results["return_with_dividends"]
    each, sector = options["No holding above 20%"], options["Semiconductors capped at 40%"]
    phrases = [
        f"**{whole['yearly_return']:.1%} a year**",
        f"made {(profit['NVDA'] + profit['AMD']) / whole['profit']:.0%} of the profit",
        f"the other 14 stocks returned **{chips['yearly_return']:.1%} a year**",
        f"returned **{fund['yearly_return']:.1%}**",
        f"without NVIDIA {results['without_nvidia']['yearly_return']:.1%}",
        f"fell from {whole['yearly_return']:.1%} to {results['without_nvidia']['yearly_return']:.1%}, then to {chips['yearly_return']:.1%}",
        f"NVIDIA made ${profit['NVDA']:,.0f} and AMD ${profit['AMD']:,.0f}",
        f"Boeing lost ${-profit['BA']:,.0f}",
        f"worth ${whole['value']:,.0f} and has made ${whole['profit']:,.0f}",
        f"{len(results['wrong_prices'])} of the {results['trades']} trade prices",
        f"the return is {corrected['yearly_return']:.1%} a year",
        f"costs ${each['total_cost'] - sector['total_cost']:,.0f} more",
        f"{dividends['without_chips']:.1%} a year and SPY {dividends['same_money_in_spy']:.1%}",
    ]
    for label, option in zip(["Do nothing", "Limit NVIDIA to 25%", "Limit every stock to 20%", "Limit chip companies to 40%"],
                             options.values()):
        cost = f"${option['total_cost']:,.0f}" if option["total_cost"] else "0"
        phrases.append(f"| {label} | {option['largest_holding_share']:.1%} | {option['semiconductor_share']:.1%} | ${option['semiconductor_shock_loss']:,.0f} | {cost} |")
    assert_says("README.md", phrases)
    assert sorted(profit.values())[-3] < 10_000  # "No other stock made more than $10,000"


def test_notes_table(results):
    rows = {"Whole portfolio": "whole_portfolio", "Without NVIDIA": "without_nvidia",
            "Without NVIDIA and AMD": "without_chips", "Same money in SPY": "same_money_in_spy",
            "Whole portfolio, prices corrected": "corrected_whole_portfolio",
            "Without NVIDIA and AMD, prices corrected": "corrected_without_chips"}
    phrases = []
    for label, key in rows.items():
        row = results[key]
        dividends = results["return_with_dividends"].get(key)
        last = f" {dividends:.1%} |" if dividends else " |"
        phrases.append(f"| {label} | ${row['value']:,.0f} | ${row['profit']:,.0f} | {row['yearly_return']:.1%} |{last}")
    assert_says("docs/TECHNICAL_NOTES.md", phrases)
