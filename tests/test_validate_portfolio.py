"""Break a copy of the workbook in different ways and check that the validator names the broken figure."""
import os
import shutil
import stat
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

from xlsx_surgery import ref, set_cached_value

REPO = Path(__file__).resolve().parent.parent
WORKBOOK = REPO / "Stock Portfolio.xlsx"
SCRIPT = REPO / "validate_portfolio.py"

# Analytics sheet
ROW_TOTALS = 6              # cost basis, market value, P&L, return, IRR, holdings
COL_MARKET_VALUE = 2
COL_IRR = 5
ROW_FIRST_STOCK = 10
COL_STOCK_WEIGHT = 6
COL_REALISED = 9
ROW_HHI = 39
COL_HHI = 4
# Dashboard sheet
ROW_FIRST_HOLDING = 7
COL_UNITS = 4
# Portfolio Series sheet
ROW_VOLATILITY = 14


def run(workbook: Path):
    r = subprocess.run(
        [sys.executable, str(SCRIPT), str(workbook)],
        capture_output=True, text=True, cwd=REPO,
    )
    return r.returncode, r.stdout + r.stderr


def committed_workbook(tmp_path):
    """The workbook as committed, so an unfinished edit on my computer can't affect the tests."""
    out = tmp_path / "committed.xlsx"
    r = subprocess.run(
        ["git", "show", f"HEAD:{WORKBOOK.name}"],
        cwd=REPO, capture_output=True,
    )
    if r.returncode == 0 and r.stdout:
        out.write_bytes(r.stdout)
    else:
        shutil.copyfile(WORKBOOK, out)
    os.chmod(out, stat.S_IWRITE | stat.S_IREAD)
    return out


@pytest.fixture
def book(tmp_path):
    """A writable copy of the committed workbook for one test to damage."""
    counter = {"n": 0}

    def _copy():
        counter["n"] += 1
        base = committed_workbook(tmp_path)
        dst = tmp_path / f"book{counter['n']}.xlsx"
        shutil.copyfile(base, dst)
        os.chmod(dst, stat.S_IWRITE | stat.S_IREAD)
        return dst
    return _copy


@pytest.fixture
def clean_book(tmp_path):
    """The committed workbook, unmodified."""
    return committed_workbook(tmp_path)


def edit(path: Path, sheet: str, edits: dict, *, as_error: bool = False):
    """Change stored values in a copy of the workbook."""
    for (row, col), value in edits.items():
        set_cached_value(path, sheet, ref(row, col), value, as_error=as_error)


# Holdings and totals

def test_broken_market_value_total_is_caught(book):
    """Change the portfolio total so it no longer equals the sum of holdings."""
    wb = book()
    edit(wb, "Analytics", {(ROW_TOTALS, COL_MARKET_VALUE): 1})
    code, out = run(wb)
    assert code == 1, out
    assert "total market value = sum of holdings" in out
    assert "FAIL" in out


def test_failure_says_how_far_off_it_is(book):
    wb = book()
    edit(wb, "Analytics", {(ROW_TOTALS, COL_MARKET_VALUE): 1})
    _, out = run(wb)
    assert "differs by" in out


def test_a_single_holding_weight_error_is_caught(book):
    wb = book()
    edit(wb, "Analytics", {(ROW_FIRST_STOCK, COL_STOCK_WEIGHT): 0.99})
    code, out = run(wb)
    assert code == 1, out
    assert "weights sum to 100%" in out or "weight = market value / total" in out


# Concentration

def test_broken_hhi_is_caught(book):
    wb = book()
    edit(wb, "Analytics", {(ROW_HHI, COL_HHI): 0.5})
    code, out = run(wb)
    assert code == 1, out
    assert "HHI = sum of squared sector weights" in out


def test_effective_positions_uses_holding_weights_not_sector_weights(clean_book):
    code, out = run(clean_book)
    assert code == 0, out
    assert "effective positions = 1 / HHI of holding weights" in out


# CAPM and risk ratios

def test_broken_capm_expected_return_is_caught(book):
    wb = book()
    edit(wb, "Risk Analytics", {(10, 3): 0.5})
    code, out = run(wb)
    assert code == 1, out
    assert "CAPM expected return" in out


def test_broken_sharpe_is_caught(book):
    wb = book()
    edit(wb, "Risk Analytics", {(18, 3): 99})
    code, out = run(wb)
    assert code == 1, out
    assert "Sharpe" in out


def test_a_cell_in_error_is_caught_and_explained(book):
    """Put a division by zero in the Calmar cell."""
    wb = book()
    edit(wb, "Risk Analytics", {(20, 3): "#DIV/0!"}, as_error=True)
    code, out = run(wb)
    assert code == 1, out
    assert "Calmar" in out
    assert "not a number" in out


# Defects this workbook really had

def test_sales_added_instead_of_netted_is_caught(book):
    """An early version added sales to the units held."""
    wb = book()
    edit(wb, "Dashboard", {(ROW_FIRST_HOLDING, COL_UNITS): 107.16})
    code, out = run(wb)
    assert code == 1, out
    assert "units = bought - sold" in out


def test_a_wrong_realised_pnl_is_caught(book):
    wb = book()
    edit(wb, "Analytics", {(ROW_FIRST_STOCK, COL_REALISED): 0})
    code, out = run(wb)
    assert code == 1, out
    assert "realised P&L = proceeds - units sold x average cost" in out


def test_a_wrong_portfolio_irr_is_caught(book):
    """An early version spread the return over a fixed seven years."""
    wb = book()
    edit(wb, "Analytics", {(ROW_TOTALS, COL_IRR): 0.1259})
    code, out = run(wb)
    assert code == 1, out
    assert "portfolio annual return = XIRR" in out


def test_a_volatility_not_measured_from_prices_is_caught(book):
    """An early version used beta x 0.155."""
    wb = book()
    edit(wb, "Portfolio Series", {(ROW_VOLATILITY, 2): 0.2283})
    code, out = run(wb)
    assert code == 1, out
    assert "volatility = sample stdev of daily returns" in out


def test_m_squared_with_a_typed_market_volatility_is_caught(book):
    """An early version used a typed 0.155 for SPY."""
    wb = book()
    set_cached_value(wb, "Risk Analytics", "C68", 0.13040126424634657)
    code, out = run(wb)
    assert code == 1, out
    assert "M-squared = Sharpe x SPY volatility" in out


def test_a_wrong_money_at_risk_figure_is_caught(book):
    wb = book()
    set_cached_value(wb, "Risk Analytics", "C74", 30000.0)
    code, out = run(wb)
    assert code == 1, out
    assert "loss if the largest industry fell by the shock input" in out


def test_betas_listed_in_a_different_order_are_caught(book):
    wb = book()
    set_cached_value(wb, "Risk Analytics", "B39", "GOOG")
    code, out = run(wb)
    assert code == 1, out
    assert "betas matched by ticker" in out


# The unmodified workbook, and input handling

def test_the_committed_workbook_reconciles(clean_book):
    code, out = run(clean_book)
    assert code == 0, out
    assert "worked out again and matched" in out


def test_missing_file_is_reported_clearly(tmp_path):
    code, out = run(tmp_path / "nope.xlsx")
    assert code != 0
    assert "workbook not found" in out


def test_workbook_without_the_expected_sheets_is_reported_clearly(book):
    wb = book()
    b = openpyxl.load_workbook(wb)
    del b["Analytics"]
    b.save(wb)
    b.close()
    code, out = run(wb)
    assert code != 0
    assert "Analytics" in out
