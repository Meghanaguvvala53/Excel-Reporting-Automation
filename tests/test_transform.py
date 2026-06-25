"""Tests for the transformation layer."""

import sys
import pytest
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import date

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from transform import (
    monthly_pnl, dept_expense_summary,
    revenue_by_product, headcount_cost_ratio, ytd_kpis,
)


def make_sales(n=12):
    dates = pd.date_range("2024-01-01", periods=n, freq="MS").repeat(5)
    return pd.DataFrame({
        "sale_id":    [f"S{i:04d}" for i in range(len(dates))],
        "date":       dates,
        "department": "Sales",
        "region":     "North America",
        "product":    ["Pro Licence", "Enterprise Licence", "Support Pack",
                       "Training", "Consulting"] * n,
        "amount":     np.random.default_rng(1).uniform(500, 5000, len(dates)),
        "rep":        "Rep_01",
    })


def make_expenses(n=12):
    dates = pd.date_range("2024-01-01", periods=n, freq="MS").repeat(6)
    cats  = ["Salaries", "Software", "Travel",
             "Marketing Spend", "Office", "Legal"] * n
    depts = ["Sales"] * len(dates)
    return pd.DataFrame({
        "expense_id": [f"E{i:04d}" for i in range(len(dates))],
        "date":       dates,
        "department": depts,
        "category":   cats,
        "amount":     np.random.default_rng(2).uniform(1000, 50000, len(dates)),
        "approved":   "Yes",
    })


def make_headcount():
    dates = pd.date_range("2024-01-01", periods=12, freq="MS")
    return pd.DataFrame({
        "date":       dates,
        "department": "Sales",
        "headcount":  25,
        "avg_salary": 110000.0,
    })


@pytest.fixture
def sales():
    return make_sales()


@pytest.fixture
def expenses():
    return make_expenses()


@pytest.fixture
def headcount():
    return make_headcount()


def test_monthly_pnl_has_12_rows(sales, expenses):
    pnl = monthly_pnl(sales, expenses)
    assert len(pnl) == 12


def test_ebitda_is_revenue_minus_total_costs(sales, expenses):
    pnl = monthly_pnl(sales, expenses)
    expected = (pnl["revenue"] - pnl["total_costs"]).round(1)
    assert np.allclose(pnl["ebitda"].round(1), expected, atol=0.1)


def test_gross_profit_excludes_opex(sales, expenses):
    pnl = monthly_pnl(sales, expenses)
    # gross profit = revenue - salaries only
    assert (pnl["gross_profit"] >= pnl["ebitda"]).all()


def test_ebitda_margin_is_finite(sales, expenses):
    pnl = monthly_pnl(sales, expenses)
    assert pnl["ebitda_margin"].notna().all()
    assert np.isfinite(pnl["ebitda_margin"]).all()


def test_revenue_by_product_shares_sum_100(sales):
    prod = revenue_by_product(sales)
    assert abs(prod["revenue_share"].sum() - 100.0) < 0.5


def test_revenue_by_product_sorted_desc(sales):
    prod = revenue_by_product(sales)
    assert prod["revenue"].is_monotonic_decreasing


def test_cost_per_head_positive(expenses, headcount):
    cph = headcount_cost_ratio(expenses, headcount)
    assert (cph["cost_per_head"] > 0).all()


def test_ytd_kpis_keys(sales, expenses):
    pnl  = monthly_pnl(sales, expenses)
    kpis = ytd_kpis(pnl)
    for key in ["ytd_revenue", "ytd_ebitda", "avg_ebitda_margin",
                "best_month", "revenue_growth"]:
        assert key in kpis


def test_ytd_revenue_equals_sum(sales, expenses):
    pnl  = monthly_pnl(sales, expenses)
    kpis = ytd_kpis(pnl)
    assert abs(kpis["ytd_revenue"] - pnl["revenue"].sum()) < 1.0
