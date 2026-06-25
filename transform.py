"""
Transforms raw CSVs into the aggregated DataFrames the report needs.
Kept as pure functions so they're testable and reusable across reports.

This is the layer that would previously have lived in pivot tables and
SUMIF formulas scattered across 12 Excel tabs. Moving it here means
the logic is version-controlled, testable, and runs in milliseconds.
"""

import pandas as pd
import numpy as np
from pathlib import Path

DATA = Path(__file__).parent / "data"


def load_all() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    sales    = pd.read_csv(DATA / "sales.csv",    parse_dates=["date"])
    expenses = pd.read_csv(DATA / "expenses.csv", parse_dates=["date"])
    headcount= pd.read_csv(DATA / "headcount.csv",parse_dates=["date"])
    return sales, expenses, headcount


def monthly_pnl(sales: pd.DataFrame, expenses: pd.DataFrame) -> pd.DataFrame:
    """
    Builds a monthly P&L: revenue, total costs, gross profit, operating costs,
    EBITDA, and margin. Revenue is sales. Operating costs are all expenses
    except salaries (which become a separate line).
    """
    rev = (sales.groupby(sales["date"].dt.to_period("M"))["amount"]
                .sum().rename("revenue"))

    salary = (expenses[expenses["category"] == "Salaries"]
              .groupby(expenses["date"].dt.to_period("M"))["amount"]
              .sum().rename("salaries"))

    opex = (expenses[expenses["category"] != "Salaries"]
            .groupby(expenses["date"].dt.to_period("M"))["amount"]
            .sum().rename("opex"))

    df = pd.concat([rev, salary, opex], axis=1).fillna(0)
    df.index = df.index.to_timestamp()
    df["total_costs"] = df["salaries"] + df["opex"]
    df["gross_profit"] = df["revenue"] - df["salaries"]
    df["ebitda"]       = df["revenue"] - df["total_costs"]
    df["ebitda_margin"]= (df["ebitda"] / df["revenue"].replace(0, np.nan) * 100).round(1)
    df["mom_growth"]   = df["revenue"].pct_change() * 100

    return df.reset_index().rename(columns={"index": "month", "date": "month"})


def dept_expense_summary(expenses: pd.DataFrame) -> pd.DataFrame:
    """YTD expense breakdown by department and category."""
    return (
        expenses.groupby(["department", "category"])["amount"]
        .sum()
        .unstack(fill_value=0)
        .reset_index()
    )


def revenue_by_product(sales: pd.DataFrame) -> pd.DataFrame:
    """Revenue split and transaction count by product."""
    df = (
        sales.groupby("product")
        .agg(revenue=("amount", "sum"), transactions=("sale_id", "count"))
        .reset_index()
        .sort_values("revenue", ascending=False)
    )
    df["revenue_share"] = (df["revenue"] / df["revenue"].sum() * 100).round(1)
    return df


def headcount_cost_ratio(
    expenses: pd.DataFrame, headcount: pd.DataFrame
) -> pd.DataFrame:
    """Cost per head by department, useful for efficiency benchmarking."""
    total_exp = (
        expenses.groupby("department")["amount"].sum()
        .reset_index().rename(columns={"amount": "total_expense"})
    )
    avg_hc = (
        headcount.groupby("department")["headcount"].mean()
        .reset_index().rename(columns={"headcount": "avg_headcount"})
    )
    df = total_exp.merge(avg_hc, on="department")
    df["cost_per_head"] = (df["total_expense"] / df["avg_headcount"]).round(0)
    df["total_expense"] = df["total_expense"].round(0)
    return df.sort_values("total_expense", ascending=False)


def ytd_kpis(pnl: pd.DataFrame) -> dict:
    return {
        "ytd_revenue":     round(pnl["revenue"].sum(), 0),
        "ytd_ebitda":      round(pnl["ebitda"].sum(), 0),
        "avg_ebitda_margin": round(pnl["ebitda_margin"].mean(), 1),
        "best_month":      pnl.loc[pnl["revenue"].idxmax(), "month"].strftime("%b %Y"),
        "revenue_growth":  round(
            (pnl["revenue"].iloc[-1] - pnl["revenue"].iloc[0])
            / pnl["revenue"].iloc[0] * 100, 1
        ),
    }
