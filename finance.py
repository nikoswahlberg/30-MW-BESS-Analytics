"""
Discounted cash-flow model: 20-year free cash flows, NPV, IRR and payback.
All functions are pure; parameters come from config.INV.
"""

import math

import numpy as np
import pandas as pd


def npv(rate: float, cashflows: list) -> float:
    """Net present value. cashflows[0] is the t=0 investment (negative)."""
    try:
        return sum(cf / (1.0 + rate) ** t for t, cf in enumerate(cashflows))
    except (OverflowError, ZeroDivisionError):
        return float("inf")


def _npv_derivative(rate: float, cashflows: list) -> float:
    try:
        return sum(-t * cf / (1.0 + rate) ** (t + 1) for t, cf in enumerate(cashflows))
    except (OverflowError, ZeroDivisionError):
        return 0.0


def irr(cashflows: list, guess: float = 0.05, tol: float = 1e-7,
        max_iter: int = 500) -> float:
    """
    Internal rate of return (Newton-Raphson). Returns NaN when no real IRR
    exists, i.e. the NPV never changes sign between −90 % and +200 %.
    """
    rate_min, rate_max = -0.9999, 10.0

    values = [npv(r, cashflows) for r in np.linspace(-0.9, 2.0, 30)]
    if len({math.copysign(1, v) for v in values if not math.isnan(v)}) < 2:
        return float("nan")

    rate = max(rate_min, min(guess, rate_max))
    for _ in range(max_iter):
        slope = _npv_derivative(rate, cashflows)
        if slope == 0:
            return float("nan")
        new_rate = max(rate_min, min(rate - npv(rate, cashflows) / slope, rate_max))
        if abs(new_rate - rate) < tol:
            return new_rate
        rate = new_rate
    return float("nan")


def payback_years(cashflows: list) -> float:
    """Undiscounted payback period in years; inf if the investment is never recovered."""
    cumulative = 0.0
    for t, cf in enumerate(cashflows):
        prev = cumulative
        cumulative += cf
        if t > 0 and cumulative >= 0:
            return (t - 1) + (abs(prev) / cf if cf else 0)
    return float("inf")


def build_cashflows(revenue_y1: float, params: dict) -> pd.DataFrame:
    """Yearly P&L and free cash flow over the project life (year 0 excluded)."""
    capex = params["capex_eur"]
    life = params["project_life"]
    repl_cost = params["replacement_cost"]
    repl_yr = params["replacement_year"]

    rows = []
    for yr in range(1, life + 1):
        gross_rev = (revenue_y1
                     * (1 - params["degradation"]) ** (yr - 1)
                     * (1 + params["revenue_growth"]) ** (yr - 1))
        opex = params["opex_fixed_eur"] + params["opex_var_pct"] * gross_rev
        ebitda = gross_rev - opex

        # Initial CAPEX depreciated straight-line; the cell replacement is
        # depreciated over the years remaining after it.
        depr = capex / params["depr_years"] if yr <= params["depr_years"] else 0.0
        if yr > repl_yr:
            depr += repl_cost / (life - repl_yr)

        ebit = ebitda - depr
        tax = max(0.0, ebit * params["corp_tax"])
        nopat = ebit - tax
        repl = repl_cost if yr == repl_yr else 0.0
        fcf = nopat + depr - repl

        rows.append({
            "Year": yr, "Gross_Revenue": gross_rev, "OPEX": opex,
            "EBITDA": ebitda, "Depreciation": depr, "EBIT": ebit,
            "Tax": tax, "NOPAT": nopat, "Replacement_CAPEX": repl,
            "Free_Cashflow": fcf,
        })

    df = pd.DataFrame(rows)
    df["Cumulative_FCF"] = df["Free_Cashflow"].cumsum() - capex
    return df


def evaluate(revenue_y1: float, params: dict) -> dict:
    """Run the DCF for one Year-1 revenue and return the table and headline metrics."""
    table = build_cashflows(revenue_y1, params)
    cfs = [-params["capex_eur"]] + table["Free_Cashflow"].tolist()
    return {
        "revenue_y1": revenue_y1,
        "table": table,
        "cashflows": cfs,
        "irr": irr(cfs),
        "npv": npv(params["wacc"], cfs),
        "payback": payback_years(cfs),
    }


def year1_revenue(hourly_revenue: pd.Series) -> float:
    """Model Year-1 revenue: simulated market income net of grid-charging costs."""
    return float(hourly_revenue.sum())
