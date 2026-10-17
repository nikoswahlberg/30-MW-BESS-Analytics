"""
2026 stress test of the BESS investment case — stress_test_2026.py
====================================================================
The published model values the battery on 2025 prices. This script checks how
the case holds up on H1-2026 reserve prices:

  1. Mean FCR-N, FCR-D up and FCR-D down capacity prices, H1 2025 vs H1 2026.
  2. Best-case capacity income: the full 30 MW sold every hour in the
     best-paying of the three markets (perfect hindsight, no SoC limits).
  3. The model's operational Year-1 revenue scaled by the change in (2), run
     through the repo's own 20-year DCF (build_cashflows, xirr, npv, payback).

Inputs: BESS_Analysis.xlsx (2025 prices and the SoC simulation) and
data/fcr_prices_2026H1.csv (Fingrid open data, datasets 317, 318 and 283).

The scaling is an order-of-magnitude check, not a re-simulation: it ignores
state-of-charge limits, aFRR and energy-market revenue.

Run:  python stress_test_2026.py
"""

import pandas as pd

from data_analytics import INV, build_cashflows, npv, payback_years, xirr

BESS_MW = 30
OPS_HAIRCUT = 0.20  # the same operational haircut as the workbook and dashboard
MARKETS = {
    "Price_FCR_N": "FCR-N",
    "Price_FCR_D_UP": "FCR-D up",
    "Price_FCR_D_DOWN": "FCR-D down",
}


def num(x: float, decimals: int) -> str:
    """European number format: space as thousands separator, comma as decimal mark."""
    s = f"{x:,.{decimals}f}".replace(",", " ").replace(".", ",")
    return s.replace("-", "\u2212")


def eur_m(x: float) -> str:
    return ("−" if x < 0 else "") + f"€{num(abs(x) / 1e6, 2)} M"


def load_h1_2025() -> pd.DataFrame:
    raw = pd.read_excel("BESS_Analysis.xlsx", sheet_name="Raw Price Data",
                        parse_dates=["Timestamp"]).set_index("Timestamp")
    return raw.loc[(raw.index >= "2025-01-01") & (raw.index < "2025-07-01"), list(MARKETS)]


def load_h1_2026() -> pd.DataFrame:
    df = pd.read_csv("data/fcr_prices_2026H1.csv", comment="#", index_col="timestamp")
    return df.rename(columns={"fcr_n": "Price_FCR_N", "fcr_d_up": "Price_FCR_D_UP",
                              "fcr_d_down": "Price_FCR_D_DOWN"})[list(MARKETS)]


def best_case_income(prices: pd.DataFrame) -> float:
    """EUR earned selling the full 30 MW every hour in the best-paying capacity market."""
    return float((prices.max(axis=1) * BESS_MW).sum())


def model_revenue_2025() -> float:
    """Year-1 revenue exactly as data_analytics.py derives it from the SoC simulation."""
    sim = pd.read_excel("BESS_Analysis.xlsx", sheet_name="SoC Simulation")
    return float(sim["Revenue_EUR"].clip(lower=0).sum())


def cashflows(revenue_y1: float, growth: float) -> list:
    params = dict(INV, revenue_growth=growth)
    return [-params["capex_eur"]] + build_cashflows(revenue_y1, params)["Free_Cashflow"].tolist()


def break_even_revenue(growth: float = 0.0) -> float:
    """Year-1 revenue at which the NPV at the model WACC is zero (bisection)."""
    lo, hi = 0.0, 10_000_000.0
    for _ in range(100):
        mid = (lo + hi) / 2
        if npv(INV["wacc"], cashflows(mid, growth)) < 0:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def main() -> None:
    h1_25, h1_26 = load_h1_2025(), load_h1_2026()

    print("Mean capacity price, EUR/MW/h    H1 2025   H1 2026    change")
    for col, name in MARKETS.items():
        a, b = h1_25[col].mean(), h1_26[col].mean()
        print(f"  {name:<28}{num(a, 2):>9}{num(b, 2):>10}{num((b / a - 1) * 100, 1):>9} %")

    inc_25, inc_26 = best_case_income(h1_25), best_case_income(h1_26)
    ratio = inc_26 / inc_25
    print(f"\nBest-case capacity income, 30 MW: H1 2025 {eur_m(inc_25)}, "
          f"H1 2026 {eur_m(inc_26)} ({num((ratio - 1) * 100, 1)} %, ratio {num(ratio, 3)})")

    ops_rev = model_revenue_2025() * (1 - OPS_HAIRCUT)
    cases = [
        ("Published: 2025 prices, +3 % a year", ops_rev, INV["revenue_growth"]),
        ("2025 prices, no growth", ops_rev, 0.0),
        ("H1-2026 price level, no growth", ops_rev * ratio, 0.0),
        ("H1-2026 price level, −5 % a year", ops_rev * ratio, -0.05),
    ]
    wacc_label = f"NPV @ {num(INV['wacc'] * 100, 0)} %"
    print(f"\n{'Scenario':<38}{'Year-1 rev.':>12}{'IRR':>9}{wacc_label:>12}{'Payback':>10}")
    for name, rev, growth in cases:
        cfs = cashflows(rev, growth)
        irr, value, pay = xirr(cfs), npv(INV["wacc"], cfs), payback_years(cfs)
        irr_s = "n/a" if irr != irr else f"{num(irr * 100, 1)} %"
        pay_s = "never" if pay == float("inf") else f"{num(pay, 1)} y"
        print(f"{name:<38}{eur_m(rev):>12}{irr_s:>9}{eur_m(value):>12}{pay_s:>10}")

    be = break_even_revenue()
    print(f"\nBreak-even Year-1 revenue at {num(INV['wacc'] * 100, 0)} % WACC, no growth: "
          f"{eur_m(be)} ({num(be / BESS_MW / 12, 0)} EUR per MW per month)")


if __name__ == "__main__":
    main()
