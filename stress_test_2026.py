"""
2026 stress test: does the investment case survive H1-2026 reserve prices?

  1. Mean FCR-N, FCR-D up and FCR-D down capacity prices, H1 2025 vs H1 2026.
  2. Best-case capacity income: the full 30 MW sold every hour in the
     best-paying of the three markets (perfect hindsight, no SoC limits).
  3. The operational Year-1 revenue scaled by the change in (2), run through
     the same 20-year DCF as the workbook.

Inputs: outputs/BESS_Analysis.xlsx (2025 prices and simulation) and
data/fcr_prices_2026H1.csv (Fingrid datasets 317, 318 and 283). Needs no API
keys or database.

The scaling is an order-of-magnitude check, not a re-simulation: it ignores
state-of-charge limits, aFRR and energy-market revenue.

Run:  python stress_test_2026.py
"""

import math
from pathlib import Path

import pandas as pd

from config import ANALYSIS_FILE, BESS_MW, INV, OPS_HAIRCUT
from finance import evaluate, year1_revenue

PRICES_2026 = Path(__file__).parent / "data" / "fcr_prices_2026H1.csv"
MARKETS = {
    "Price_FCR_N": "FCR-N",
    "Price_FCR_D_UP": "FCR-D up",
    "Price_FCR_D_DOWN": "FCR-D down",
}


def eur_m(x: float) -> str:
    return f"{'-' if x < 0 else ''}€{abs(x) / 1e6:.2f} M"


def load_h1_2025() -> pd.DataFrame:
    raw = pd.read_excel(ANALYSIS_FILE, sheet_name="Raw Price Data",
                        parse_dates=["Timestamp"]).set_index("Timestamp")
    return raw.loc[(raw.index >= "2025-01-01") & (raw.index < "2025-07-01"), list(MARKETS)]


def load_h1_2026() -> pd.DataFrame:
    df = pd.read_csv(PRICES_2026, comment="#", index_col="timestamp")
    return df.rename(columns={"fcr_n": "Price_FCR_N", "fcr_d_up": "Price_FCR_D_UP",
                              "fcr_d_down": "Price_FCR_D_DOWN"})[list(MARKETS)]


def best_case_income(prices: pd.DataFrame) -> float:
    """€ earned selling the full capacity every hour in the best-paying capacity market."""
    return float((prices.max(axis=1) * BESS_MW).sum())


def model_revenue_2025() -> float:
    """Year-1 revenue exactly as analyse.py derives it from the simulation."""
    sim = pd.read_excel(ANALYSIS_FILE, sheet_name="SoC Simulation")
    return year1_revenue(sim["Revenue_EUR"])


def break_even_revenue(growth: float = 0.0) -> float:
    """Year-1 revenue at which the NPV at the model WACC is zero (bisection)."""
    params = dict(INV, revenue_growth=growth)
    lo, hi = 0.0, 10_000_000.0
    for _ in range(100):
        mid = (lo + hi) / 2
        if evaluate(mid, params)["npv"] < 0:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def main() -> None:
    h1_25, h1_26 = load_h1_2025(), load_h1_2026()

    print("Mean capacity price (€/MW/h)   H1 2025   H1 2026   change")
    for col, name in MARKETS.items():
        a, b = h1_25[col].mean(), h1_26[col].mean()
        print(f"  {name:<27}{a:>9.2f}{b:>10.2f}{(b / a - 1) * 100:>8.1f} %")

    inc_25, inc_26 = best_case_income(h1_25), best_case_income(h1_26)
    ratio = inc_26 / inc_25
    print(f"\nBest-case capacity income, {BESS_MW} MW: H1 2025 {eur_m(inc_25)}, "
          f"H1 2026 {eur_m(inc_26)} ({(ratio - 1) * 100:.1f} %, ratio {ratio:.3f})")

    ops_rev = model_revenue_2025() * (1 - OPS_HAIRCUT)
    growth = INV["revenue_growth"]
    cases = [
        (f"Published: 2025 prices, +{growth:.0%} a year", ops_rev, growth),
        ("2025 prices, no growth", ops_rev, 0.0),
        ("H1-2026 price level, no growth", ops_rev * ratio, 0.0),
        ("H1-2026 price level, -5% a year", ops_rev * ratio, -0.05),
    ]
    wacc = f"{INV['wacc']:.0%}"
    print(f"\n{'Scenario':<38}{'Year-1 rev.':>12}{'IRR':>9}{'NPV @ ' + wacc:>12}{'Payback':>10}")
    for name, rev, g in cases:
        r = evaluate(rev, dict(INV, revenue_growth=g))
        irr_s = "n/a" if math.isnan(r["irr"]) else f"{r['irr']:.1%}"
        pay_s = "never" if math.isinf(r["payback"]) else f"{r['payback']:.1f} y"
        print(f"{name:<38}{eur_m(rev):>12}{irr_s:>9}{eur_m(r['npv']):>12}{pay_s:>10}")

    be = break_even_revenue()
    print(f"\nBreak-even Year-1 revenue at {wacc} WACC, no growth: "
          f"{eur_m(be)} (€{be / BESS_MW / 12:,.0f} per MW per month)")


if __name__ == "__main__":
    main()
