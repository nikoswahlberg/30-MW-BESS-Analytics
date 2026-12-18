"""
Shared parameters for the BESS pipeline: the battery, the market rules,
the investment model and where outputs go. Change a number here and every
script picks it up.
"""

from pathlib import Path

# ---------------------------------------------------------------------------
# Analysis period and output location
# ---------------------------------------------------------------------------
YEAR = 2025
OUTPUT_DIR = Path(__file__).parent / "outputs"
ANALYSIS_FILE = OUTPUT_DIR / "BESS_Analysis.xlsx"
DASHBOARD_FILE = OUTPUT_DIR / "BESS_Dashboard.xlsx"

# ---------------------------------------------------------------------------
# Battery
# ---------------------------------------------------------------------------
BESS_MW = 30
BESS_MWH = 36

MIN_SOC = BESS_MWH * 0.10            #  3.6 MWh
MAX_SOC = BESS_MWH * 0.90            # 32.4 MWh
CHG_EFF = 0.95
DCH_EFF = 0.95

# ---------------------------------------------------------------------------
# Market rules
# ---------------------------------------------------------------------------
# State-of-charge window in which each FCR product can be offered
FCR_D_UP_MIN_SOC = BESS_MW * (20 / 60)   # 10.0 MWh: 20 min at full power
FCR_N_MIN_SOC = BESS_MWH * 0.35          # 12.6 MWh
FCR_N_MAX_SOC = BESS_MWH * 0.65          # 23.4 MWh
FCR_D_DOWN_MAX_SOC = BESS_MWH * 0.75     # 27.0 MWh

# Spot arbitrage thresholds (€/MWh)
SPOT_DISCHARGE_MIN = 80
SPOT_CHARGE_MAX = 30
MFRR_MIN_PREMIUM = 1.10   # mFRR up must pay at least 110 % of spot

# Expected FCR-D activation, used only for state-of-charge drift
FCR_D_UP_ACT_FRAC = 0.025
FCR_D_UP_ACT_MIN = 15
FCR_D_DOWN_ACT_FRAC = 0.010
FCR_D_DOWN_ACT_MIN = 15

# mFRR is an activation market: Fingrid decides when to dispatch. Revenue is
# scaled by the share of hours it activates (typical Nordic range 8–18 % up)
# and an average activation of 20 minutes.
MFRR_UP_ACT_PROB = 0.12
MFRR_UP_ACT_MIN = 20
MFRR_DOWN_ACT_PROB = 0.06
MFRR_DOWN_ACT_MIN = 20

# Fingrid Open Data datasets (https://data.fingrid.fi)
FINGRID_DATASETS = {
    "FCR_N":      {"id": "317", "unit": "€/MW/h", "resample": None},
    "FCR_D_UP":   {"id": "318", "unit": "€/MW/h", "resample": None},
    "FCR_D_DOWN": {"id": "283", "unit": "€/MW/h", "resample": None},
    "mFRR_UP":    {"id": "244", "unit": "€/MWh",  "resample": "mean"},
    "mFRR_DOWN":  {"id": "106", "unit": "€/MWh",  "resample": "mean"},
}

# ---------------------------------------------------------------------------
# Investment model
# ---------------------------------------------------------------------------
# The simulation assumes perfect foresight and 100 % availability. Real
# dispatch is typically 10–25 % lower (bidding friction, ~92 % availability,
# minimum bid volumes), so all headline metrics use revenue × (1 − haircut).
OPS_HAIRCUT = 0.20

INV = {
    "capex_eur":        12_000_000,   # €400/kW installed (Ember, Jan 2026)
    "opex_fixed_eur":      180_000,   # fixed O&M per year (1.5 % of CAPEX)
    "opex_var_pct":          0.005,   # variable O&M, share of revenue
    "replacement_year":         12,   # cell replacement year
    "replacement_cost":  3_500_000,   # cells only; inverters and BOS retained
    "project_life":             20,   # years
    "wacc":                   0.08,   # discount rate
    "corp_tax":               0.20,   # Finnish corporate tax
    "depr_years":               10,   # straight-line depreciation period
    "revenue_growth":         0.03,   # nominal revenue growth per year
    "degradation":            0.02,   # capacity loss per year (LFP)
    "scenarios": {
        "Bear": {"capex_mult": 1.33, "rev_mult": 0.75, "wacc": 0.10},
        "Base": {"capex_mult": 1.00, "rev_mult": 1.00, "wacc": 0.08},
        "Bull": {"capex_mult": 0.80, "rev_mult": 1.25, "wacc": 0.07},
    },
}
