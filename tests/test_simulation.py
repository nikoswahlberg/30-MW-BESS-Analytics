import numpy as np
import pandas as pd

from config import FCR_D_UP_MIN_SOC, FCR_N_MIN_SOC, MAX_SOC, MIN_SOC
from fetch_and_simulate import run_soc_simulation


def random_prices(hours=500, seed=0):
    rng = np.random.default_rng(seed)
    return pd.DataFrame({
        "Price_Spot": rng.normal(60, 50, hours),
        "Price_FCR_N": rng.uniform(0, 40, hours),
        "Price_FCR_D_UP": rng.uniform(0, 30, hours),
        "Price_FCR_D_DOWN": rng.uniform(0, 30, hours),
        "Price_mFRR_UP": rng.uniform(0, 300, hours),
        "Price_mFRR_DOWN": rng.uniform(0, 100, hours),
    })


def test_soc_stays_within_limits():
    sim = run_soc_simulation(random_prices())
    assert sim["SoC_MWh"].between(MIN_SOC, MAX_SOC).all()
    assert len(sim) == 500


def test_low_soc_forces_recharge():
    # Only FCR-D up pays: each hour drains the battery until it must recharge.
    prices = random_prices(2000)
    prices[["Price_FCR_N", "Price_FCR_D_DOWN", "Price_mFRR_UP", "Price_mFRR_DOWN"]] = 0
    prices["Price_Spot"] = 50
    sim = run_soc_simulation(prices)
    low = sim["SoC_MWh"].shift(1) < FCR_D_UP_MIN_SOC
    assert low.any()
    assert (sim.loc[low, "Market_Selected"] == "CHARGING").all()
    assert np.allclose(sim.loc[low, "SoC_MWh"], FCR_N_MIN_SOC)
