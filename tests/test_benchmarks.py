import pandas as pd
import pytest

from analyse import naive_spot_revenue
from config import BESS_MWH, CHG_EFF, DCH_EFF, MAX_SOC, MIN_SOC


def test_naive_spot_is_limited_by_stored_energy():
    # Ten expensive hours from 50 % SoC: only the energy above MIN_SOC can be sold.
    rev = naive_spot_revenue(pd.Series([100.0] * 10))
    sellable = (BESS_MWH * 0.5 - MIN_SOC) * DCH_EFF
    assert rev.sum() == pytest.approx(100 * sellable)
    assert rev.iloc[-1] == 0


def test_naive_spot_pays_for_recharging():
    rev = naive_spot_revenue(pd.Series([10.0, 10.0]))
    bought = (MAX_SOC - BESS_MWH * 0.5) / CHG_EFF
    assert rev.sum() == pytest.approx(-10 * bought)
