import math

import pytest

from config import INV
from finance import build_cashflows, evaluate, irr, npv, payback_years


def test_npv_discounts_each_year():
    assert npv(0.10, [-100, 110]) == pytest.approx(0.0)
    assert npv(0.0, [-100, 50, 60]) == pytest.approx(10.0)


def test_irr_simple_project():
    assert irr([-100, 110]) == pytest.approx(0.10, abs=1e-6)


def test_irr_is_nan_when_never_profitable():
    assert math.isnan(irr([-100, -10, -10]))


def test_payback_interpolates_within_year():
    assert payback_years([-100, 40, 40, 40]) == pytest.approx(2.5)
    assert math.isinf(payback_years([-100, 10, 10]))


def test_cell_replacement_lands_in_its_year():
    table = build_cashflows(4_000_000, INV)
    repl = table.set_index("Year")["Replacement_CAPEX"]
    assert repl[INV["replacement_year"]] == INV["replacement_cost"]
    assert repl.drop(INV["replacement_year"]).eq(0).all()
    assert len(table) == INV["project_life"]


def test_evaluate_is_consistent():
    r = evaluate(4_000_000, INV)
    assert r["cashflows"][0] == -INV["capex_eur"]
    assert npv(r["irr"], r["cashflows"]) == pytest.approx(0, abs=1)
