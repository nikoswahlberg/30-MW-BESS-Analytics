# Methodology

How the model turns market prices into an investment case. All parameters
live in [`config.py`](../config.py).

## 1. Markets

The battery picks one market per hour: the one that pays the most among the
markets it can serve at its current state of charge (SoC).

**Capacity markets**: paid every hour the SoC is inside the product's window.

| Market | SoC window | Paid |
|---|---|---|
| FCR-N | 35–65 % (12.6–23.4 MWh) | €/MW/h |
| FCR-D up | ≥ 10 MWh (20 min at full power) | €/MW/h |
| FCR-D down | ≤ 75 % (27.0 MWh) | €/MW/h |

FCR-D activations shift the SoC by a small expected amount (2.5 % of the
hour up, 1.0 % down).

**Energy markets**: paid per MWh actually delivered.

| Market | Rule | Paid |
|---|---|---|
| Spot arbitrage | Discharge when spot > €80/MWh, assuming recharge at €30/MWh | €/MWh |
| mFRR up | Fingrid activates ~12 % of hours, ~20 min each | €/MWh |
| mFRR down | Fingrid activates ~6 % of hours, ~20 min each | €/MWh |

mFRR revenue is scaled by these activation probabilities. Without the
scaling, mFRR revenue would be overstated 5–10×.

**SoC rules**

- Operating range 10–90 % (3.6–32.4 MWh).
- Spot and mFRR discharge only use energy above the FCR-N floor (12.6 MWh), so
  the battery can keep offering FCR the next hour.
- Below the FCR-D up minimum (10 MWh) the battery recharges from the grid at
  spot price.
- Year-1 revenue is the simulated income **net of these charging costs**.

**Benchmarks in the charts.** Two naive strategies are shown next to the
simulation:

- **Naive spot:** discharge at full power whenever spot > €50/MWh and energy
  is left; recharge at full power whenever spot < €30/MWh.
- **Naive FCR-D up:** offer the full 30 MW every hour, ignoring SoC.

## 2. Investment model

A 20-year unlevered DCF ([`finance.py`](../finance.py)).

| Parameter | Value | Source / rationale |
|---|---|---|
| CAPEX | €12 M (€400/kW) | Ember, "How cheap is battery storage", Jan 2026 |
| OPEX | €180k/yr fixed + 0.5 % of revenue | Typical BESS O&M range |
| Revenue growth | 3 % a year | Fingrid forecast of +134 % reserve demand over 5 years |
| Degradation | 2 % a year | LFP chemistry |
| Cell replacement | €3.5 M in year 12 | Cells only; inverters and balance of system retained |
| WACC | 8 % | Infrastructure equity target |
| Corporation tax | 20 % | Finland |
| Depreciation | 10 years straight-line | Replacement depreciated over the remaining life |
| Operational haircut | −20 % of simulated revenue | Bidding friction, ~92 % availability, minimum bid volumes |

The workbook reports two cases. The **model maximum** uses simulated revenue
as is. The **operational estimate** applies the 20 % haircut and is the
headline everywhere: README, dashboard, and the Base case of the Scenarios
sheet.

**Scenarios** (on the operational revenue):

| | Bear | Base | Bull |
|---|---:|---:|---:|
| CAPEX | +33 % | — | −20 % |
| Revenue | −25 % | — | +25 % |
| WACC | 10 % | 8 % | 7 % |

**Benchmarks**

- 3–7 % unlevered IRR for Western-EU merchant BESS (Capstone DC, Nov 2025).
- €40,700/MW/month achieved by a Finnish BESS in H2 2023, under exceptional
  market conditions (Capalo AI, Oct 2024).

## 3. 2026 stress test

[`stress_test_2026.py`](../stress_test_2026.py) compares H1-2025 with H1-2026
FCR prices ([`data/fcr_prices_2026H1.csv`](../data/fcr_prices_2026H1.csv)):

1. Compute the income from selling the full 30 MW every hour in the
   best-paying FCR market, for both half-years.
2. Scale the operational Year-1 revenue by the ratio between them (0.325).
3. Re-run the same DCF.

It is an order-of-magnitude check, not a re-simulation.

## 4. Limitations

1. **Perfect foresight.** The optimiser knows every price in advance. Real
   dispatch is typically 10–25 % lower; the 20 % haircut stands in for this.
2. **One market per hour.** Real operators split capacity across markets
   within the same hour, which would add some mFRR revenue.
3. **Fixed FCR activation.** FCR-D activation is a constant fraction. In
   volatile years it can reach 4–6 %, which would raise recharge costs a little.
4. **Missing spot hours.** 24 hours are missing from ENTSO-E around the DST
   clock changes. They are treated as €0/MWh, which has a negligible effect.
5. **No expansion option.** A possible doubling to 60 MW on the same site is
   not modelled.
6. **Revenue growth.** The +3 % a year assumption is contradicted by 2026
   prices, which fell 59–78 %. See the stress test.

## 5. Data note

Fingrid dataset 245 is a wind-power **generation forecast** (MW), not a price.
Finnish day-ahead prices are not published by Fingrid and must come from
ENTSO-E.
