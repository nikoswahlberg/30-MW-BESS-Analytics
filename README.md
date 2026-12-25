# BESS Revenue & Investment Model: Finland

How much can a **30 MW / 36 MWh battery** earn in Finland's electricity
reserve markets, and is it worth building?

This project goes from real market prices to an investment decision:

1. It fetches a year of hourly prices.
2. It simulates the battery hour by hour, within its state-of-charge limits.
3. It values the result with a 20-year DCF.

![State of charge and market chosen each day, 2025](outputs/BESS_SoC_Profile_2025.png)

## Key results

On 2025 prices the battery looks like an excellent investment. On 2026
prices it no longer does. Finnish FCR capacity prices fell **59–78 %** in a
year, and at that level the project does not earn its 8 % cost of capital.

| Scenario | Year-1 revenue | IRR | NPV @ 8 % | Payback |
|---|---:|---:|---:|---:|
| 2025 prices, +3 % a year (model case) | €4.71 M | 32.4 % | €26.4 M | 3.1 y |
| 2025 prices, no growth | €4.71 M | 29.4 % | €19.1 M | 3.2 y |
| H1-2026 prices, no growth | €1.53 M | 4.3 % | −€2.6 M | 10.0 y |
| H1-2026 prices, −5 % a year | €1.53 M | −3.7 % | −€5.6 M | never |

- **Year-1 revenue** is the simulated revenue minus a 20 % operational haircut,
  because the simulation assumes perfect foresight.
- **Break-even** Year-1 revenue is €1.91 M (about €5,300 per MW per month).
- **Where the 2025 revenue comes from:** FCR-N 40 %, FCR-D up 34 %,
  FCR-D down 26 %. Spot and mFRR barely register.

## Quick start

**Try it without API keys.** The stress test reads the committed results:

```bash
python -m venv venv && source venv/bin/activate
pip install -r requirements.txt
python stress_test_2026.py
```

**Run the full pipeline:**

```bash
cp .env.example .env          # add your Fingrid and ENTSO-E API keys
docker compose up -d          # optional: PostgreSQL (DB_TYPE=postgres). Default: SQLite.

python fetch_and_simulate.py  # 1. fetch prices + simulate (5–10 min, API rate limits)
python analyse.py             # 2. charts + investment workbook
python dashboard.py           # 3. one-page executive dashboard
```

Run the tests with `pytest`.

## How it works

| Step | Script | What it does | Output |
|---|---|---|---|
| 1 | `fetch_and_simulate.py` | Fetches spot and reserve prices, picks the best feasible market each hour | Database tables |
| 2 | `analyse.py` | Builds the charts, market breakdown, 20-year DCF and Bear/Base/Bull scenarios | `outputs/BESS_Analysis.xlsx`, charts |
| 3 | `dashboard.py` | Builds a one-page summary for non-technical readers | `outputs/BESS_Dashboard.xlsx` |
| — | `stress_test_2026.py` | Re-values the case on H1-2026 prices | Terminal table |

Shared code is in three modules:

- `config.py`: every parameter.
- `finance.py`: NPV, IRR, payback and cash flows.
- `db.py`: the database connection.

```
├── config.py, db.py, finance.py      shared parameters and helpers
├── fetch_and_simulate.py             step 1
├── analyse.py                        step 2
├── dashboard.py                      step 3
├── stress_test_2026.py               2026 check
├── data/                             H1-2026 FCR prices
├── outputs/                          generated workbooks and charts
├── docs/methodology.md               full model description
└── tests/
```

## Main assumptions

| | |
|---|---|
| CAPEX | €12 M (€400/kW) |
| Operating cost | €180k/yr + 0.5 % of revenue |
| Revenue growth / degradation | +3 % / −2 % a year |
| Cell replacement | €3.5 M in year 12 |
| WACC / tax | 8 % / 20 % |
| Operational haircut | −20 % of simulated revenue |

Sources, market rules and the state-of-charge logic are in
[docs/methodology.md](docs/methodology.md).

## Limitations

- **Perfect foresight:** the simulation knows all prices in advance. The 20 %
  haircut approximates real bidding.
- **One market per hour:** in reality, capacity is split across markets.
- **Not a full 2026 simulation:** the 2026 figures scale the 2025 result by the
  fall in FCR prices.
- **Revenue growth:** the +3 % a year assumption is the model's weakest line.

## Data sources

| Data | Source |
|---|---|
| Day-ahead spot price (FI) | [ENTSO-E Transparency Platform](https://transparency.entsoe.eu) |
| FCR-N, FCR-D up, FCR-D down | [Fingrid Open Data](https://data.fingrid.fi), datasets 317, 318, 283 |
| mFRR up / down | Fingrid Open Data, datasets 244, 106 |

This is an independent analysis based on public data.

## License

[MIT](LICENSE)
