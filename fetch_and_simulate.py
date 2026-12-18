"""
Step 1: fetch a year of Finnish market prices, simulate the battery hour by
hour, and store both in the database.

  Spot prices      ENTSO-E Transparency Platform (FI day-ahead)
  Reserve prices   Fingrid Open Data (FCR-N, FCR-D up/down, mFRR up/down)

Writes the tables `bess_revenues` (prices) and `bess_soc_model` (simulation).
Needs FINGRID_API_KEY and ENTSOE_API_KEY in .env; takes 5–10 minutes because
of API rate limits.

Run:  python fetch_and_simulate.py
"""

import os
import time

import pandas as pd
import requests
from dotenv import load_dotenv
from entsoe import EntsoePandasClient

from config import (
    BESS_MW, BESS_MWH, CHG_EFF, DCH_EFF, FCR_D_DOWN_ACT_FRAC, FCR_D_DOWN_ACT_MIN,
    FCR_D_DOWN_MAX_SOC, FCR_D_UP_ACT_FRAC, FCR_D_UP_ACT_MIN, FCR_D_UP_MIN_SOC,
    FCR_N_MAX_SOC, FCR_N_MIN_SOC, FINGRID_DATASETS, MAX_SOC, MFRR_DOWN_ACT_MIN,
    MFRR_DOWN_ACT_PROB, MFRR_MIN_PREMIUM, MFRR_UP_ACT_MIN, MFRR_UP_ACT_PROB,
    MIN_SOC, SPOT_CHARGE_MAX, SPOT_DISCHARGE_MIN, YEAR,
)
from db import PRICES_TABLE, SIM_TABLE, get_engine

load_dotenv()
MAX_RETRIES = 5


# ---------------------------------------------------------------------------
# Data fetching
# ---------------------------------------------------------------------------
def fetch_spot_prices(year: int) -> pd.DataFrame:
    """Finnish day-ahead prices (€/MWh) as ['Timestamp', 'Price_Spot'], UTC-naive hourly."""
    api_key = os.getenv("ENTSOE_API_KEY")
    if not api_key:
        raise SystemExit("ENTSOE_API_KEY missing in .env (see .env.example).")

    print("  Spot prices (ENTSO-E)...", end=" ", flush=True)
    start = pd.Timestamp(f"{year}-01-01", tz="Europe/Helsinki")
    end = pd.Timestamp(f"{year + 1}-01-01", tz="Europe/Helsinki")
    try:
        series = EntsoePandasClient(api_key=api_key).query_day_ahead_prices("FI", start=start, end=end)
    except requests.HTTPError as e:
        # ENTSO-E puts the API key in the URL; report the status only, never the URL.
        status = e.response.status_code if e.response is not None else "?"
        hint = " (API key rejected: check ENTSOE_API_KEY)" if status == 401 else ""
        raise SystemExit(f"\nENTSO-E request failed: HTTP {status}{hint}") from None
    series = series.tz_convert("UTC").tz_localize(None).resample("1h").mean()

    df = series.reset_index()
    df.columns = ["Timestamp", "Price_Spot"]
    df = df[(df["Timestamp"] >= f"{year}-01-01") & (df["Timestamp"] < f"{year + 1}-01-01")]
    print(f"{len(df)} hours")
    return df


def fetch_fingrid(label: str, year: int) -> pd.DataFrame:
    """All pages of one Fingrid dataset as ['Timestamp', 'Price_<label>'], hourly."""
    api_key = os.getenv("FINGRID_API_KEY")
    if not api_key:
        raise SystemExit("FINGRID_API_KEY missing in .env (see .env.example).")

    meta = FINGRID_DATASETS[label]
    url = f"https://data.fingrid.fi/api/datasets/{meta['id']}/data"
    headers = {"x-api-key": api_key, "Accept": "application/json"}
    params = {
        "pageSize": 20000, "sortBy": "startTime", "sortOrder": "asc",
        "startTime": f"{year}-01-01T00:00:00Z", "endTime": f"{year}-12-31T23:59:59Z",
    }

    print(f"  {label} (Fingrid dataset {meta['id']})...", end=" ", flush=True)
    rows, page, retries = [], 1, 0
    while True:
        try:
            r = requests.get(url, headers=headers, params={**params, "page": page}, timeout=30)
            r.raise_for_status()
        except requests.RequestException as e:
            retries += 1
            if retries > MAX_RETRIES:
                raise RuntimeError(f"Fingrid {label}: giving up after {MAX_RETRIES} retries") from e
            time.sleep(12 * retries)   # rate limit (429) or transient error: back off
            continue
        retries = 0
        batch = r.json().get("data", [])
        if not batch:
            break
        rows.extend(batch)
        page += 1
        time.sleep(1)
    print(f"{len(rows)} rows")

    if not rows:
        raise RuntimeError(f"Fingrid {label}: no data returned")
    df = pd.DataFrame(rows)
    df["Timestamp"] = pd.to_datetime(df["startTime"]).dt.tz_localize(None)
    df = df.rename(columns={"value": f"Price_{label}"})[["Timestamp", f"Price_{label}"]].dropna()
    if meta["resample"] == "mean":
        df = df.set_index("Timestamp").resample("1h").mean().reset_index()
    return df


def check_spot_prices(spot: pd.Series) -> None:
    """Print a quick distribution and warn when the values cannot be spot prices."""
    s = spot.dropna()
    print(f"  Spot €/MWh: min {s.min():.1f}, median {s.median():.1f}, "
          f"mean {s.mean():.1f}, max {s.max():.1f}")
    if not 0 <= s.median() <= 500:
        print("  ⚠  Median outside 0–500 €/MWh: check the data source and time zone.")


# ---------------------------------------------------------------------------
# State-of-charge simulation
# ---------------------------------------------------------------------------
def run_soc_simulation(df: pd.DataFrame) -> pd.DataFrame:
    """
    Pick the best feasible market each hour, given the battery's state of charge.

    - FCR-N / FCR-D are capacity markets: paid every hour the SoC is inside
      the product's window. FCR-D only drifts the SoC by its expected activation.
    - mFRR is an activation market: revenue and SoC change are scaled by the
      probability that Fingrid actually dispatches the battery.
    - Spot and mFRR discharge only use energy above the FCR-N floor, so the
      battery can keep offering FCR the next hour.
    - Below the FCR-D up minimum the battery is recharged from the grid at spot.
    """
    records = []
    soc = BESS_MWH * 0.50

    for _, row in df.iterrows():
        def price(col):
            v = row.get(col, 0)
            return float(v) if pd.notna(v) else 0.0

        spot = price("Price_Spot")
        fcrd = price("Price_FCR_D_UP")
        fcrn = price("Price_FCR_N")
        fcrdd = price("Price_FCR_D_DOWN")
        mup = price("Price_mFRR_UP")
        mdn = price("Price_mFRR_DOWN")

        # Forced recharge back to the FCR-N floor
        if soc < FCR_D_UP_MIN_SOC:
            mwh_needed = FCR_N_MIN_SOC - soc
            new_soc = min(MAX_SOC, soc + mwh_needed)
            records.append({"Market_Selected": "CHARGING",
                            "Revenue_EUR": -spot * mwh_needed / CHG_EFF,
                            "SoC_MWh": new_soc})
            soc = new_soc
            continue

        candidates = []   # (market, revenue €, SoC after the hour)

        if fcrd > 0:
            avg_dch = BESS_MW * FCR_D_UP_ACT_FRAC * (FCR_D_UP_ACT_MIN / 60)
            candidates.append(("FCR_D_UP", fcrd * BESS_MW, max(MIN_SOC, soc - avg_dch)))

        if FCR_N_MIN_SOC <= soc <= FCR_N_MAX_SOC and fcrn > 0:
            candidates.append(("FCR_N", fcrn * BESS_MW, soc))

        if soc <= FCR_D_DOWN_MAX_SOC and fcrdd > 0:
            avg_chg = BESS_MW * FCR_D_DOWN_ACT_FRAC * (FCR_D_DOWN_ACT_MIN / 60) * CHG_EFF
            candidates.append(("FCR_D_DOWN", fcrdd * BESS_MW, min(MAX_SOC, soc + avg_chg)))

        headroom = soc - FCR_N_MIN_SOC

        if spot >= SPOT_DISCHARGE_MIN and headroom > 0.5:
            mwh_out = min(headroom * DCH_EFF, BESS_MW)
            net_rev = spot * mwh_out - SPOT_CHARGE_MAX * mwh_out / CHG_EFF
            if net_rev > 0:
                candidates.append(("SPOT_DISC", net_rev,
                                   max(FCR_N_MIN_SOC, soc - mwh_out / DCH_EFF)))

        if mup > 0 and mup >= spot * MFRR_MIN_PREMIUM and headroom > 0.5:
            exp_mwh = min(BESS_MW * (MFRR_UP_ACT_MIN / 60) * MFRR_UP_ACT_PROB,
                          headroom * DCH_EFF)
            candidates.append(("mFRR_UP", mup * exp_mwh,
                               max(FCR_N_MIN_SOC, soc - exp_mwh / DCH_EFF)))

        if mdn > 0 and soc < MAX_SOC - 1.0:
            exp_mwh = min(BESS_MW * (MFRR_DOWN_ACT_MIN / 60) * MFRR_DOWN_ACT_PROB * CHG_EFF,
                          MAX_SOC - soc)
            candidates.append(("mFRR_DOWN", mdn * exp_mwh / CHG_EFF,
                               min(MAX_SOC, soc + exp_mwh)))

        if spot <= SPOT_CHARGE_MAX and soc < FCR_N_MAX_SOC:
            mwh_in = min((MAX_SOC - soc) / CHG_EFF, BESS_MW)
            candidates.append(("CHARGING", -spot * mwh_in / CHG_EFF,
                               min(MAX_SOC, soc + mwh_in * CHG_EFF)))

        candidates.append(("IDLE", 0.0, soc))
        market, revenue, soc = max(candidates, key=lambda c: c[1])
        records.append({"Market_Selected": market, "Revenue_EUR": revenue, "SoC_MWh": soc})

    return pd.DataFrame(records, index=df.index)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    print(f"BESS pipeline, step 1: {BESS_MW} MW / {BESS_MWH} MWh, year {YEAR}\n")

    print("Fetching prices")
    frames = [fetch_spot_prices(YEAR)]
    check_spot_prices(frames[0]["Price_Spot"])
    frames += [fetch_fingrid(label, YEAR) for label in FINGRID_DATASETS]

    prices = frames[0]
    for f in frames[1:]:
        prices = prices.merge(f, on="Timestamp", how="outer")
    prices = prices.sort_values("Timestamp").reset_index(drop=True)
    missing = prices.isna().sum()
    print(f"\nMerged {len(prices)} hours; missing values: "
          f"{missing[missing > 0].to_dict() or 'none'}")

    print("\nSimulating state of charge")
    sim = pd.concat([prices, run_soc_simulation(prices)], axis=1)
    summary = sim.groupby("Market_Selected")["Revenue_EUR"].agg(["count", "sum"])
    print(summary.sort_values("sum", ascending=False).round(0).to_string())
    print(f"Net simulated revenue: €{sim['Revenue_EUR'].sum():,.0f}")

    engine = get_engine()
    prices.to_sql(PRICES_TABLE, engine, if_exists="replace", index=False)
    sim.to_sql(SIM_TABLE, engine, if_exists="replace", index=False)
    print(f"\nSaved {PRICES_TABLE} and {SIM_TABLE} ({engine.dialect.name}).")
    print("Next: python analyse.py")


if __name__ == "__main__":
    main()
