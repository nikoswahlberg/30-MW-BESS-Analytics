"""
Step 2: charts and the investment workbook.

Reads the tables written by fetch_and_simulate.py and writes to outputs/:
  • 5 PNG charts
  • BESS_Analysis.xlsx: Raw Price Data, SoC Simulation, Market Breakdown,
    Investment Model (20-year DCF) and Scenarios (Bear / Base / Bull)

Run:  python analyse.py
"""

import math

import matplotlib.dates as mdates
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import pandas as pd
import seaborn as sns
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import (ANALYSIS_FILE, BESS_MW, BESS_MWH, CHG_EFF, DCH_EFF, INV, MAX_SOC,
                    MIN_SOC, OPS_HAIRCUT, OUTPUT_DIR, SPOT_CHARGE_MAX, YEAR)
from db import load_tables
from finance import evaluate, year1_revenue

# Naive benchmark strategies, shown next to the simulated strategy
NAIVE_SPOT_THRESHOLD = 50   # €/MWh: naive spot strategy discharges above this

BLUE, ORANGE, GREEN_LINE = "#4682B4", "#D2691E", "#2E8B57"
GREEN, YELLOW, RED = "375623", "7F6000", "842019"
HEADER_BLUE = "1F4E79"
EUR = '#,##0 "€"'


def naive_spot_revenue(spot: pd.Series) -> pd.Series:
    """
    Hourly net revenue of a threshold rule limited by the battery's energy:
    discharge at full power when spot > NAIVE_SPOT_THRESHOLD while energy is
    left, recharge at full power when spot < SPOT_CHARGE_MAX. No foresight.
    """
    soc = BESS_MWH * 0.50
    revenue = []
    for price in spot.fillna(0).to_numpy():
        if price > NAIVE_SPOT_THRESHOLD and soc > MIN_SOC:
            delivered = min(BESS_MW, (soc - MIN_SOC) * DCH_EFF)
            soc -= delivered / DCH_EFF
            revenue.append(price * delivered)
        elif price < SPOT_CHARGE_MAX and soc < MAX_SOC:
            bought = min(BESS_MW, (MAX_SOC - soc) / CHG_EFF)
            soc += bought * CHG_EFF
            revenue.append(-price * bought)
        else:
            revenue.append(0.0)
    return pd.Series(revenue, index=spot.index)


def add_benchmarks(prices: pd.DataFrame) -> pd.DataFrame:
    """Hourly revenue of two naive strategies, for comparison with the simulation."""
    prices = prices.copy()
    prices["Revenue_Spot_EUR"] = naive_spot_revenue(prices["Price_Spot"])
    prices["Revenue_FCR_EUR"] = prices["Price_FCR_D_UP"].fillna(0) * BESS_MW
    return prices


# ---------------------------------------------------------------------------
# Charts
# ---------------------------------------------------------------------------
def _save(fig, name: str) -> None:
    print(f"   {name}")
    fig.tight_layout()
    fig.savefig(OUTPUT_DIR / name, dpi=300, bbox_inches="tight")
    plt.close(fig)


def _euro_axis(ax, fmt: str) -> None:
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: fmt.format(x)))


def chart_hourly(prices, sim):
    fig, ax = plt.subplots(figsize=(14, 7))
    ax.plot(prices.index, prices["Revenue_Spot_EUR"] / 1000, color=BLUE, alpha=0.45, lw=0.8,
            label=f"Spot arbitrage, naive (discharge >€{NAIVE_SPOT_THRESHOLD}, recharge <€{SPOT_CHARGE_MAX}/MWh)")
    ax.plot(prices.index, prices["Revenue_FCR_EUR"] / 1000, color=ORANGE, alpha=0.45, lw=0.8,
            label=f"FCR-D up, naive (full {BESS_MW} MW offered every hour)")
    ax.plot(sim.index, sim["Revenue_EUR"].clip(lower=0) / 1000, color=GREEN_LINE, alpha=0.85,
            lw=1.0, label="SoC-optimised strategy (best feasible market each hour)")
    _euro_axis(ax, "€{:,.0f} k")
    ax.set_ylabel("Revenue per hour", fontweight="bold")
    ax.set_title(f"BESS {BESS_MW} MW: hourly revenue, {YEAR}", fontsize=13, fontweight="bold")
    ax.legend(fontsize=8)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b"))
    ax.xaxis.set_major_locator(mdates.MonthLocator())
    _save(fig, "BESS_Revenue_Comparison.png")


def chart_monthly(strategies: pd.DataFrame):
    monthly = strategies.resample("ME").sum()
    monthly.index = monthly.index.strftime("%b")
    fig, ax = plt.subplots(figsize=(13, 6))
    monthly.plot(kind="bar", color=[BLUE, ORANGE, GREEN_LINE], width=0.75, ax=ax)
    _euro_axis(ax, "€{:.2f} M")
    ax.set_ylabel("Monthly revenue (€ M)", fontweight="bold")
    ax.set_xlabel("")
    ax.axhline(0, color="black", lw=0.8, ls="--")
    ax.set_title(f"BESS {BESS_MW} MW: monthly revenue, {YEAR}", fontsize=15, fontweight="bold")
    plt.setp(ax.get_xticklabels(), rotation=0)
    _save(fig, f"Monthly_Revenue_{YEAR}.png")


def chart_cumulative(strategies: pd.DataFrame):
    cumul = strategies.cumsum()
    fig, ax = plt.subplots(figsize=(12, 6))
    for (col, colour), offset in zip(zip(cumul.columns, [BLUE, ORANGE, GREEN_LINE]),
                                     [(-70, -40), (-90, -30), (-95, 10)]):
        ax.plot(cumul.index, cumul[col], color=colour, lw=2.5 if colour == GREEN_LINE else 2.0,
                label=col)
        final = cumul[col].iloc[-1]
        ax.annotate(f"€{final:.1f} M", xy=(cumul.index[-1], final), xytext=offset,
                    textcoords="offset points", fontsize=9, color=colour,
                    arrowprops=dict(arrowstyle="->", color=colour, lw=1.2))
    _euro_axis(ax, "€{:.0f} M")
    ax.set_ylabel(f"Cumulative revenue since 1 Jan {YEAR}", fontweight="bold")
    ax.set_title(f"BESS {BESS_MW} MW: cumulative revenue, {YEAR}", fontsize=15, fontweight="bold")
    ax.legend(loc="upper left")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b"))
    ax.xaxis.set_major_locator(mdates.MonthLocator())
    _save(fig, f"Cumulative_Revenue_{YEAR}.png")


def chart_trend(strategies: pd.DataFrame):
    week = 24 * 7
    smooth = strategies.rolling(window=week, min_periods=1).mean()
    fig, ax = plt.subplots(figsize=(12, 6))
    for col, colour, ls in zip(smooth.columns, [BLUE, ORANGE, GREEN_LINE], ["-", "-", "--"]):
        ax.plot(smooth.index, smooth[col] * 1e6, color=colour, lw=2, ls=ls, label=col)
    _euro_axis(ax, "€{:,.0f}")
    ax.set_ylabel("Revenue per hour, 7-day average", fontweight="bold")
    ax.set_title("7-day rolling average revenue, all strategies", fontsize=15, fontweight="bold")
    ax.legend()
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b"))
    ax.xaxis.set_major_locator(mdates.MonthLocator())
    _save(fig, f"BESS_Strategy_Trend_{YEAR}.png")


def chart_soc(sim):
    colours = {
        "FCR_D_UP": "#1a6faf", "FCR_N": "#7cb8dd", "FCR_D_DOWN": "#d96a0b",
        "SPOT_DISC": "#b02020", "mFRR_UP": "#8B0000", "mFRR_DOWN": "#006400",
        "CHARGING": "#556B2F", "IDLE": "#cccccc",
    }
    fig, (ax, ax2) = plt.subplots(2, 1, figsize=(14, 9), sharex=True,
                                  gridspec_kw={"height_ratios": [3, 1]})
    ax.plot(sim.index, sim["SoC_MWh"], color=GREEN_LINE, lw=0.7, alpha=0.85)
    ax.fill_between(sim.index, sim["SoC_MWh"], alpha=0.15, color=GREEN_LINE)
    ax.axhline(MAX_SOC, color="gray", lw=0.8, ls=":", label=f"Max SoC ({MAX_SOC:.1f} MWh)")
    ax.axhline(MIN_SOC, color="gray", lw=0.8, ls="--", label=f"Min SoC ({MIN_SOC:.1f} MWh)")
    ax.set_ylim(0, BESS_MWH * 1.05)
    ax.set_ylabel("State of charge (MWh)", fontweight="bold")
    ax.set_title(f"BESS {BESS_MW} MW / {BESS_MWH} MWh: state of charge and market, {YEAR}",
                 fontsize=14, fontweight="bold")
    ax.legend(loc="upper right", fontsize=8)

    daily = sim["Market_Selected"].resample("D").agg(lambda x: x.value_counts().idxmax())
    for day, market in daily.items():
        ax2.axvspan(day, day + pd.Timedelta(days=1), color=colours.get(market, "#cccccc"))
    used = sim["Market_Selected"].unique()
    ax2.legend(handles=[mpatches.Patch(color=c, label=m) for m, c in colours.items() if m in used],
               loc="center left", bbox_to_anchor=(1.0, 0.5), fontsize=7, title="Market")
    ax2.set_ylabel("Dominant\nmarket", fontweight="bold", fontsize=8)
    ax2.set_yticks([])
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b"))
    ax2.xaxis.set_major_locator(mdates.MonthLocator())
    _save(fig, f"BESS_SoC_Profile_{YEAR}.png")


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------
def style_header_row(ws, row: int, n_cols: int):
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def thin_border():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)


def autofit_columns(ws, min_w: int = 10, max_w: int = 32):
    for col in ws.columns:
        length = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(min_w, min(length + 2, max_w))


def sheet_title(ws, text: str, span: str):
    ws.sheet_view.showGridLines = False
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14, color=HEADER_BLUE)
    ws.merge_cells(span)


def irr_colour(v: float) -> str:
    return GREEN if v > 0.10 else YELLOW if v > 0.06 else RED


def or_na(v: float):
    """Excel cell value for an IRR or payback that may be NaN or infinite."""
    return "N/A" if math.isnan(v) or math.isinf(v) else v


# ---------------------------------------------------------------------------
# Workbook sheets
# ---------------------------------------------------------------------------
def write_market_breakdown_sheet(wb, sim):
    ws = wb.create_sheet("Market Breakdown")
    sheet_title(ws, "MARKET SELECTION — SoC-OPTIMISED STRATEGY", "A1:F1")

    grp = (sim.groupby("Market_Selected")
           .agg(Hours=("Revenue_EUR", "count"),
                Total_Revenue_EUR=("Revenue_EUR", "sum"),
                Avg_Hourly_EUR=("Revenue_EUR", "mean"),
                Min_Revenue_EUR=("Revenue_EUR", "min"),
                Max_Revenue_EUR=("Revenue_EUR", "max"))
           .reset_index()
           .sort_values("Total_Revenue_EUR", ascending=False))
    grp["Share_Hours"] = grp["Hours"] / grp["Hours"].sum()
    grp["Share_Revenue"] = grp["Total_Revenue_EUR"] / grp["Total_Revenue_EUR"].sum()

    style_header_row(ws, 3, len(grp.columns))
    for c_idx, col in enumerate(grp.columns, start=1):
        ws.cell(row=3, column=c_idx, value=col)

    alt = PatternFill("solid", fgColor="D9E2F3")
    for r_idx, row in enumerate(grp.itertuples(index=False)):
        for c_idx, (col, val) in enumerate(zip(grp.columns, row), start=1):
            cell = ws.cell(row=r_idx + 4, column=c_idx, value=val)
            if "EUR" in col:
                cell.number_format = EUR
            elif "Share" in col:
                cell.number_format = "0.0%"
            cell.border = thin_border()
            if r_idx % 2 == 1:
                cell.fill = alt

    # Monthly revenue by market
    hdr = 3 + len(grp) + 3
    ws.cell(row=hdr - 1, column=1, value="Monthly Revenue by Market (€)").font = Font(
        bold=True, color=HEADER_BLUE)
    monthly = (sim.groupby([sim.index.to_period("M"), "Market_Selected"])["Revenue_EUR"]
               .sum().unstack(fill_value=0))
    monthly.index = monthly.index.strftime("%B %Y")

    style_header_row(ws, hdr, len(monthly.columns) + 1)
    ws.cell(row=hdr, column=1, value="Month")
    for c_idx, col in enumerate(monthly.columns, start=2):
        ws.cell(row=hdr, column=c_idx, value=col)

    alt2 = PatternFill("solid", fgColor="E2EFDA")
    for r_idx, (month, row) in enumerate(monthly.iterrows()):
        ws.cell(row=hdr + 1 + r_idx, column=1, value=month)
        for c_idx, val in enumerate(row, start=2):
            cell = ws.cell(row=hdr + 1 + r_idx, column=c_idx, value=val)
            cell.number_format = EUR
            if r_idx % 2 == 1:
                cell.fill = alt2

    autofit_columns(ws)


def write_investment_sheet(wb, model: dict, ops: dict):
    ws = wb.create_sheet("Investment Model")
    sheet_title(ws, f"BESS — INVESTMENT MODEL ({BESS_MW} MW / {BESS_MWH} MWh)", "A1:F1")
    p = INV
    wacc = f"{p['wacc']:.0%}"
    haircut = f"−{OPS_HAIRCUT:.0%}"

    ws["A2"] = ("Sources: CAPEX — Ember 'How cheap is battery storage' Jan 2026  |  "
                "Revenue — Fingrid open data SoC simulation  |  "
                "Rev growth — Fingrid reserve market demand +134% forecast (5 yr)  |  "
                "IRR benchmark — 3–7% unlevered Western EU merchant BESS (Capstone DC, Nov 2025)")
    ws["A2"].font = Font(italic=True, size=8, color="595959")
    ws.merge_cells("A2:J2")

    kpis = [
        ("CAPEX", p["capex_eur"], "Total installed cost (€)"),
        ("── Model (theoretical maximum) ──", None, "Perfect foresight, 100% availability"),
        ("Annual Revenue Y1", model["revenue_y1"], "From SoC simulation (€)"),
        ("Revenue / MW / month", model["revenue_y1"] / BESS_MW / 12,
         "Benchmark: Exilion FI achieved €40,700/MW/month in H2 2023"),
        ("Project IRR", or_na(model["irr"]), "Unlevered. Upper bound — see operational estimate below."),
        ("Project NPV", model["npv"], f"At {wacc} WACC (€) — upper bound"),
        ("Simple Payback", or_na(model["payback"]), "Undiscounted (years) — lower bound"),
        (f"── Operational estimate ({haircut} haircut) ──", None,
         "Bidding friction, ~92% availability, minimum bid volumes"),
        ("Adj. Revenue Y1", ops["revenue_y1"], f"Model revenue × {1 - OPS_HAIRCUT:.2f} (€)"),
        ("Adj. Revenue/MW/mo", ops["revenue_y1"] / BESS_MW / 12, "Adjusted benchmark"),
        ("Adj. Project IRR", or_na(ops["irr"]), "Headline operational IRR"),
        ("Adj. Project NPV", ops["npv"], f"At {wacc} WACC (€)"),
        ("Adj. Simple Payback", or_na(ops["payback"]), "Undiscounted (years)"),
        ("── Finance ──", None, ""),
        ("WACC", p["wacc"], "Infrastructure equity fund discount rate"),
        ("Cell Replacement Yr", p["replacement_year"], "Cells only; BOS retained"),
        ("Corp Tax Rate", p["corp_tax"], "Finland"),
        ("Annual Degradation", p["degradation"], "LFP chemistry, real-world data"),
    ]

    style_header_row(ws, 4, 3)
    for c, h in enumerate(["Metric", "Value", "Notes"], start=1):
        ws.cell(row=4, column=c, value=h)

    for r, (label, value, note) in enumerate(kpis, start=5):
        label_cell = ws.cell(row=r, column=1, value=label)
        if value is None:   # section divider
            label_cell.font = Font(bold=True, italic=True, color=HEADER_BLUE)
            ws.cell(row=r, column=3, value=note).font = Font(italic=True, color="595959", size=8)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            continue
        label_cell.font = Font(bold=True)
        ws.cell(row=r, column=3, value=note).font = Font(italic=True, color="595959")
        cell = ws.cell(row=r, column=2, value=value)
        if isinstance(value, str):
            cell.font = Font(bold=True, color=RED)
        elif any(k in label for k in ("CAPEX", "Revenue", "NPV")):
            cell.number_format = EUR
        elif any(k in label for k in ("IRR", "WACC", "Tax", "Degrad")):
            cell.number_format = "0.00%"
            if "IRR" in label:
                cell.font = Font(bold=True, color=irr_colour(value))
        elif "Payback" in label:
            cell.number_format = '0.0 "yrs"'

    # Cash flow table (operational estimate)
    top = 5 + len(kpis) + 1
    ws.cell(row=top - 1, column=1, value=f"20-year cash flow, operational estimate ({haircut})"
            ).font = Font(bold=True, color=HEADER_BLUE)
    headers = ["Year", "Gross Revenue (€)", "OPEX (€)", "EBITDA (€)", "Depreciation (€)",
               "EBIT (€)", "Tax (€)", "NOPAT (€)", "Replacement CAPEX (€)",
               "Free Cash Flow (€)", "Cumulative FCF (€)"]
    style_header_row(ws, top, len(headers))
    for c, h in enumerate(headers, start=1):
        ws.cell(row=top, column=c, value=h)

    ws.cell(row=top + 1, column=1, value=0).font = Font(bold=True)
    for c in (10, 11):
        ws.cell(row=top + 1, column=c, value=-p["capex_eur"]).number_format = '[Red]-#,##0 "€"'

    alt = PatternFill("solid", fgColor="D9E2F3")
    repl = PatternFill("solid", fgColor="FCE4D6")
    for r_idx, row in enumerate(ops["table"].itertuples(index=False)):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=top + 2 + r_idx, column=c_idx, value=val)
            cell.border = thin_border()
            cell.number_format = ("0" if c_idx == 1
                                  else '[Green]#,##0 "€";[Red]-#,##0 "€"' if c_idx >= 10
                                  else EUR)
            if row.Year == p["replacement_year"]:
                cell.fill = repl
            elif row.Year % 2 == 0:
                cell.fill = alt

    ws.freeze_panes = f"B{top + 1}"
    autofit_columns(ws)


def write_scenarios_sheet(wb, revenue_y1: float):
    ws = wb.create_sheet("Scenarios")
    sheet_title(ws, f"SCENARIO ANALYSIS — {BESS_MW} MW BESS", "A1:G1")
    names = list(INV["scenarios"])
    colours = {"Bear": "C00000", "Base": HEADER_BLUE, "Bull": GREEN}

    style_header_row(ws, 3, len(names) + 1)
    ws.cell(row=3, column=1, value="KPI / Assumption")
    for c, name in enumerate(names, start=2):
        cell = ws.cell(row=3, column=c, value=name)
        cell.font = Font(bold=True, color=colours[name])

    results = {}
    for name, sc in INV["scenarios"].items():
        params = {**INV, "capex_eur": INV["capex_eur"] * sc["capex_mult"], "wacc": sc["wacc"]}
        results[name] = (params, evaluate(revenue_y1 * sc["rev_mult"], params))

    rows = [
        ("CAPEX (€)", lambda p, r, sc: p["capex_eur"], EUR),
        ("Revenue Y1 (€)", lambda p, r, sc: r["revenue_y1"], EUR),
        ("WACC", lambda p, r, sc: p["wacc"], "0.0%"),
        ("Revenue multiplier", lambda p, r, sc: sc["rev_mult"], '0.00"×"'),
        ("─── Results ───", None, None),
        ("Project IRR", lambda p, r, sc: or_na(r["irr"]), "0.00%"),
        ("Project NPV (€)", lambda p, r, sc: r["npv"], '[Blue]#,##0 "€";[Red]-#,##0 "€"'),
        ("Payback (yrs)", lambda p, r, sc: or_na(r["payback"]), '0.0 "yrs"'),
    ]
    for r_idx, (label, fn, fmt) in enumerate(rows, start=4):
        ws.cell(row=r_idx, column=1, value=label).font = Font(bold=True)
        if fn is None:
            continue
        for c_idx, name in enumerate(names, start=2):
            params, res = results[name]
            val = fn(params, res, INV["scenarios"][name])
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if isinstance(val, str):
                cell.font = Font(bold=True, color=RED)
                continue
            cell.number_format = fmt
            if label == "Project IRR":
                cell.font = Font(bold=True, color=irr_colour(val))

    notes = [
        "Key assumptions & sources:",
        f"  Revenue Y1 is the operational estimate (simulated revenue × {1 - OPS_HAIRCUT:.2f}); "
        "the Base case equals the Investment Model headline.",
        f"  CAPEX base: €{INV['capex_eur'] / 1e6:.0f} M (€400/kW installed)",
        f"  Degradation: {INV['degradation']:.0%} p.a. capacity loss (LFP chemistry)",
        f"  Revenue growth: {INV['revenue_growth']:.0%} nominal p.a. "
        "(Fingrid reserve demand forecast +134% over 5 yrs)",
        f"  Cell replacement: €{INV['replacement_cost'] / 1e6:.1f} M at year "
        f"{INV['replacement_year']} (cells only; inverters and BOS retained)",
        f"  Finnish corp tax {INV['corp_tax']:.0%} | Straight-line depreciation "
        f"{INV['depr_years']} yrs",
        "  IRR benchmark: 3–7% unlevered Western EU merchant BESS (Capstone DC, Nov 2025)",
        "  Exilion FI benchmark: €40,700/MW/month in H2 2023 (Capalo AI, Oct 2024)",
        "  ── Model limitations ──",
        "  mFRR revenue is scaled by activation probability (12% up / 6% down): "
        "Fingrid, not the operator, decides when to dispatch.",
        "  Spot hours missing from ENTSO-E (DST clock changes) are treated as €0.",
    ]
    start = 4 + len(rows) + 2
    for i, note in enumerate(notes):
        ws.cell(row=start + i, column=1, value=note).font = Font(italic=True, size=9, color="595959")
        ws.merge_cells(start_row=start + i, start_column=1, end_row=start + i, end_column=7)

    autofit_columns(ws)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def fmt_kpis(r: dict) -> str:
    irr = "N/A" if math.isnan(r["irr"]) else f"{r['irr']:.2%}"
    pay = "never" if math.isinf(r["payback"]) else f"{r['payback']:.1f} yrs"
    return f"IRR {irr}  |  NPV €{r['npv']:,.0f}  |  Payback {pay}"


def main():
    print("BESS pipeline, step 2: analysis")
    try:
        prices, sim = load_tables()
    except Exception as e:
        raise SystemExit(f"No data in the database ({e.__class__.__name__}). "
                         "Run fetch_and_simulate.py first.")
    prices = add_benchmarks(prices)
    OUTPUT_DIR.mkdir(exist_ok=True)

    model = evaluate(year1_revenue(sim["Revenue_EUR"]), INV)
    ops = evaluate(model["revenue_y1"] * (1 - OPS_HAIRCUT), INV)
    print(f"\n  Revenue Y1 (simulated): €{model['revenue_y1']:,.0f}")
    print(f"  Model maximum (perfect foresight):     {fmt_kpis(model)}")
    print(f"  Operational estimate ({-OPS_HAIRCUT:.0%} haircut): {fmt_kpis(ops)}")

    print("\n  Charts:")
    sns.set_theme(style="whitegrid")
    strategies = pd.DataFrame({
        "Spot arbitrage (naive)": prices["Revenue_Spot_EUR"],
        "FCR-D up (naive)": prices["Revenue_FCR_EUR"],
        "SoC-optimised strategy": sim["Revenue_EUR"],
    }) / 1e6
    chart_hourly(prices, sim)
    chart_monthly(strategies)
    chart_cumulative(strategies)
    chart_trend(strategies)
    chart_soc(sim)

    with pd.ExcelWriter(ANALYSIS_FILE, engine="openpyxl") as writer:
        prices.reset_index().to_excel(writer, sheet_name="Raw Price Data", index=False)
        sim.reset_index().to_excel(writer, sheet_name="SoC Simulation", index=False)
    wb = load_workbook(ANALYSIS_FILE)
    write_market_breakdown_sheet(wb, sim)
    write_investment_sheet(wb, model, ops)
    write_scenarios_sheet(wb, ops["revenue_y1"])
    wb.save(ANALYSIS_FILE)
    print(f"\n  Saved {ANALYSIS_FILE.relative_to(OUTPUT_DIR.parent)} (5 sheets)")
    print("Next: python dashboard.py")


if __name__ == "__main__":
    main()
