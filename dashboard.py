"""
Step 3: a one-page executive dashboard (outputs/BESS_Dashboard.xlsx) for
readers who will not open the full workbook. Headline metrics use the
operational estimate (simulated revenue minus the operational haircut).

Run:  python dashboard.py   (after analyse.py)
"""

import math

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import BESS_MW, BESS_MWH, DASHBOARD_FILE, INV, OPS_HAIRCUT, YEAR
from db import load_tables
from analyse import add_benchmarks
from finance import evaluate, year1_revenue

# Colour palette: deep green, warm gold, off-white
C = {
    "dark_green":  "1A3A24",   # banner, section bars, totals
    "green":       "2D6840",   # column headers, KPI cards
    "light_green": "D4E8D0",   # alternating rows
    "gold":        "8A6820",   # highlight text
    "light_gold":  "F5E8C8",   # highlight rows
    "red":         "7A2020",   # negative values
    "light_red":   "F5D5D0",   # rows before payback
    "white":       "FFFFFF",
    "cream":       "F5F2EB",   # alternating rows, notes
    "text":        "3C3C3C",
}

# ---------------------------------------------------------------------------
# Number formatting: values are written as pre-formatted strings
# ---------------------------------------------------------------------------
def fmt_int(v):
    return f"{int(v):,}"

def fmt_eur(v):
    return f"-€{abs(v):,.0f}" if v < 0 else f"€{v:,.0f}"

def fmt_eur_m(v, signed=False):
    """Millions: 2.347 → '€2.35 M'; signed adds '+' to positive values."""
    sign = "-" if v < 0 else ("+" if signed else "")
    return f"{sign}€{abs(v):.2f} M"

def fmt_pct(v):
    return f"{v:.0%}"

def fmt_years(v):
    return "never" if math.isinf(v) else f"{v:.1f} yrs"

# ---------------------------------------------------------------------------
# Style helpers
# ---------------------------------------------------------------------------
def fill(hex_):
    return PatternFill("solid", fgColor=hex_)

def font(bold=False, size=10, color="000000", italic=False):
    return Font(bold=bold, size=size, color=color, italic=italic, name="Arial")

def align(h="center", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def border_thin():
    s = Side(style="thin", color="D0D0D0")
    return Border(left=s, right=s, top=s, bottom=s)

def border_none():
    n = Side(style=None)
    return Border(left=n, right=n, top=n, bottom=n)

def set_col_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def spacer_row(ws, row, height=10):
    ws.row_dimensions[row].height = height

def merge_cell(ws, rng, value="", bg=None, fg="000000",
               bold=False, size=10, h="left", v="center",
               italic=False, wrap=False, border=False):
    ws.merge_cells(rng)
    c = ws[rng.split(":")[0]]
    c.value = value
    if bg:
        c.fill = fill(bg)
    c.font      = font(bold=bold, size=size, color=fg, italic=italic)
    c.alignment = align(h=h, v=v, wrap=wrap)
    c.border    = border_thin() if border else border_none()
    return c


# ---------------------------------------------------------------------------
# KPI card — 3 rows: label / big value / note
# ---------------------------------------------------------------------------
def kpi_card(ws, top_row, col, label, value, note,
             label_bg, value_bg, value_size=18):
    cl = get_column_letter(col)
    cr = get_column_letter(col + 1)
    merge_cell(ws, f"{cl}{top_row}:{cr}{top_row}",
               label, bg=label_bg, fg=C["white"],
               bold=False, size=8, h="center", italic=True)
    merge_cell(ws, f"{cl}{top_row+1}:{cr}{top_row+1}",
               value, bg=value_bg, fg=C["white"],
               bold=True, size=value_size, h="center")
    merge_cell(ws, f"{cl}{top_row+2}:{cr}{top_row+2}",
               note, bg=C["cream"], fg=C["text"],
               bold=False, size=8, h="center", italic=True)


# ---------------------------------------------------------------------------
# Section header bar
# ---------------------------------------------------------------------------
def section_header(ws, rng, title, row_height=20):
    row = int(rng.split(":")[0][1:])
    ws.row_dimensions[row].height = row_height
    merge_cell(ws, rng, title, bg=C["dark_green"], fg=C["white"],
               bold=True, size=10, h="left")


# ---------------------------------------------------------------------------
# Main dashboard builder
# ---------------------------------------------------------------------------
def build_dashboard(df_p, df_s):

    # ── Calculations ────────────────────────────────────────────────────────
    rev_model = year1_revenue(df_s["Revenue_EUR"])
    ops       = evaluate(rev_model * (1 - OPS_HAIRCUT), INV)
    rev_ops   = ops["revenue_y1"]
    irr_o, npv_o, pay_o = ops["irr"], ops["npv"], ops["payback"]
    rev_mw_mo_o = rev_ops / BESS_MW / 12
    haircut = f"−{OPS_HAIRCUT:.0%}"
    wacc    = f"{INV['wacc']:.0%}"

    mkt_grp = (df_s.groupby("Market_Selected")["Revenue_EUR"]
               .agg(Hours="count", Revenue="sum")
               .sort_values("Revenue", ascending=False))
    mkt_grp["Pct_Rev"] = mkt_grp["Revenue"] / mkt_grp["Revenue"].sum()
    mkt_grp["Pct_Hrs"] = mkt_grp["Hours"]   / mkt_grp["Hours"].sum()

    monthly_soc  = (df_s["Revenue_EUR"].resample("ME").sum() / 1e6)
    monthly_fcr  = (df_p["Revenue_FCR_EUR"].resample("ME").sum() / 1e6)
    monthly_spot = (df_p["Revenue_Spot_EUR"].resample("ME").sum() / 1e6)

    dom_mkt = (df_s.groupby([df_s.index.to_period("M"), "Market_Selected"])
               ["Revenue_EUR"].sum().unstack(fill_value=0).idxmax(axis=1))

    FRIENDLY = {
        "FCR_N":      "FCR-N  (Frequency Reserve – Normal)",
        "FCR_D_UP":   "FCR-D Up  (Frequency Reserve – Disturbance)",
        "FCR_D_DOWN": "FCR-D Down  (Frequency Reserve – Absorption)",
        "mFRR_UP":    "mFRR Up  (Manual Restoration – Up)",
        "mFRR_DOWN":  "mFRR Down  (Manual Restoration – Down)",
        "SPOT_DISC":  "Spot Arbitrage  (Day-ahead discharge)",
        "CHARGING":   "Grid Charging  (Off-peak recharge)",
        "IDLE":       "Idle",
    }
    MKT_BG = {
        "FCR_N":      C["light_green"],  "FCR_D_UP":   C["light_green"],
        "FCR_D_DOWN": C["light_green"],  "mFRR_UP":    C["light_green"],
        "mFRR_DOWN":  C["light_green"], "SPOT_DISC":  C["light_gold"],
        "CHARGING":   C["light_red"],   "IDLE":       C["cream"],
    }

    # ── Workbook setup ───────────────────────────────────────────────────────
    wb = Workbook()
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines     = False
    ws.sheet_view.showRowColHeaders = False

    # A = left margin | B–H = left panel | I = gutter | J–P = right panel | Q = right margin
    set_col_widths(ws, {
        "A": 1.5,
        "B": 17, "C": 17, "D": 17, "E": 17, "F": 17, "G": 17, "H": 17,
        "I": 2.5,
        "J": 17, "K": 17, "L": 17, "M": 17, "N": 17, "O": 17, "P": 17,
        "Q": 1.5,
    })

    # ── HEADER BANNER ────────────────────────────────────────────────────────
    merge_cell(ws, "B1:P1", bg=C["dark_green"])
    ws.row_dimensions[1].height = 5

    merge_cell(ws, "B2:P3",
               "BESS  —  PERFORMANCE & INVESTMENT SUMMARY",
               bg=C["dark_green"], fg=C["white"], bold=True, size=16, h="center")
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 28

    merge_cell(ws, "B4:P4",
               f"{BESS_MW} MW / {BESS_MWH} MWh Battery Energy Storage  ·  Finland  ·  "
               f"Analysis period: Full Year {YEAR}  ·  "
               "Data: ENTSO-E (spot prices) + Fingrid Open Data (reserve markets)",
               bg=C["green"], fg=C["white"], bold=False, size=9,
               italic=True, h="center")
    ws.row_dimensions[4].height = 20

    merge_cell(ws, "B5:P5", bg=C["dark_green"])
    ws.row_dimensions[5].height = 5

    # ── SECTION A: KPI CARDS (rows 7–11) ─────────────────────────────────────
    spacer_row(ws, 6, 16)

    section_header(ws, "B7:H7",  "  KEY PERFORMANCE INDICATORS", row_height=20)
    section_header(ws, "J7:P7",  f"  INVESTMENT METRICS  (Operational Estimate, {haircut} Haircut)",
                   row_height=20)

    ws.row_dimensions[8].height  = 16   # label row
    ws.row_dimensions[9].height  = 32   # value row — big numbers need height
    ws.row_dimensions[10].height = 15   # note row

    kpi_card(ws, 8, 2,
             "Model Revenue  Y1",
             f"€{rev_model/1e6:.2f} M",
             "Perfect foresight upper bound",
             C["green"], C["green"], value_size=16)

    kpi_card(ws, 8, 4,
             "Operational Revenue  Y1",
             f"€{rev_ops/1e6:.2f} M",
             f"After {haircut} operational haircut",
             C["green"], C["green"], value_size=16)

    kpi_card(ws, 8, 6,
             "Revenue / MW / Month",
             f"€{rev_mw_mo_o:,.0f}",
             "Operational estimate",
             C["green"], C["green"], value_size=16)

    kpi_card(ws, 8, 10,
             "Project IRR",
             f"{irr_o:.1%}" if not math.isnan(irr_o) else "N/A",
             "Unlevered, 20-year horizon",
             C["dark_green"], C["dark_green"], value_size=16)

    kpi_card(ws, 8, 12,
             "Project NPV",
             f"€{npv_o/1e6:.1f} M",
             f"At {wacc} WACC",
             C["dark_green"], C["dark_green"], value_size=16)

    kpi_card(ws, 8, 14,
             "Payback Period",
             fmt_years(pay_o),
             "Undiscounted",
             C["green"], C["green"], value_size=16)

    # ── SECTION B: MARKET BREAKDOWN + MONTHLY REVENUE (rows 13+) ─────────────
    spacer_row(ws, 11, 18)
    spacer_row(ws, 12, 4)   # thin accent line above section headers

    ROW_SEC2 = 13
    section_header(ws, f"B{ROW_SEC2}:H{ROW_SEC2}",
                   "  MARKET PARTICIPATION BREAKDOWN", row_height=20)
    section_header(ws, f"J{ROW_SEC2}:P{ROW_SEC2}",
                   "  MONTHLY REVENUE  (€ Millions, SoC-Optimised Strategy)",
                   row_height=20)

    # Market table column headers
    MKT_COLS = ["B", "C", "D", "E", "F", "G"]
    mkt_hdrs = ["Market", "Hours", "% of Year", "Revenue (€)", "% of Rev.", "Avg €/hr"]
    hdr_row = ROW_SEC2 + 1
    ws.row_dimensions[hdr_row].height = 17
    for col_l, hdr in zip(MKT_COLS, mkt_hdrs):
        c = ws[f"{col_l}{hdr_row}"]
        c.value = hdr
        c.fill  = fill(C["green"])
        c.font  = font(bold=True, color=C["white"], size=9)
        c.alignment = align(h="left" if col_l == "B" else "center")
        c.border = border_thin()

    data_start = hdr_row + 1
    for r_off, (mkt, row_d) in enumerate(mkt_grp.iterrows()):
        er = data_start + r_off
        ws.row_dimensions[er].height = 19
        bg = MKT_BG.get(mkt, C["cream"])
        avg_hr = row_d["Revenue"] / row_d["Hours"] if row_d["Hours"] else 0
        vals = [
            FRIENDLY.get(mkt, mkt),
            fmt_int(row_d["Hours"]),
            fmt_pct(row_d["Pct_Hrs"]),
            fmt_eur(row_d["Revenue"]),
            fmt_pct(row_d["Pct_Rev"]),
            fmt_eur(avg_hr),
        ]
        for col_l, v in zip(MKT_COLS, vals):
            c = ws[f"{col_l}{er}"]
            c.value = v
            c.fill  = fill(bg)
            c.font  = font(size=9, bold=(col_l == "B"),
                           color=C["dark_green"] if col_l == "B" else "000000")
            c.alignment = align(h="left" if col_l == "B" else "center")
            c.border = border_thin()

    tot_r = data_start + len(mkt_grp)
    ws.row_dimensions[tot_r].height = 19
    tot_rev = float(mkt_grp["Revenue"].sum())
    tot_hrs = int(mkt_grp["Hours"].sum())
    for col_l, v in zip(
        MKT_COLS,
        ["TOTAL",
         fmt_int(tot_hrs), "100%",
         fmt_eur(tot_rev), "100%",
         fmt_eur(tot_rev / tot_hrs)]
    ):
        c = ws[f"{col_l}{tot_r}"]
        c.value = v
        c.fill  = fill(C["dark_green"])
        c.font  = font(bold=True, color=C["white"], size=9)
        c.alignment = align(h="left" if col_l == "B" else "center")
        c.border = border_thin()

    # Monthly revenue table headers
    MO_COLS  = ["J", "K", "L", "M", "N"]
    mo_hdrs  = ["Month", "Revenue (€ M)", "vs. Spot Naive", "vs. FCR-D Naive", "Dominant Market"]
    ws.row_dimensions[hdr_row].height = 17
    for col_l, hdr in zip(MO_COLS, mo_hdrs):
        c = ws[f"{col_l}{hdr_row}"]
        c.value = hdr
        c.fill  = fill(C["green"])
        c.font  = font(bold=True, color=C["white"], size=9)
        c.alignment = align(h="left" if col_l == "J" else "center")
        c.border = border_thin()

    MONTH_BG = [C["light_green"], C["cream"]]
    for m_off, (month, mo_val) in enumerate(monthly_soc.items()):
        er = data_start + m_off
        ws.row_dimensions[er].height = 19
        bg      = MONTH_BG[m_off % 2]
        period  = month.to_period("M")
        dom_key = dom_mkt.get(period, "")
        dom_nm  = FRIENDLY.get(dom_key, dom_key).split("(")[0].strip()
        fcr_v   = monthly_fcr.iloc[m_off]  if m_off < len(monthly_fcr)  else 0
        spot_v  = monthly_spot.iloc[m_off] if m_off < len(monthly_spot) else 0
        vs_spot = mo_val - spot_v
        vs_fcr  = mo_val - fcr_v

        row_data = [
            month.strftime("%B"),
            fmt_eur_m(mo_val),
            fmt_eur_m(vs_spot, signed=True),
            fmt_eur_m(vs_fcr,  signed=True),
            dom_nm,
        ]
        for col_l, v in zip(MO_COLS, row_data):
            c = ws[f"{col_l}{er}"]
            c.value = v
            c.fill  = fill(bg)
            is_pos = isinstance(v, str) and v.startswith("+")
            is_neg = isinstance(v, str) and v.startswith("-")
            c.font  = font(
                size=9, bold=(col_l == "J"),
                color=C["dark_green"]  if col_l == "J"
                      else C["dark_green"] if is_pos and col_l in ("L","M")
                      else C["red"]   if is_neg and col_l in ("L","M")
                      else "000000")
            c.alignment = align(h="left" if col_l in ("J","N") else "center")
            c.border = border_thin()

    mo_tot_r = data_start + len(monthly_soc)
    ws.row_dimensions[mo_tot_r].height = 19
    for col_l, v in zip(
        MO_COLS,
        ["FULL YEAR",
         fmt_eur_m(monthly_soc.sum()),
         fmt_eur_m(monthly_soc.sum() - monthly_spot.sum(), signed=True),
         fmt_eur_m(monthly_soc.sum() - monthly_fcr.sum(),  signed=True),
         ""]
    ):
        c = ws[f"{col_l}{mo_tot_r}"]
        c.value = v
        c.fill  = fill(C["dark_green"])
        c.font  = font(bold=True, color=C["white"], size=9)
        c.alignment = align(h="left" if col_l == "J" else "center")
        c.border = border_thin()

    # ── SECTION C: ASSUMPTIONS + 20-YEAR CASH FLOW ───────────────────────────
    sec3_start = max(tot_r, mo_tot_r) + 4
    spacer_row(ws, sec3_start - 2, 16)
    spacer_row(ws, sec3_start - 1, 4)

    section_header(ws, f"B{sec3_start}:H{sec3_start}",
                   "  INVESTMENT MODEL ASSUMPTIONS", row_height=20)
    section_header(ws, f"J{sec3_start}:P{sec3_start}",
                   "  20-YEAR FREE CASH FLOW  (€ Millions, Operational Estimate)",
                   row_height=20)

    # Assumption column headers — same 6-column structure as monthly revenue table
    # Columns: B=Parameter  C=Value  D=empty  E=Note (spans E-G)  F,G=continuation
    ASMP_COLS = ["B", "C", "D", "E", "F", "G"]
    asmp_hdr_labels = ["Parameter", "Value", "Note", "", "", ""]
    asmp_hdr = sec3_start + 1
    ws.row_dimensions[asmp_hdr].height = 17
    for col_l, hdr in zip(ASMP_COLS, asmp_hdr_labels):
        c = ws[f"{col_l}{asmp_hdr}"]
        c.value = hdr
        c.fill  = fill(C["green"])
        c.font  = font(bold=True, color=C["white"], size=9)
        c.alignment = align(h="left" if col_l == "B" else "center")
        c.border = border_thin()

    assumptions = [
        ("CAPEX",            f"€{INV['capex_eur'] / 1e6:.0f} M",
         f"€{INV['capex_eur'] / BESS_MW / 1000:.0f}/kW total installed cost"),
        ("OPEX (fixed)",     f"€{INV['opex_fixed_eur']:,.0f} / yr",
         f"{INV['opex_fixed_eur'] / INV['capex_eur']:.1%} of CAPEX annually"),
        ("Revenue Y1",       f"€{rev_ops / 1e6:.2f} M", f"Operational estimate ({haircut} haircut)"),
        ("Revenue growth",   f"{INV['revenue_growth']:.1%} p.a.", "Reserve demand +134% forecast (5 yr)"),
        ("Degradation",      f"{INV['degradation']:.1%} p.a.", "LFP cell capacity loss"),
        ("Cell replacement", f"€{INV['replacement_cost'] / 1e6:.1f} M at yr {INV['replacement_year']}",
         "Cells only; inverters retained"),
        ("Discount rate",    f"{INV['wacc']:.1%} WACC", "Infrastructure equity target"),
        ("Corporation tax",  f"{INV['corp_tax']:.0%}", "Finland"),
        ("Depreciation",     f"{INV['depr_years']} yr straight-line", "Initial CAPEX basis"),
        ("Project life",     f"{INV['project_life']} years", ""),
    ]

    for r_off, row_vals in enumerate(assumptions):
        er = asmp_hdr + 1 + r_off
        ws.row_dimensions[er].height = 19   # match monthly revenue row height
        bg = C["light_green"] if r_off % 2 == 0 else C["cream"]  # match monthly alternating
        for col_l, v in zip(ASMP_COLS, (*row_vals, "", "", "")):
            c = ws[f"{col_l}{er}"]
            c.value = v
            c.fill  = fill(bg)
            c.font  = font(
                size=9,
                bold=(col_l == "B"),
                color=C["dark_green"] if col_l == "B" else "000000"
            )
            c.alignment = align(
                h="left" if col_l in ("B", "D") else "center",
                v="center"
            )
            c.border = border_thin()

    # CF sub-headers
    cf_hdr = sec3_start + 1
    ws.row_dimensions[cf_hdr].height = 17
    for col_l, hdr in zip(["J","K","L","M","N"],
                           ["Year","Revenue","Free CF","Cumul. CF","Status"]):
        c = ws[f"{col_l}{cf_hdr}"]
        c.value = hdr
        c.fill  = fill(C["green"])
        c.font  = font(bold=True, color=C["white"], size=9)
        c.alignment = align(h="center")
        c.border = border_thin()

    for r_off, row_d in enumerate(ops["table"].to_dict("records")):
        er      = cf_hdr + 1 + r_off
        cumfcf  = row_d["Cumulative_FCF"]
        is_repl = row_d["Year"] == INV["replacement_year"]
        ws.row_dimensions[er].height = 17
        bg = (C["light_gold"] if is_repl
              else C["light_red"]   if cumfcf < 0
              else C["cream"]  if r_off % 2 == 0
              else C["white"])
        status = "Cell replacement" if is_repl else ("Payback period" if cumfcf < 0 else "✓")
        rev_s  = fmt_eur_m(row_d["Gross_Revenue"] / 1e6)
        fcf_s  = fmt_eur_m(row_d["Free_Cashflow"] / 1e6, signed=True)
        cum_s  = fmt_eur_m(cumfcf / 1e6, signed=True)
        vals   = [str(row_d["Year"]), rev_s, fcf_s, cum_s, status]
        for col_l, v in zip(["J","K","L","M","N"], vals):
            c = ws[f"{col_l}{er}"]
            c.value = v
            c.fill  = fill(bg)
            is_neg_v = isinstance(v, str) and v.startswith("-")
            is_pos_v = isinstance(v, str) and v.startswith("+")
            c.font  = font(
                size=9,
                color=C["red"]   if is_neg_v and col_l in ("L","M")
                      else C["dark_green"] if is_pos_v and col_l == "M"
                      else C["gold"] if is_repl and col_l == "N"
                      else C["dark_green"] if status == "✓" and col_l == "N"
                      else "000000")
            c.alignment = align(h="left" if col_l == "N" else "center")
            c.border = border_thin()

    # ── FOOTER ────────────────────────────────────────────────────────────────
    last_cf   = cf_hdr + INV["project_life"]
    last_asmp = asmp_hdr + len(assumptions)
    footer_r  = max(last_cf, last_asmp) + 3

    spacer_row(ws, footer_r - 2, 14)
    spacer_row(ws, footer_r - 1, 4)

    ws.row_dimensions[footer_r].height = 32
    merge_cell(ws, f"B{footer_r}:P{footer_r}",
        "Data sources: ENTSO-E Transparency Platform (FI day-ahead spot prices)  ·  "
        "Fingrid Open Data API: FCR-N (317), FCR-D up (318), FCR-D down (283), "
        "mFRR up (244), mFRR down (106)  ·  "
        "CAPEX benchmark: Ember Jan 2026  ·  "
        "IRR benchmark: 3–7% unlevered Western EU merchant BESS, Capstone DC Nov 2025  ·  "
        "Revenue benchmark: Exilion FI €40,700/MW/month H2 2023, Capalo AI Oct 2024  ·  "
        "Model note: SoC-optimised revenue assumes perfect price foresight; "
        f"operational estimate applies {haircut} haircut for bidding friction and availability.",
        bg=C["cream"], fg=C["text"],
        bold=False, size=8, italic=True, h="left", wrap=True)

    ws.print_area = f"A1:Q{footer_r}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage   = True
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 0

    DASHBOARD_FILE.parent.mkdir(exist_ok=True)
    wb.save(DASHBOARD_FILE)
    print(f"  Saved {DASHBOARD_FILE.relative_to(DASHBOARD_FILE.parent.parent)}")


def main():
    print("BESS pipeline, step 3: dashboard")
    try:
        df_p, df_s = load_tables()
    except Exception as e:
        raise SystemExit(f"No data in the database ({e.__class__.__name__}). "
                         "Run fetch_and_simulate.py first.")
    build_dashboard(add_benchmarks(df_p), df_s)


if __name__ == "__main__":
    main()