"""
Affordability index builder.

Linear min-max normalisation (as in the manuscript, Methods Eq. 1), with
log-transformed min-max reported for comparison; CENTRAL scenario.

All green premiums are read from ../outputs/03_affordability_results.xlsx
(run 03_affordability_results.py first), so that both scripts use the same
fossil reference ($457/t NH3 incl. 2025 EU ETS above the 1.570 t CO2/t NH3
benchmark) and the same central LCOA ($1,054/t NH3).

Sheets:
    01_Affordability_Comparison   full normalisation (MM + Z-score; log MM for comparison)
    02_Ranking                    sorted ranking
    03_PRODCOM_Comparison         factory-gate vs retail green premium

Run from the scripts/ directory:
    python 04_affordability_index.py
Writes ../outputs/04_affordability_index.xlsx.
"""

import numpy as np
from scipy import stats
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook
import re

FONT_NAME = "Arial"
NAVY      = "203864"
HDR_BLUE  = "2E5FA3"
SUB_BLUE  = "E8EEF7"
ROW_A     = "FFFFFF"
ROW_B     = "F2F2F2"
KEY_GREEN = "E2EFDA"
WARN_ORG  = "FFC000"


TARGET_SECTORS = {
    "C101 – Meat Processing",
    "C106 – Grain Mill & Starch",
    "C105 – Dairy Processing",
    "C109 – Animal Feed (ICF)",
    "C104 – Oils & Fats",
}

def _side():    return Side(style="thin")
def _border():  return Border(left=_side(), right=_side(), top=_side(), bottom=_side())
def _al(h="center", wrap=True): return Alignment(horizontal=h, vertical="center", wrap_text=wrap)
def _fill(hex_): return PatternFill("solid", start_color=hex_, end_color=hex_)

def sc(ws, row, col, val, fmt=None, bg=None, bold=False, sz=10, color="000000", halign="center"):
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name=FONT_NAME, bold=bold, size=sz, color=color)
    c.border = _border(); c.alignment = _al(halign)
    if bg: c.fill = _fill(bg)
    if fmt: c.number_format = fmt
    return c

def hdr(ws, row, col, val, bg=HDR_BLUE, color="FFFFFF"):
    return sc(ws, row, col, val, bg=bg, bold=True, color=color)

def title_row(ws, row, ncols, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = Font(name=FONT_NAME, bold=True, size=11, color="FFFFFF")
    c.fill = _fill(NAVY); c.alignment = _al(); c.border = _border()

# ------------------------------------------------------------
# RAW DATA (CENTRAL scenario) — read from the output of script 03
# ------------------------------------------------------------
_wb03 = load_workbook("../outputs/03_affordability_results.xlsx", data_only=True)
_gp = _wb03["2. Green Premium Calcs"]

def _row_value(label, col, exact=True):
    """Return the value in column `col` of the first row whose column A matches `label`."""
    for row in _gp.iter_rows():
        a = str(row[0].value or "").strip()
        if (a == label) if exact else a.startswith(label):
            return row[col - 1].value
    raise KeyError(f"Row '{label}' not found in 03_affordability_results.xlsx")

# CENTRAL N-fertiliser premium (EUR/kg N), taken from the header line of script 03
P = float(re.search(r"Central \+€([0-9.]+)", _gp["A2"].value).group(1))

# Sector endpoints: summary block of script 03, column D = GP CEN
DATA = [
    ("C104 – Oils & Fats",         "Oilseed Oils",          _row_value("C104 – Oils & Fats", 4),   "Approach 1",  "Rapeseed Oil (1L)"),
    ("NACE 10.89 – Eggs",          "—",                     _row_value("NACE 10.89 – Eggs", 4),    "Approach 2",  "Eggs (10)"),
    ("C101 – Meat Processing",     "Meat & Meat Products",  _row_value("C101 – Meat", 4),          "Approach 2",  "Ø Chicken+Pork+Beef (PRODCOM value-wtd)"),
    ("C105 – Dairy Processing",    "Dairy",                 _row_value("C105 – Dairy", 4),         "Approach 2",  "Milk (1L)"),
    ("C106 – Grain Mill & Starch", "Grain-Mill & Bakery",   _row_value("C106 – Grain mill", 4),    "Approach 1",  "Bread-only (NACE 1071)"),
    ("C109 – Animal Feed (ICF)",   "Prepared Animal Feeds", _row_value("C109 – Animal Feed", 4),   "Approach 2b", "ICF-only on end products (FEFAC wtd)"),
    ("C110 – Beer",                "Beer",                  _row_value("C110 – Beer", 4),          "Approach 1",  "Beer (0.5L)"),
    ("C108 – Sugar",               "Refined Sugar",         _row_value("C108 – Sugar", 4),         "Approach 1",  "Carbonated Drink (1L)"),
]

N = len(DATA)
gp_cen = [d[2] for d in DATA]

# ---- MIN-MAX (linear, inverted) — used in the manuscript ----
gp_min_lin = min(gp_cen); gp_max_lin = max(gp_cen)
mm_scores = [(gp_max_lin - gp) / (gp_max_lin - gp_min_lin) for gp in gp_cen]

# ---- Z-SCORE (linear, inverted, rescaled) ----
gp_mean = np.mean(gp_cen); gp_std = np.std(gp_cen, ddof=1)
z_raw    = [(gp - gp_mean) / gp_std for gp in gp_cen]
z_inv    = [-z for z in z_raw]
z_rmin   = min(z_inv); z_rmax = max(z_inv)
z_scores = [(z - z_rmin) / (z_rmax - z_rmin) for z in z_inv]

# ---- LOG-TRANSFORMED MIN-MAX (for comparison only) ----
ln_gp  = [np.log(gp) for gp in gp_cen]
ln_min = min(ln_gp); ln_max = max(ln_gp)
mm_log = [(ln_max - lg) / (ln_max - ln_min) for lg in ln_gp]

# ---- RANKS ----
rank_mm = [0]*N; rank_z = [0]*N
for pos, idx in enumerate(sorted(range(N), key=lambda i: -mm_scores[i])): rank_mm[idx] = pos+1
for pos, idx in enumerate(sorted(range(N), key=lambda i: -z_scores[i])):  rank_z[idx]  = pos+1
rho, _ = stats.spearmanr(rank_mm, rank_z)
rho_log, _ = stats.spearmanr(mm_scores, mm_log)


# ------------------------------------------------------------
# PRODCOM DATA (for Sheet 04)
# ------------------------------------------------------------
PRODCOM = [
    ("C104 – Oils & Fats",     1332,  6532e3,   7.42e9, "10412410+10415600", "Crude+refined rapeseed oil"),
    ("C101 – Meat Processing",  2692, 41210e3, 129.2e9, "1011+1012 primary", "Beef+pork+poultry cuts (excl. offals/fats)"),
    ("C105 – Dairy Processing", 2172, 77380e3, 133.0e9, "1051xxxx",          "All dairy (milk, cheese, yogurt, butter)"),
    ("C106 – Grain Mill",       1058, 96920e3, 159.3e9, "1061+1071+1072+73", "Flour+bread+pasta+biscuits+malt"),
    ("C108 – Sugar",             139, 17910e3,  13.6e9, "10811xxx",          "Raw beet + white sugar"),
    ("C109 – Animal Feed",      1891,159000e3,  62.6e9, "1091xxxx",          "Compound feed (ICF)"),
    ("C110 – Beer",              107, 30302e3,  31.9e9, "11051000",          "Beer"),
]

# Like-for-like retail GPs (matched to PRODCOM product level)
# Compound feed recipe GP (Approach 3, FEFAC-weighted) is not reported as a single
# central value in script 03. It was 0.0370 at a central N premium of EUR 0.806/kg N
# and scales linearly with the N premium (as all other GPs do), so it is rescaled here.
_RECIPE_GP_REF, _P_REF = 0.03700, 0.806
RETAIL_MATCHED = {
    "C104 – Oils & Fats":     (_row_value("C104 – Oils & Fats", 4), "Rapeseed Oil (1L), €2.20/L"),
    "C101 – Meat Processing":  (_row_value("C101 – Meat", 4), "Ø Chicken+Pork+Beef (retail, yield-corrected)"),
    "C105 – Dairy Processing": (_row_value("C105 – Dairy", 4), "Milk (1L), €1.544"),
    "C106 – Grain Mill":       (_row_value("C106 – Grain mill", 4), "Bread-only (retail)"),
    "C108 – Sugar":            (_row_value("Refined Sugar (1 kg)", 6), "Refined Sugar (1kg), €1.429"),
    "C109 – Animal Feed":      (_RECIPE_GP_REF * P / _P_REF, "Compound Feed recipe GP (Approach 3, FEFAC wtd)"),
    "C110 – Beer":             (_row_value("C110 – Beer", 4), "Beer (0.5L), €1.041"),
}

# Compute PRODCOM GPs
prodcom_rows = []
for name, n_kt, output_t, val_eur, codes, note in PRODCOM:
    price_t = val_eur / output_t
    n_per_t = n_kt * 1e6 / output_t
    gp_p = n_per_t * P / price_t
    gp_r, prod_r = RETAIL_MATCHED[name]
    prodcom_rows.append((name, n_kt, output_t, price_t, n_per_t, gp_p, gp_r, prod_r, codes, note))

NP = len(prodcom_rows)
p_vals = [x[5] for x in prodcom_rows]; r_vals = [x[6] for x in prodcom_rows]
p_rank = [0]*NP; r_rank_p = [0]*NP
for pos, idx in enumerate(sorted(range(NP), key=lambda i: -p_vals[i])): p_rank[idx] = pos+1
for pos, idx in enumerate(sorted(range(NP), key=lambda i: -r_vals[i])): r_rank_p[idx] = pos+1
rho_pr, _ = stats.spearmanr(p_rank, r_rank_p)


# ------------------------------------------------------------
# SHEET 1 — Comparison
# ------------------------------------------------------------
def build_comparison(wb):
    ws = wb.active; ws.title = "01_Affordability_Comparison"
    NC = 11

    title_row(ws, 1, NC,
        "Affordability (Green Premium) – Min-Max vs. Z-Score  "
        f"|  n={N}  |  Score 1 = Most Affordable  |  CENTRAL scenario (+€{P:.3f}/kg N)")
    ws.row_dimensions[1].height = 22

    for c1, c2, text in [
        (1, 2, "Sector"), (3, 5, "Green Premium CEN (%)"),
        (6, 8, "Min-Max (inverted)"),
        (9, 11, "Z-Score (inv., rescaled 0–1)"),
    ]:
        ws.merge_cells(start_row=2, start_column=c1, end_row=2, end_column=c2)
        c = ws.cell(2, c1, text)
        c.font = Font(name=FONT_NAME, bold=True, size=10, color="FFFFFF")
        c.fill = _fill(HDR_BLUE); c.alignment = _al(); c.border = _border()
    ws.row_dimensions[2].height = 24

    for j, h in enumerate([
        "Rank", "NACE Sector",
        "GP CEN (%)", "ln(GP)", "Representative Product",
        "Score\n(MM)", "Log MM\n(comparison)", "Rank",
        "Z(GP)\nraw", "Score\n(Z, resc.)", "Rank\n(Z)",
    ]):
        hdr(ws, 3, j+1, h, bg=SUB_BLUE, color="000000")
    ws.row_dimensions[3].height = 44

    order = sorted(range(N), key=lambda i: rank_mm[i])
    for i, idx in enumerate(order):
        r = 4 + i; d = DATA[idx]
        bg = ROW_A if i % 2 == 0 else ROW_B
        ist = d[0] in TARGET_SECTORS
        ws.row_dimensions[r].height = 23
        def s(col, val, fmt=None, extra_bold=False, halign="center"):
            sc(ws, r, col, val, fmt=fmt, bg=bg, bold=(ist or extra_bold), halign=halign)
        sc(ws, r, 1, rank_mm[idx], bg=bg, bold=True, sz=11)
        s(2, d[0], halign="left")
        s(3, d[2], "0.00%", extra_bold=True); s(4, ln_gp[idx], "0.000")
        s(5, d[4], halign="left")
        s(6, mm_scores[idx], "0.0000", extra_bold=True); s(7, mm_log[idx], "0.0000")
        s(8, rank_mm[idx])
        s(9, z_raw[idx], "0.000")
        s(10, z_scores[idx], "0.0000", extra_bold=True); s(11, rank_z[idx])

    r_key = 4 + N + 1
    ws.merge_cells(f"A{r_key}:{get_column_letter(NC)}{r_key}")
    c = ws.cell(r_key, 1,
        f"Key finding: Min-Max, Z-score and log-transformed Min-Max produce identical rankings "
        f"(Spearman ρ = {rho:.3f} and {rho_log:.3f}).")
    c.font = Font(name=FONT_NAME, bold=True, size=10); c.fill = _fill(KEY_GREEN)
    c.alignment = _al("left"); c.border = _border()
    ws.row_dimensions[r_key].height = 32

    for k, note in enumerate([
        "  1. Green Premium = % retail price increase from switching all synthetic N from grey to green ammonia. Lower GP = more affordable = higher score.",
        "  2. Min-Max (linear, as in the manuscript, Methods Eq. 1): score_i = (GP_max − GP_i) / (GP_max − GP_min). Inverted: lowest GP → score 1.0. Scores used in Fig. 6.",
        "  3. Log-transformed Min-Max for comparison only: score_i = (ln(GP_max) − ln(GP_i)) / (ln(GP_max) − ln(GP_min)). GP spans >1 order of magnitude (0.05%–2.87%). Rank order identical to linear Min-Max; score levels differ.",
        "  4. Regulatory Reach basis for animal products. Rapeseed Oil 100% (no co-product allocation). See GP Calculations workbook.",
        "  5. C109: ICF-only N on animal end products (Approach 2b). Roughage and on-farm feed stay grey.",
        f"  6. Based on 03_affordability_results.xlsx: fossil reference $457/t (incl. 2025 EU ETS above the 1.570 t CO2/t NH3 benchmark). CENTRAL premium = EUR {P:.3f}/kg N.",
    ]):
        rn = r_key + 1 + k
        ws.merge_cells(f"A{rn}:{get_column_letter(NC)}{rn}")
        c = ws.cell(rn, 1, note)
        c.font = Font(name=FONT_NAME, size=9); c.alignment = _al("left"); c.border = _border()

    for col, w in zip("ABCDEFGHIJK", [7, 30, 11, 10, 34, 12, 12, 8, 10, 12, 8]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"


# ------------------------------------------------------------
# SHEET 2 — Ranking
# ------------------------------------------------------------
def build_ranking(wb):
    ws = wb.create_sheet("02_Ranking"); NC = 8

    title_row(ws, 1, NC,
        f"Affordability Ranking – Min-Max (linear)  |  ρ={rho:.3f}")
    for j, h in enumerate(["Rank","NACE Sector","GP CEN (%)",
        "Afford. Score\n(MM)","Afford. Score\n(Z, resc.)",
        "Score\nDifference","Log MM Score\n(comparison)","Representative Product"]):
        hdr(ws, 2, j+1, h)
    ws.row_dimensions[2].height = 36

    for i, idx in enumerate(sorted(range(N), key=lambda i: rank_mm[i])):
        r = 3+i; d = DATA[idx]; bg = ROW_A if i%2==0 else ROW_B; ist = d[0] in TARGET_SECTORS
        ws.row_dimensions[r].height = 23
        sc(ws,r,1,rank_mm[idx],bg=bg,bold=True)
        sc(ws,r,2,d[0],bg=bg,bold=ist,halign="left"); sc(ws,r,3,d[2],"0.00%",bg=bg,bold=True)
        sc(ws,r,4,round(mm_scores[idx],4),"0.0000",bg=bg,bold=True)
        sc(ws,r,5,round(z_scores[idx],4),"0.0000",bg=bg,bold=True)
        sc(ws,r,6,round(abs(mm_scores[idx]-z_scores[idx]),4),"0.0000",bg=bg)
        sc(ws,r,7,round(mm_log[idx],4),"0.0000",bg=bg)
        sc(ws,r,8,d[4],bg=bg,halign="left")

    r_rob = 3+N+2
    ws.merge_cells(f"A{r_rob}:H{r_rob}")
    c = ws.cell(r_rob, 1,
        f"Robustness: Spearman ρ = {rho:.3f} (MM vs Z) and {rho_log:.3f} (MM vs log MM). "
        f"All {N} sectors identical rank order; score levels differ between linear and log MM.")
    c.font = Font(name=FONT_NAME, size=9); c.alignment = _al("left")
    c.border = _border(); ws.row_dimensions[r_rob].height = 32

    for col, w in zip("ABCDEFGH", [7, 30, 12, 14, 14, 14, 14, 38]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"


# ------------------------------------------------------------
# SHEET 4 — PRODCOM Comparison
# ------------------------------------------------------------
def build_prodcom(wb):
    ws = wb.create_sheet("03_PRODCOM_Comparison")
    NC = 15

    title_row(ws, 1, NC,
        f"PRODCOM Factory-Gate GP vs. Retail GP (like-for-like)  |  CENTRAL scenario  |  Spearman ρ = {rho_pr:.3f}")
    ws.row_dimensions[1].height = 22

    for c1, c2, text in [
        (1, 2, "Sector"), (3, 8, "PRODCOM Factory-Gate"),
        (9, 11, "Retail (matched product level)"), (12, 15, "Comparison"),
    ]:
        ws.merge_cells(start_row=2, start_column=c1, end_row=2, end_column=c2)
        c = ws.cell(2, c1, text)
        c.font = Font(name=FONT_NAME, bold=True, size=10, color="FFFFFF")
        c.fill = _fill(HDR_BLUE); c.alignment = _al(); c.border = _border()
    ws.row_dimensions[2].height = 24

    for j, h in enumerate([
        "NACE Sector", "PRODCOM Codes",
        "Emb. N (kt)", "Output (Mt)", "Price (€/t)", "N/t (kg)", "GP PRODCOM (%)", "Rank (P)",
        "GP Retail (%)", "Rank (R)", "Product (Retail, matched)",
        "Ratio\nP / R", "Rank\nShift", "Driver of difference", "",
    ]):
        hdr(ws, 3, j+1, h, bg=SUB_BLUE, color="000000")
    ws.row_dimensions[3].height = 44

    drivers = {
        "C104 – Oils & Fats":     "Crude oil (1,136€/t) vs retail (2,418€/t). Both measure rapeseed oil.",
        "C101 – Meat Processing":  "PRODCOM avg all cuts (3,135€/t) vs retail premium cuts (~10,875€/t).",
        "C105 – Dairy Processing": "PRODCOM avg all dairy (1,719€/t) incl. cheese; retail = fresh milk only.",
        "C106 – Grain Mill":       "PRODCOM incl. high-value bakery (1,644€/t); retail = bread-only.",
        "C108 – Sugar":            "Both = refined sugar. PRODCOM 762€/t vs retail 1,429€/t. Pure markup.",
        "C109 – Animal Feed":      "Both = compound feed level. PRODCOM 394€/t vs recipe-weighted cost.",
        "C110 – Beer":             "PRODCOM 1,054€/t vs retail ~2,082€/t. Standard markup.",
    }

    order = sorted(range(NP), key=lambda i: p_rank[i])
    for i, idx in enumerate(order):
        r = 4 + i
        name, n_kt, output_t, price_t, n_per_t, gp_p, gp_r, prod_r, codes, note = prodcom_rows[idx]
        bg = ROW_A if i % 2 == 0 else ROW_B
        ws.row_dimensions[r].height = 28

        ratio = gp_p / gp_r if gp_r > 0 else 0
        shift = r_rank_p[idx] - p_rank[idx]
        shift_str = f"{'↑' if shift > 0 else '↓'}{abs(shift)}" if shift != 0 else "="
        is_shift = abs(shift) >= 2

        sc(ws, r, 1, name, bg=bg, bold=True, halign="left")
        sc(ws, r, 2, codes, bg=bg, halign="left", sz=9)
        sc(ws, r, 3, n_kt, "#,##0", bg=bg)
        sc(ws, r, 4, output_t / 1e6, "0.0", bg=bg)
        sc(ws, r, 5, price_t, "#,##0", bg=bg, bold=True)
        sc(ws, r, 6, n_per_t, "0.0", bg=bg)
        sc(ws, r, 7, gp_p, "0.00%", bg=bg, bold=True)
        sc(ws, r, 8, p_rank[idx], bg=bg, bold=True)
        sc(ws, r, 9, gp_r, "0.00%", bg=bg, bold=True)
        sc(ws, r, 10, r_rank_p[idx], bg=bg, bold=True)
        sc(ws, r, 11, prod_r, bg=bg, halign="left", sz=9)
        sc(ws, r, 12, ratio, "0.0×", bg=bg)
        sc(ws, r, 13, shift_str, bg=WARN_ORG if is_shift else bg, bold=is_shift)
        sc(ws, r, 14, drivers.get(name, ""), bg=bg, halign="left", sz=9)

    # Key finding
    r = 4 + NP + 1
    ws.merge_cells(f"A{r}:O{r}")
    c = ws.cell(r, 1,
        f"Spearman ρ = {rho_pr:.3f} between PRODCOM and retail rankings (like-for-like). "
        "5/7 sectors identical rank. Remaining shifts (±1) reflect factory-gate vs. retail price differences, not product mismatch.")
    c.font = Font(name=FONT_NAME, bold=True, size=10); c.fill = _fill(KEY_GREEN)
    c.alignment = _al("left"); c.border = _border()
    ws.row_dimensions[r].height = 36

    # Reference: end-product GPs
    r += 2
    ws.merge_cells(f"A{r}:O{r}")
    c = ws.cell(r, 1, "REFERENCE: End-product retail GPs used in the primary Affordability index (Sheets 01–03)")
    c.font = Font(name=FONT_NAME, bold=True, size=10, color=HDR_BLUE)
    c.alignment = _al("left"); c.border = _border()
    r += 1
    sc(ws, r, 1, "C108 – Sugar", bg=SUB_BLUE, halign="left", bold=True)
    sc(ws, r, 2, "Carbonated Drink (1L)", bg=SUB_BLUE, halign="left")
    sc(ws, r, 3, 0.00050, "0.00%", bg=SUB_BLUE, bold=True)
    sc(ws, r, 4, "← used in index (end product)", bg=SUB_BLUE, halign="left", sz=9)
    ws.merge_cells(f"D{r}:O{r}")
    r += 1
    sc(ws, r, 1, "C109 – Animal Feed", bg=SUB_BLUE, halign="left", bold=True)
    sc(ws, r, 2, "ICF-only on end products", bg=SUB_BLUE, halign="left")
    sc(ws, r, 3, 0.00455, "0.00%", bg=SUB_BLUE, bold=True)
    sc(ws, r, 4, "← used in index (Approach 2b: ICF N on animal end products)", bg=SUB_BLUE, halign="left", sz=9)
    ws.merge_cells(f"D{r}:O{r}")

    # Notes
    r += 2
    for k, note in enumerate([
        "  1. Like-for-like: C108 = Refined Sugar GP (1.00%) in both columns. C109 = Compound Feed recipe GP (5.37%, Approach 3). Matched product levels for fair comparison.",
        "  2. Primary index (Sheets 01–03) uses end-product retail GPs: Carbonated Drink for C108, ICF-only on end products for C109. These are the consumer-facing measures.",
        "  3. PRODCOM prices are factory-gate (ex-works), excluding retail margins, distribution, packaging, VAT.",
        "  4. C106 is the only sector where PRODCOM GP < Retail GP: PRODCOM includes high-value bakery in the NACE 106 aggregate.",
        "  5. Eggs (NACE 10.89) excluded: shell eggs = NACE 01.47 (primary agriculture), not in PRODCOM manufacturing.",
        "  6. PRODCOM GP = direct cost pressure at regulated node. Retail GP = consumer-facing affordability. High ρ confirms consistent rankings.",
    ]):
        rn = r + k
        ws.merge_cells(f"A{rn}:O{rn}")
        c = ws.cell(rn, 1, note)
        c.font = Font(name=FONT_NAME, size=9); c.alignment = _al("left"); c.border = _border()

    ws.column_dimensions["A"].width = 24; ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 10; ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 11; ws.column_dimensions["F"].width = 9
    ws.column_dimensions["G"].width = 13; ws.column_dimensions["H"].width = 8
    ws.column_dimensions["I"].width = 12; ws.column_dimensions["J"].width = 8
    ws.column_dimensions["K"].width = 32; ws.column_dimensions["L"].width = 9
    ws.column_dimensions["M"].width = 8; ws.column_dimensions["N"].width = 46
    ws.column_dimensions["O"].width = 2
    ws.freeze_panes = "A4"


# ------------------------------------------------------------
# MAIN
# ------------------------------------------------------------
def main():
    wb = Workbook()
    build_comparison(wb)
    build_ranking(wb)
    build_prodcom(wb)
    out = "../outputs/04_affordability_index.xlsx"

    # Apply unified visual styling for the replication package (see _styling.py)
    from _styling import apply_unified_styling
    apply_unified_styling(wb)

    wb.save(out)
    print(f"Saved -> {out}")
    print(f"\nSpearman ρ (MM vs Z) = {rho:.3f};  ρ (MM vs log MM) = {rho_log:.3f}")
    print(f"Spearman ρ (PRODCOM vs Retail, like-for-like) = {rho_pr:.3f}")
    print(f"\nAffordability Ranking (linear min-max, CENTRAL):")
    print(f"{'Rk':<4} {'Sector':<30} {'GP CEN':>8} {'MM':>9} {'Log MM':>9}")
    print("-" * 68)
    for idx in sorted(range(N), key=lambda i: rank_mm[i]):
        star = " ◄" if DATA[idx][0] in TARGET_SECTORS else ""
        print(f"  {rank_mm[idx]:<2}  {DATA[idx][0]:<30} {gp_cen[idx]*100:>7.2f}%"
              f"  {mm_scores[idx]:.4f}   {mm_log[idx]:.4f}{star}")
    print(f"\nPRODCOM vs Retail (like-for-like):")
    print(f"{'Sector':<24} {'PRODCOM':>9} {'Rk':>3}  {'Retail':>9} {'Rk':>3}  {'Shift':>5}")
    print("-" * 58)
    for idx in sorted(range(NP), key=lambda i: p_rank[i]):
        name = prodcom_rows[idx][0]; gp_p = prodcom_rows[idx][5]; gp_r = prodcom_rows[idx][6]
        shift = r_rank_p[idx] - p_rank[idx]
        arrow = f"{'↑' if shift>0 else '↓'}{abs(shift)}" if shift != 0 else "="
        print(f"  {name:<22} {gp_p*100:>7.2f}%  {p_rank[idx]:>2}   {gp_r*100:>7.2f}%  {r_rank_p[idx]:>2}   {arrow:>4}")

if __name__ == "__main__":
    main()
