"""
Extended Data Fig. 1 — gas price sensitivity of the N-fertiliser cost increase.

Uses the same cost model as 03_affordability_results.py (DECHEMA bottom-up cost
function for fossil ammonia, 2025 EU ETS on emissions above the 2021–2025
benchmark of 1.570 t CO2/t NH3, differential approach for the N-fertiliser
premium). Constants are imported from script 03 without rebuilding its workbook.

Run from the scripts/ directory (after 03_affordability_results.py):
    python 09_ext_fig1_gas_price_sensitivity.py
Writes ../outputs/ext_fig1_gas_price_sensitivity.png/.pdf/.svg
"""
import ast
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# --- read constants from script 03 (single source of truth) ---
src = open("03_affordability_results.py", encoding="utf-8").read()
C = {}
for node in ast.parse(src).body:
    if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
        name = node.targets[0].id
        if name in {"B", "FX", "CO2_INTENSITY_NH3", "ETS_PRICE_2025", "NH3_AN", "NH3_UREA", "CO2_UREA",
                    "CO2_COST", "SHARE_AN", "SHARE_UREA", "NG_GJ", "ELEC_EUR", "ELEC_MWH", "MAINT_G", "WATER_G", "CAPEX_G"}:
            C[name] = eval(compile(ast.Expression(node.value), "03", "eval"), {}, C)
    elif isinstance(node, ast.Assign) and isinstance(node.targets[0], ast.Tuple):
        pass
# multi-assignments on one line in script 03 (e.g. "NG_GJ = 32.2; ELEC_EUR = 60; ...")
for line in src.splitlines():
    if line.startswith(("NH3_AN", "SHARE_AN", "NG_GJ")):
        for part in line.split("#")[0].split(";"):
            k, v = part.split("=")
            C[k.strip()] = float(v)
FREE_ALLOC = 1.570 / C["CO2_INTENSITY_NH3"]          # as in script 03
ETS_EUR = C["CO2_INTENSITY_NH3"] * C["ETS_PRICE_2025"] * (1 - FREE_ALLOC)
N_MIX = C["SHARE_AN"] * 0.34 + C["SHARE_UREA"] * 0.46

def fossil_usd(gas_eur_mwh):
    gas = gas_eur_mwh / 3.6 * C["NG_GJ"]
    return (gas + C["ELEC_EUR"] * C["ELEC_MWH"] + C["MAINT_G"] + C["WATER_G"] + C["CAPEX_G"] + ETS_EUR) * C["FX"]

def n_increase(lcoa_green, fossil):
    dl = lcoa_green - fossil
    d_mix = C["SHARE_AN"] * dl * C["NH3_AN"] + C["SHARE_UREA"] * (dl * C["NH3_UREA"] + C["CO2_COST"] * C["CO2_UREA"])
    return d_mix / (N_MIX * 1000) / C["FX"] / C["B"] * 100

LCOA = [("Low", 815), ("Medium", 1054), ("High", 1308)]
GAS = [("2015–2020 average", 16.5), ("2023–2024 average", 38.0), ("2022 annual average", 131.0)]

vals = [[n_increase(l, fossil_usd(g)) for _, l in LCOA] for _, g in GAS]
fossils = [fossil_usd(g) for _, g in GAS]
for (lab, g), v, f in zip(GAS, vals, fossils):
    print(f"{lab:22s} gas ${g*C['FX']:.0f}/MWh  fossil ${f:,.0f}/t  " + "  ".join(f"{x:+.0f}%" for x in v))

# --- figure ---
BLUES = ["#bccad8", "#87a1b8", "#3d6b93"]; GREENS = ["#4c9f68", "#82b991", "#a8cfb2"]
fig, ax = plt.subplots(figsize=(10, 6.4)); fig.patch.set_facecolor("#fafaf8"); ax.set_facecolor("#fafaf8")
w = 0.165; xs = [0, 1, 2]
for j, (name, l) in enumerate(LCOA):
    for i, x in enumerate(xs):
        v = vals[i][j]; col = BLUES[j] if v >= 0 else GREENS[j]
        ax.bar(x + (j - 1) * w * 1.03, v, w, color=col, label=f"{name} (${l:,}/t)" if i == 0 else None, zorder=3)
        ax.text(x + (j - 1) * w * 1.03, v + (2 if v >= 0 else -2), f"{v:+.0f}%", ha="center",
                va="bottom" if v >= 0 else "top", fontsize=10, color="#222" if v >= 0 else "#2e6b3e")
ax.axhline(0, color="#444", lw=1)
ax.axhspan(-62, 0, color="#eef5ee", alpha=0.6, zorder=0)
ax.axhline(65, color="#c0504d", lw=0.9, ls=":")
ax.text(2.45, 66.5, "Main analysis reference,\nMedium scenario (+65%)", ha="right", va="bottom",
        fontsize=9, style="italic", color="#c0504d")
ax.set_xticks(xs); ax.set_xticklabels([f"{lab}\n(Gas ${g*C['FX']:.0f}/MWh)" for lab, g in GAS], fontsize=11)
for x, f in zip(xs, fossils):
    ax.text(x, -80, f"Fossil LCOA: ${f:,.0f}/t", ha="center", fontsize=9, color="#777")
ax.set_ylim(-62, 108); ax.set_ylabel("Cost increase on N-fertilizer (%)", fontsize=11)
ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, p: f"{v:.0f}%"))
ax.grid(axis="y", color="#e6e6e6", zorder=0)
for s in ["top", "right", "left"]: ax.spines[s].set_visible(False)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=3, frameon=False, fontsize=10)
fig.subplots_adjust(bottom=0.2, top=0.88)
for ext in ("png", "pdf", "svg"):
    fig.savefig(f"../outputs/ext_fig1_gas_price_sensitivity.{ext}", dpi=300, facecolor=fig.get_facecolor())
print("saved")
