# ================================================================
# NEW GROUPED HEATMAP: Regions grouped by HC-employment quantiles
# ================================================================

import os
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.patches import Patch
import matplotlib.colors as mcolors

def clip_values(values, percentile=95):
    """Return max cap based on percentile to reduce influence of extreme outliers."""
    finite_vals = [v for v in values if np.isfinite(v)]
    if len(finite_vals) == 0:
        return 1.0
    return np.nanpercentile(finite_vals, percentile)

# ----------------------------------------------------------------
# INPUT PATHS (ANPASSEN!)
# ----------------------------------------------------------------
vuln_path = r"/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/02_Master_Framework/output/JTF Regions/Adjusted for merge/01_JRF_Region_Ranking_NUTS2_1_0.xlsx"
flows_path = r"/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/04_JTF_Finances_Details/Data_used/2021-2027_JTF_Finances_Details_with_NUTS_20251115.csv"

out_dir = r"/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/07_Visualizations/07_HighCarbon_Employment/Barchart_€perhigh carbonjob"

# OUTPUT
grouped_dir = os.path.join(out_dir, "Grouped_Heatmap")
os.makedirs(grouped_dir, exist_ok=True)

# ================================================================
# 1. LOAD VULNERABILITY DATA
# ================================================================
col_code = "NUTS 2 Code"
col_share = "Share High Carbon Employment NUTS 2 2019"
col_total_emp = "Total Employment 2019"

vuln = pd.read_excel(vuln_path)
vuln[col_share] = pd.to_numeric(vuln[col_share], errors="coerce")
vuln[col_total_emp] = pd.to_numeric(vuln[col_total_emp], errors="coerce")
vuln["high_carbon_jobs"] = vuln[col_share] * vuln[col_total_emp]

vuln_small = vuln[[col_code, col_share, col_total_emp, "high_carbon_jobs"]].copy()

# ================================================================
# 2. LOAD JTF FLOWS AND KEEP 'OTHER' AGAIN
# ================================================================
flows = pd.read_csv(flows_path)
flows = flows[flows["dimension_type"] == "Intervention Field"].copy()

flows["NUTS 1 Code"] = flows["NUTS 1 Code"].replace({"AT1/AT2": np.nan, "HU2/HU3": np.nan})
flows = flows[~flows["ms"].isin(["NL", "PT", "FR"])].copy()

flows["Policy Category Title"] = flows["Policy Category Title"].astype(str).str.strip().str.title()

# REMOVE ONLY "Technical Assistance"
flows = flows[flows["Policy Category Title"].str.lower() != "technical assistance"].copy()

for col in ["cofinancing_rate", "eu_amount"]:
    flows[col] = pd.to_numeric(flows[col], errors="coerce")

flows["total_amount"] = flows["eu_amount"] / flows["cofinancing_rate"]

# ================================================================
# 3. MATCH REGIONS (NUTS2 → NUTS1 → MS)
# ================================================================
m1 = flows.merge(vuln_small, left_on="NUTS 2 Code", right_on=col_code, how="left")
matched = m1[~m1["high_carbon_jobs"].isna()].copy()
unmatched = m1[m1["high_carbon_jobs"].isna()].copy()
unmatched = unmatched.drop(columns=[col_code, col_share, col_total_emp, "high_carbon_jobs"])

m2 = unmatched.merge(vuln_small, left_on="NUTS 1 Code", right_on=col_code, how="left")
matched = pd.concat([matched, m2[~m2["high_carbon_jobs"].isna()]], ignore_index=True)
unmatched = m2[m2["high_carbon_jobs"].isna()].copy()
unmatched = unmatched.drop(columns=[col_code, col_share, col_total_emp, "high_carbon_jobs"])

m3 = unmatched.merge(vuln_small, left_on="ms", right_on=col_code, how="left")
matched = pd.concat([matched, m3[~m3["high_carbon_jobs"].isna()]], ignore_index=True)

matched = matched.rename(columns={col_code: "region_code"})

matched = matched[matched["region_code"].astype(str).str.len() > 2]
matched = matched[matched["high_carbon_jobs"] > 0]

# ================================================================
# 4. AGGREGATE FLOWS BY REGION × POLICY CATEGORY
# ================================================================
group = (
    matched.groupby(["region_code", "Policy Category Title", col_share], as_index=False)
    .agg(total_amount_sum=("total_amount", "sum"))
)

# ================================================================
# 5. REGION TOTALS + PERCENT SHARES PER POLICY
# ================================================================
region_totals = (
    group.groupby("region_code", as_index=False)
    .agg(region_total=("total_amount_sum", "sum"))
)

group = group.merge(region_totals, on="region_code", how="left")
group["pct_share"] = 100 * group["total_amount_sum"] / group["region_total"]

# ================================================================
# 6. GROUP REGIONS INTO QUANTILE BUCKETS
# ================================================================
region_shares = (
    group[["region_code", col_share]].drop_duplicates()
)

quantiles = region_shares[col_share].quantile([0.25, 0.5, 0.75, 0.9])

def assign_group(x):
    if x <= quantiles.iloc[0]:
        return "0–25%"
    elif x <= quantiles.iloc[1]:
        return "25–50%"
    elif x <= quantiles.iloc[2]:
        return "50–75%"
    elif x <= quantiles.iloc[3]:
        return "75–90%"
    else:
        return "90–100%"

region_shares["group"] = region_shares[col_share].apply(assign_group)
group = group.merge(region_shares[["region_code", "group"]], on="region_code", how="left")

# ============================================
# PRINT: Bottom-50% vs Upper-50% (nach HC-Share)
# Ø pct_share für "Labour And Reskilling"
# ============================================

target_cat = "Labour And Reskilling"

# 1) pro Region einmal den HC-Share ziehen
rs = (
    region_shares[["region_code", col_share]]
    .drop_duplicates()
    .dropna(subset=[col_share])
    .copy()
)

# 2) Median als Cutoff
cutoff = rs[col_share].median()

bottom50_regions = rs.loc[rs[col_share] <= cutoff, "region_code"].unique()
upper50_regions  = rs.loc[rs[col_share] >  cutoff, "region_code"].unique()

def avg_pct_for_regions(region_list, label):
    df = group[
        (group["region_code"].isin(region_list)) &
        (group["Policy Category Title"] == target_cat)
    ][["region_code", "pct_share"]].copy()

    df_full = pd.DataFrame({"region_code": region_list}).merge(
        df,
        on="region_code",
        how="left"
    )

    df_full["pct_share"] = df_full["pct_share"].fillna(0)

    return {
        "label": label,
        "n_regions": len(region_list),
        "n_with_entry": (df_full["pct_share"] > 0).sum(),
        "avg_pct": df_full["pct_share"].mean()
    }

bottom_stats = avg_pct_for_regions(bottom50_regions, "Bottom 50%")
upper_stats  = avg_pct_for_regions(upper50_regions,  "Upper 50%")

# 3) Ausgabe
print("\n=== Allocation Shares für 'Labour And Reskilling' ===")
print(f"Median Cutoff ({col_share}): {cutoff:.6f}\n")

for stats in [bottom_stats, upper_stats]:
    print(f"{stats['label']}:")
    print(f"  Anzahl Regionen: {stats['n_regions']}")
    print(f"  Davon mit >0% in '{target_cat}': {stats['n_with_entry']}")
    print(f"  Ø Anteil der Allokationen: {stats['avg_pct']:.2f}%\n")


# ================================================================
# 7. POLICY CATEGORY ORDER (7 CATEGORIES)
# ================================================================
policy_order_7 = [
    "Innovation And Economic Transformation",
    "Decarbonization",
    "Labour And Reskilling",
    "Social Infrastructure",
    "Local Communities/Tourism/Culture And Natural Heritage",
    "Mobility And Infrastructure",
    "Other"
]

# Mehrzeilige Labels für die Tabellenüberschriften
col_label_map = {
    "Decarbonization": "Decarbon-\nization",
    "Innovation And Economic Transformation": "Innovation And\nEconomic\nTransformation",
    "Labour And Reskilling": "Labour And\nReskilling",
    "Social Infrastructure": "Social\nInfrastructure",
    "Local Communities/Tourism/Culture And Natural Heritage":
        "Local Communi-\nties/Tourism/\nCulture & Nat.\nHeritage",
    "Mobility And Infrastructure": "Mobility And\nInfrastructure",
    "Other": "Other",
    "Avg. # Policies": "Avg. #\nPolicies",
    "Avg Total € (M)": "Avg Total\n€ (M)"
}

# ensure missing categories exist
for cat in policy_order_7:
    if cat not in group["Policy Category Title"].unique():
        group.loc[len(group)] = [None, cat, np.nan, 0, None, "FILLER"]

# ================================================================
# 8. MEAN + MEDIAN PER GROUP & POLICY (in one cell)
# ================================================================
table = (
    group.groupby(["group", "Policy Category Title"])
    .agg(
        mean_pct=("pct_share", "mean"),
        avg_total=("total_amount_sum", "mean")   # NEU
    )
    .reset_index()
)


def format_cell(mean_pct, avg_total):
    if np.isnan(mean_pct) and np.isnan(avg_total):
        return "Mean: 0%\nAvg €: 0 M"
    
    # Total Amount in Millionen umrechnen und runden
    avg_million = avg_total / 1_000_000
    avg_million_rounded = round(avg_million, 1)

    return f"Mean: {mean_pct:.1f}%\nAvg €: {avg_million_rounded} M"


table["cell"] = table.apply(lambda r: format_cell(r["mean_pct"], r["avg_total"]), axis=1)




pivot = table.pivot(index="group", columns="Policy Category Title", values="cell")
pivot = pivot.reindex(index=["0–25%", "25–50%", "50–75%", "75–90%", "90–100%"])
pivot = pivot[policy_order_7]

# NaN-Zellen durch 0 ersetzen
pivot = pivot.fillna("Mean: 0%\nAvg €: 0 M")





# ================================================================
# 9. NUMBER OF POLICY CATEGORIES INVESTED IN
# ================================================================
policy_presence = (
    group.assign(has_amount=group["total_amount_sum"] > 0)
    .groupby(["region_code", "Policy Category Title"])
    .agg(has_amount=("has_amount", "sum"))
)

policy_presence = (
    policy_presence.reset_index()
    .pivot(index="region_code", columns="Policy Category Title", values="has_amount")
    .fillna(0)
)

policy_presence["num_invested"] = (policy_presence > 0).sum(axis=1)

policy_group = (
    policy_presence.merge(region_shares, on="region_code")
    .groupby("group", as_index=False)
    .agg(avg_num_policies=("num_invested", "mean"))
)

# Auf zwei Nachkommastellen runden
policy_group["avg_num_policies"] = policy_group["avg_num_policies"].round(2)

# ============================================================
# NEW: Average Total Amount (Millionen €) pro Gruppe berechnen
# ============================================================
avg_total_group = (
    group.groupby("group", as_index=False)
    .agg(avg_total_million=("total_amount_sum", lambda x: x.mean() / 1_000_000))
)

avg_total_group["avg_total_million"] = avg_total_group["avg_total_million"].round(1)


pivot["Avg. # Policies"] = policy_group.set_index("group")["avg_num_policies"]
pivot["Avg. # Policies"] = pivot["Avg. # Policies"].fillna(0)

# NEW COLUMN: Average Total Amount in Million €
pivot["Avg Total € (M)"] = avg_total_group.set_index("group")["avg_total_million"]
pivot["Avg Total € (M)"] = pivot["Avg Total € (M)"].fillna(0)

# ================================================================
# 10. CREATE HEATMAP
# ================================================================
fig, ax = plt.subplots(figsize=(12, 6))

ax.axis("off")
tbl = ax.table(
    cellText=pivot.values,
    rowLabels=pivot.index,
    colLabels=pivot.columns,
    cellLoc="center",
    loc="center"
)
# -------------------------------------------------------
# SPALTENÜBERSCHRIFTEN UMBRECHEN (25%-HEATMAP)
import textwrap

new_col_labels = []
for label in pivot.columns:
    wrapped = "\n".join(textwrap.wrap(label, width=12))   # 12 = gute Breite
    new_col_labels.append(wrapped)

# Alle Header-Zellen (row == 0) einsammeln und nach Spalte sortieren
header_cells = [(col, cell) for (row, col), cell in tbl.get_celld().items() if row == 0]
header_cells = sorted(header_cells, key=lambda x: x[0])

for j, (col, cell) in enumerate(header_cells):
    if j < len(new_col_labels):
        cell.get_text().set_text(new_col_labels[j])

tbl.auto_set_column_width(col=list(range(len(header_cells))))

# -----------------------------------------
# Zellbreite reduzieren
# -----------------------------------------
for key, cell in tbl.get_celld().items():
    cell.set_width(0.1)   # kleiner = schmaler; ggf. 0.12 oder 0.08 testen
    cell.set_height(0.18) # etwas kompakter in der Höhe

# Schriftgröße anpassen
tbl.auto_set_font_size(False)
tbl.set_fontsize(8)


# ============================================================
# COLORING (25%-Heatmap)
# - Policy-Felder: lila nach avg_total (Millionen)
# - Summary-Spalten: grau nach Wert
# - Textfarbe: weiß bei dunklen Zellen, sonst schwarz
# ============================================================

# 0) Mapping: welche Tabellen-Spalte gehört zu welcher pivot-Spalte?
header_cells = [(col, cell) for (row, col), cell in tbl.get_celld().items() if row == 0]
header_cells = sorted(header_cells, key=lambda x: x[0])
col_pos = {pivot.columns[j]: header_cells[j][0] for j in range(len(pivot.columns))}

# 1) Lila-Skala für Policy-Felder (avg_total)
purple_vals = table["avg_total"].values
# --- Lila-Skala mit Outlier-Clipping ---
purple_vals = table["avg_total"].values

# Min = tatsächliches Minimum
purple_min = np.nanmin(purple_vals) if np.isfinite(purple_vals).any() else 0

# Max = gedeckelt auf 95. Perzentil
purple_cap = clip_values(purple_vals, percentile=95)

def purple_color(val):
    if val is None or np.isnan(val) or val <= 0:
        return "#ffffff"
    # Clip-Wert anwenden
    val_c = min(val, purple_cap)
    norm = (val_c - purple_min) / (purple_cap - purple_min + 1e-9)
    return plt.cm.Purples(norm)


def purple_color(val):
    if val is None or np.isnan(val) or val <= 0 or purple_cap == purple_min:
        return "#ffffff"
    norm = (val - purple_min) / (purple_cap - purple_min + 1e-9)
    return plt.cm.Purples(norm)

avg_matrix = table.pivot(index="group", columns="Policy Category Title", values="avg_total")

# 2) Graue Skala für Summary-Spalten
summary_cols = ["Avg. # Policies", "Avg Total € (M)"]
grey_vals = pivot[summary_cols].values.astype(float)
grey_min = np.nanmin(grey_vals) if np.isfinite(grey_vals).any() else 0
grey_max = np.nanmax(grey_vals) if np.isfinite(grey_vals).any() else 1

def grey_color(val):
    if val is None or np.isnan(val) or grey_max == grey_min:
        return "#ffffff"
    norm = (val - grey_min) / (grey_max - grey_min + 1e-9)
    return plt.cm.Greys(norm)

# 3) Hilfsfunktion: Textfarbe anhand Helligkeit setzen
def set_text_color(cell, facecolor):
    rgba = mcolors.to_rgba(facecolor)
    r, g, b, a = rgba
    luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b
    cell.get_text().set_color("white" if luminance < 0.5 else "black")

# 4) Policy-Zellen einfärben (lila)
policy_cols = policy_order_7
for row_idx, group_label in enumerate(pivot.index):
    for cat in policy_cols:
        if cat not in pivot.columns:
            continue
        table_col = col_pos[cat]
        cell = tbl[(row_idx + 1, table_col)]

        val = np.nan
        if group_label in avg_matrix.index and cat in avg_matrix.columns:
            val = avg_matrix.loc[group_label, cat]

        face = purple_color(val)
        cell.set_facecolor(face)
        set_text_color(cell, face)

# 5) Summary-Spalten einfärben (grau)
for row_idx, group_label in enumerate(pivot.index):
    # Avg. # Policies
    col_name_p = "Avg. # Policies"
    table_col_p = col_pos[col_name_p]
    val_p = float(pivot.loc[group_label, col_name_p])
    cell_p = tbl[(row_idx + 1, table_col_p)]
    face_p = grey_color(val_p)
    cell_p.set_facecolor(face_p)
    set_text_color(cell_p, face_p)

    # Avg Total € (M)
    col_name_t = "Avg Total € (M)"
    table_col_t = col_pos[col_name_t]
    val_t = float(pivot.loc[group_label, col_name_t])
    cell_t = tbl[(row_idx + 1, table_col_t)]
    face_t = grey_color(val_t)
    cell_t.set_facecolor(face_t)
    set_text_color(cell_t, face_t)



plt.tight_layout()
out_path = os.path.join(grouped_dir, "grouped_policy_heatmap.png")
plt.savefig(out_path, dpi=300, bbox_inches="tight")
plt.close()
print("Saved:", out_path)
# ================================================================
# 10b. HEATMAP (25%-GRUPPEN) – Farbe = Mean Share (High Carbon)
# ================================================================
fig_s, ax_s = plt.subplots(figsize=(12, 6))

columns_for_table = policy_order_7 + ["Avg. # Policies", "Avg Total € (M)"]
col_display = [col_label_map.get(c, c) for c in columns_for_table]

cell_text_s = []
for row in pivot.index:
    row_vals = pivot.loc[row, policy_order_7].tolist()
    row_vals += [
        f"{pivot.loc[row, 'Avg. # Policies']:.2f}",
        f"{pivot.loc[row, 'Avg Total € (M)']:.1f}"
    ]
    cell_text_s.append(row_vals)

tbl_s = ax_s.table(
    cellText=cell_text_s,
    rowLabels=pivot.index.tolist(),
    colLabels=col_display,
    cellLoc="center",
    loc="center"
)

ax_s.axis("off")

# Layout
for (r, c), cell in tbl_s.get_celld().items():
    cell.set_edgecolor("black")
    if r == 0:
        cell.set_height(0.3)
        cell.set_fontsize(10)
        cell.set_text_props(weight="bold")
    else:
        cell.set_height(0.2)

for _, cell in tbl_s.get_celld().items():
    cell.set_width(0.14)

tbl_s.auto_set_font_size(False)
tbl_s.set_fontsize(8)

# Spaltenpositionen
header_cells_s = [(col, cell) for (row, col), cell in tbl_s.get_celld().items() if row == 0]
header_cells_s = sorted(header_cells_s, key=lambda x: x[0])
col_pos_s = {columns_for_table[j]: header_cells_s[j][0] for j in range(len(columns_for_table))}

# --- Farbe = MEAN SHARE (%), LILA ---
vals_share = table["mean_pct"].values
share_min = np.nanmin(vals_share) if np.isfinite(vals_share).any() else 0
share_cap = clip_values(vals_share, percentile=95)

def purple_color_share(val):
    if val is None or np.isnan(val) or share_cap == share_min:
        return "#ffffff"
    val_c = min(val, share_cap)
    norm = (val_c - share_min) / (share_cap - share_min + 1e-9)
    return plt.cm.Purples(norm)

mean_share_matrix = table.pivot(
    index="group",
    columns="Policy Category Title",
    values="mean_pct"
)

# Summary-Spalten grau
summary_cols = ["Avg. # Policies", "Avg Total € (M)"]
grey_vals = pivot[summary_cols].values.astype(float)
grey_min = np.nanmin(grey_vals) if np.isfinite(grey_vals).any() else 0
grey_max = np.nanmax(grey_vals) if np.isfinite(grey_vals).any() else 1

def grey_color(val):
    if val is None or np.isnan(val) or grey_max == grey_min:
        return "#ffffff"
    norm = (val - grey_min) / (grey_max - grey_min + 1e-9)
    return plt.cm.Greys(norm)

# Policy-Zellen einfärben
for row_idx, group_label in enumerate(pivot.index):
    for cat in policy_order_7:
        table_col = col_pos_s[cat]
        cell = tbl_s[(row_idx + 1, table_col)]

        val = mean_share_matrix.loc[group_label, cat]
        face = purple_color_share(val)
        cell.set_facecolor(face)
        set_text_color(cell, face)

# Summary-Spalten
for row_idx, group_label in enumerate(pivot.index):
    for col_name in summary_cols:
        table_col = col_pos_s[col_name]
        cell = tbl_s[(row_idx + 1, table_col)]
        v = float(pivot.loc[group_label, col_name])
        face = grey_color(v)
        cell.set_facecolor(face)
        set_text_color(cell, face)

plt.tight_layout()
plt.savefig(os.path.join(grouped_dir, "grouped_policy_heatmap_share.png"),
            dpi=300, bbox_inches="tight")
plt.close()


# ================================================================
# NEW: 10%-Grouped Heatmap (ADDITIONAL OUTPUT)
# ================================================================

# Ordner für neue Heatmap anlegen
grouped10_dir = os.path.join(out_dir, "Grouped_Heatmap_10pct")
os.makedirs(grouped10_dir, exist_ok=True)

# Basis: Region Shares (aus deinem bestehenden "group")
region_shares10 = (
    group[["region_code", col_share]].drop_duplicates()
)

#2) Neue 10%-Quantile berechnen
qs10 = region_shares10[col_share].quantile(
    [0.10, 0.20, 0.30, 0.40, 0.50, 0.60, 0.70, 0.80, 0.90]
)

def assign_group_10(x):
    if x <= qs10.iloc[0]:
        return "0–10%"
    elif x <= qs10.iloc[1]:
        return "10–20%"
    elif x <= qs10.iloc[2]:
        return "20–30%"
    elif x <= qs10.iloc[3]:
        return "30–40%"
    elif x <= qs10.iloc[4]:
        return "40–50%"
    elif x <= qs10.iloc[5]:
        return "50–60%"
    elif x <= qs10.iloc[6]:
        return "60–70%"
    elif x <= qs10.iloc[7]:
        return "70–80%"
    elif x <= qs10.iloc[8]:
        return "80–90%"
    else:
        return "90–100%"

#3) Gruppen für 10%-System anhängen
region_shares10["group10"] = region_shares10[col_share].apply(assign_group_10)
group10 = group.merge(region_shares10[["region_code", "group10"]],
                      on="region_code", how="left")

#4) MEAN + MEDIAN für jede 10%-Gruppe berechnen
table10 = (
    group10.groupby(["group10", "Policy Category Title"])
    .agg(
        mean_pct=("pct_share", "mean"),
        avg_total=("total_amount_sum", "mean")   # NEU
    )
    .reset_index()
)


def format_cell_10(mean_pct, avg_total):
    if np.isnan(mean_pct) and np.isnan(avg_total):
        return "Mean: 0%\nAvg €: 0 M"
    
    avg_million = avg_total / 1_000_000
    avg_million_rounded = round(avg_million, 1)

    return f"Mean: {mean_pct:.1f}%\nAvg €: {avg_million_rounded} M"


table10["cell"] = table10.apply(lambda r: format_cell_10(r["mean_pct"], r["avg_total"]), axis=1)


#5) Pivot für 10%-Version
pivot10 = table10.pivot(index="group10",
                        columns="Policy Category Title",
                        values="cell")

pivot10 = pivot10.reindex([
    "0–10%", "10–20%", "20–30%", "30–40%", "40–50%",
    "50–60%", "60–70%", "70–80%", "80–90%", "90–100%"
])

pivot10 = pivot10[policy_order_7]  # deine 7 Kategorien in neuer Reihenfolge

pivot10 = pivot10.fillna("Mean: 0%\nAvg €: 0 M")


#6) Anzahl investierter Policyfelder für 10%-System
policy_group10 = (
    policy_presence.merge(region_shares10, on="region_code")
    .groupby("group10", as_index=False)
    .agg(avg_num_policies=("num_invested", "mean"))
)

policy_group10["avg_num_policies"] = policy_group10["avg_num_policies"].round(2)

# NEW: Durchschnittlicher Total Amount (Millionen €)
avg_total_group10 = (
    group10.groupby("group10", as_index=False)
    .agg(avg_total_million=("total_amount_sum", lambda x: x.mean() / 1_000_000))
)

avg_total_group10["avg_total_million"] = avg_total_group10["avg_total_million"].round(1)

pivot10["Avg. # Policies"] = policy_group10.set_index("group10")["avg_num_policies"]
pivot10["Avg. # Policies"] = pivot10["Avg. # Policies"].fillna(0)

# NEW COLUMN: Durchschnittlicher Total Amount in Mio. €
pivot10["Avg Total € (M)"] = avg_total_group10.set_index("group10")["avg_total_million"]
pivot10["Avg Total € (M)"] = pivot10["Avg Total € (M)"].fillna(0)


#7) Tabelle zeichnen (neuer Output, schmale Zellen, kleine Schrift)
fig, ax = plt.subplots(figsize=(12, 6))
ax.axis("off")

tbl10 = ax.table(
    cellText=pivot10.values,
    rowLabels=pivot10.index,
    colLabels=pivot10.columns,
    cellLoc="center",
    loc="center"
)
# -------------------------------------------------------
# SPALTENÜBERSCHRIFTEN UMBRECHEN (10%-HEATMAP)
import textwrap

new_col_labels10 = []
for label in pivot10.columns:
    wrapped = "\n".join(textwrap.wrap(label, width=15))
    new_col_labels10.append(wrapped)

header_cells10 = [(col, cell) for (row, col), cell in tbl10.get_celld().items() if row == 0]
header_cells10 = sorted(header_cells10, key=lambda x: x[0])

for j, (col, cell) in enumerate(header_cells10):
    if j < len(new_col_labels10):
        cell.get_text().set_text(new_col_labels10[j])

tbl10.auto_set_column_width(col=list(range(len(header_cells10))))



# Zellenkompaktheit
for key, cell in tbl10.get_celld().items():
    cell.set_width(0.1)
    cell.set_height(0.09)

tbl10.auto_set_font_size(False)
tbl10.set_fontsize(7)

# ============================================================
# COLORING (10%-Heatmap)
# ============================================================

# 0) Mapping Spaltenname → Tabellen-Spaltenindex
header_cells10 = [(col, cell) for (row, col), cell in tbl10.get_celld().items() if row == 0]
header_cells10 = sorted(header_cells10, key=lambda x: x[0])
col_pos10 = {pivot10.columns[j]: header_cells10[j][0] for j in range(len(pivot10.columns))}

# 1) Lila-Skala für Policy-Felder
purple_vals10 = table10["avg_total"].values
# --- Lila-Skala mit Outlier-Clipping (10%-Heatmap) ---
purple_vals10 = table10["avg_total"].values

purple_min10 = np.nanmin(purple_vals10) if np.isfinite(purple_vals10).any() else 0
purple_cap10 = clip_values(purple_vals10, percentile=95)

def purple_color10(val):
    if val is None or np.isnan(val) or val <= 0:
        return "#ffffff"
    val_c = min(val, purple_cap10)
    norm = (val_c - purple_min10) / (purple_cap10 - purple_min10 + 1e-9)
    return plt.cm.Purples(norm)


def purple_color10(val):
    if val is None or np.isnan(val) or val <= 0 or purple_cap10 == purple_min10:
        return "#ffffff"
    norm = (val - purple_min10) / (purple_cap10 - purple_min10 + 1e-9)
    return plt.cm.Purples(norm)

avg_matrix10 = table10.pivot(index="group10", columns="Policy Category Title", values="avg_total")

# 2) Graue Skala für Summary-Spalten
summary_cols10 = ["Avg. # Policies", "Avg Total € (M)"]
grey_vals10 = pivot10[summary_cols10].values.astype(float)
grey_min10 = np.nanmin(grey_vals10) if np.isfinite(grey_vals10).any() else 0
grey_max10 = np.nanmax(grey_vals10) if np.isfinite(grey_vals10).any() else 1

def grey_color10(val):
    if val is None or np.isnan(val) or grey_max10 == grey_min10:
        return "#ffffff"
    norm = (val - grey_min10) / (grey_max10 - grey_min10 + 1e-9)
    return plt.cm.Greys(norm)

def set_text_color10(cell, facecolor):
    rgba = mcolors.to_rgba(facecolor)
    r, g, b, a = rgba
    luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b
    cell.get_text().set_color("white" if luminance < 0.5 else "black")

# 3) Policy-Zellen (lila)
policy_cols10 = policy_order_7
for row_idx, group_label in enumerate(pivot10.index):
    for cat in policy_cols10:
        if cat not in pivot10.columns:
            continue
        table_col = col_pos10[cat]
        cell = tbl10[(row_idx + 1, table_col)]

        val = np.nan
        if group_label in avg_matrix10.index and cat in avg_matrix10.columns:
            val = avg_matrix10.loc[group_label, cat]

        face = purple_color10(val)
        cell.set_facecolor(face)
        set_text_color10(cell, face)

# 4) Summary-Spalten (grau)
for row_idx, group_label in enumerate(pivot10.index):
    # Avg. # Policies
    col_name_p = "Avg. # Policies"
    table_col_p = col_pos10[col_name_p]
    val_p = float(pivot10.loc[group_label, col_name_p])
    cell_p = tbl10[(row_idx + 1, table_col_p)]
    face_p = grey_color10(val_p)
    cell_p.set_facecolor(face_p)
    set_text_color10(cell_p, face_p)

    # Avg Total € (M)
    col_name_t = "Avg Total € (M)"
    table_col_t = col_pos10[col_name_t]
    val_t = float(pivot10.loc[group_label, col_name_t])
    cell_t = tbl10[(row_idx + 1, table_col_t)]
    face_t = grey_color10(val_t)
    cell_t.set_facecolor(face_t)
    set_text_color10(cell_t, face_t)



plt.tight_layout()
out_path = os.path.join(grouped10_dir, "grouped_policy_heatmap_10pct.png")
plt.savefig(out_path, dpi=300, bbox_inches="tight")
plt.close()

print("Saved:", out_path)

# ================================================================
# 12b. HEATMAP (10%-GRUPPEN) – Farbe = Mean Share (High Carbon)
# ================================================================
fig10s, ax10s = plt.subplots(figsize=(12,12))

columns_for_table10 = policy_order_7 + ["Avg. # Policies", "Avg Total € (M)"]
col_display10 = [col_label_map.get(c, c) for c in columns_for_table10]

cell_text10s = []
for row in pivot10.index:
    row_vals = pivot10.loc[row, policy_order_7].tolist()
    row_vals += [
        f"{pivot10.loc[row, 'Avg. # Policies']:.2f}",
        f"{pivot10.loc[row, 'Avg Total € (M)']:.1f}"
    ]
    cell_text10s.append(row_vals)

tbl10s = ax10s.table(
    cellText=cell_text10s,
    rowLabels=pivot10.index.tolist(),
    colLabels=col_display10,
    cellLoc="center",
    loc="center"
)

ax10s.axis("off")

# Layout
for (r, c), cell in tbl10s.get_celld().items():
    cell.set_edgecolor("black")
    if r == 0:
        cell.set_height(0.2)
        cell.set_fontsize(10)
        cell.set_text_props(weight="bold")
    else:
        cell.set_height(0.15)

for _, cell in tbl10s.get_celld().items():
    cell.set_width(0.14)

tbl10s.auto_set_font_size(False)
tbl10s.set_fontsize(9)

# Spaltenpositionen
header_cells10s = [(col, cell) for (row, col), cell in tbl10s.get_celld().items() if row == 0]
header_cells10s = sorted(header_cells10s, key=lambda x: x[0])
col_pos10s = {columns_for_table10[j]: header_cells10s[j][0] for j in range(len(columns_for_table10))}

# --- Farbe = MEAN SHARE (%), LILA ---
vals_share10 = table10["mean_pct"].values
share_min10 = np.nanmin(vals_share10) if np.isfinite(vals_share10).any() else 0
share_cap10 = clip_values(vals_share10, percentile=95)

def purple_color_share10(val):
    if val is None or np.isnan(val) or share_cap10 == share_min10:
        return "#ffffff"
    val_c = min(val, share_cap10)
    norm = (val_c - share_min10) / (share_cap10 - share_min10 + 1e-9)
    return plt.cm.Purples(norm)

mean_share_matrix10 = table10.pivot(
    index="group10",
    columns="Policy Category Title",
    values="mean_pct"
)

# --- GRAU nur für "Avg. # Policies" (eigene Skala) ---
pol_vals10 = pivot10["Avg. # Policies"].astype(float).values
pol_min10 = np.nanmin(pol_vals10) if np.isfinite(pol_vals10).any() else 0
pol_max10 = np.nanmax(pol_vals10) if np.isfinite(pol_vals10).any() else 1

def grey_color_policies10(val):
    if val is None or np.isnan(val) or pol_max10 == pol_min10:
        return "#ffffff"
    norm = (val - pol_min10) / (pol_max10 - pol_min10 + 1e-9)
    return plt.cm.Greys(norm)

# --- GRAU für "Avg Total € (M)" (eigene Skala) ---
eur_vals10 = pivot10["Avg Total € (M)"].astype(float).values
eur_min10 = np.nanmin(eur_vals10) if np.isfinite(eur_vals10).any() else 0
eur_max10 = np.nanmax(eur_vals10) if np.isfinite(eur_vals10).any() else 1

def grey_color_eur10(val):
    if val is None or np.isnan(val) or eur_max10 == eur_min10:
        return "#ffffff"
    norm = (val - eur_min10) / (eur_max10 - eur_min10 + 1e-9)
    return plt.cm.Greys(norm)

def set_text_color10(cell, facecolor):
    rgba = mcolors.to_rgba(facecolor)
    r, g, b, a = rgba
    luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b
    cell.get_text().set_color("white" if luminance < 0.5 else "black")

# Policy-Zellen einfärben
for row_idx, group_label in enumerate(pivot10.index):
    for cat in policy_order_7:
        table_col = col_pos10s[cat]
        cell = tbl10s[(row_idx + 1, table_col)]

        val = mean_share_matrix10.loc[group_label, cat]
        face = purple_color_share10(val)
        cell.set_facecolor(face)
        set_text_color10(cell, face)

# Summary-Spalten: getrennte Grauskalen
for row_idx, group_label in enumerate(pivot10.index):

    # Avg. # Policies
    col_pol = col_pos10s["Avg. # Policies"]
    cell_pol = tbl10s[(row_idx + 1, col_pol)]
    v_pol = float(pivot10.loc[group_label, "Avg. # Policies"])
    face_pol = grey_color_policies10(v_pol)
    cell_pol.set_facecolor(face_pol)
    set_text_color10(cell_pol, face_pol)

    # Avg Total € (M)
    col_eur = col_pos10s["Avg Total € (M)"]
    cell_eur = tbl10s[(row_idx + 1, col_eur)]
    v_eur = float(pivot10.loc[group_label, "Avg Total € (M)"])
    face_eur = grey_color_eur10(v_eur)
    cell_eur.set_facecolor(face_eur)
    set_text_color10(cell_eur, face_eur)



plt.tight_layout()
plt.savefig(os.path.join(grouped_dir, "grouped_policy_heatmap_10pct_share.png"),
            dpi=300, bbox_inches="tight")
plt.close()


# ============================================
# PRINT: Regionen nach 10%-Gruppen
# ============================================

regions_by_group10 = (
    region_shares10[["region_code", col_share, "group10"]]
    .sort_values([ "group10", col_share ])
)

print("\n=== Regionen nach 10%-Gruppen (nach High-Carbon-Share sortiert) ===")
for grp, df_grp in regions_by_group10.groupby("group10"):
    print(f"\nGruppe {grp}:")
    for _, row in df_grp.iterrows():
        share_pct = row[col_share] * 100  # falls col_share in 0–1 kodiert ist
        print(f"  {row['region_code']}: {share_pct:.2f} %")

