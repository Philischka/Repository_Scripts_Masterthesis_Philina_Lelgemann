import os
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

# Pfade
vul_path = r"/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/02_Master_Framework/output/JTF Regions/Adjusted for merge/01_JRF_Region_Ranking_NUTS2_1_0.xlsx"
flows_path = r"/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/04_JTF_Finances_Details/Data_used/2021-2027_JTF_Finances_Details_with_NUTS_20251115.csv"
output_dir = r"/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/07_Visualizations/07_HighCarbon_Employment/Neu Bubbles"

os.makedirs(output_dir, exist_ok=True)
output_file = os.path.join(output_dir, "JTF_LabourMarketExposure_Bubbles_HighCarbonShare.png")


# Farbcodes für Policy Categories
policy_colors = {
    "Decarbonization": "#1D621E",                         # green
    "Innovation and Economic Transformation": "#64A0C8",  # blue
    "Labour and Reskilling": "#522277",                   # purple
    "Technical assistance": "#7F7F7F",                    # grey
    "Mobility and Infrastructure": "#FF7F16",             # orange
    "Local communities/tourism/culture and natural heritage": "#FFDA16",  # yellow
    "Social Infrastructure": "#C00000",
    "Other": "#BFBFBF"                                    # grey light
}

# 1. Vulnerability-Daten einlesen
vul = pd.read_excel(vul_path)
vul['NUTS 2 Code'] = vul['NUTS 2 Code'].astype(str).str.strip()
vul['Corresponding NUTS2 level'] = vul['Corresponding NUTS2 level'].astype(str).str.strip()
vul['Share High Carbon Employment NUTS 2 2019'] = pd.to_numeric(
    vul['Share High Carbon Employment NUTS 2 2019'], errors='coerce'
)

# 2. Investment-Flows einlesen (Komma als Trennzeichen)
flows = pd.read_csv(flows_path, dtype=str)

for col in ['NUTS 2 Code', 'NUTS 1 Code', 'ms', 'dimension_type',
            'Policy Category Title', 'eu_amount', 'cofinancing_rate']:
    if col in flows.columns:
        flows[col] = flows[col].astype(str).str.strip()

# "AT1/AT2" und "HU2/HU3" leeren
if 'NUTS 1 Code' in flows.columns:
    flows.loc[flows['NUTS 1 Code'].isin(['AT1/AT2', 'HU2/HU3']), 'NUTS 1 Code'] = np.nan

# Nur Intervention Field
flows = flows[flows['dimension_type'] == 'Intervention Field'].copy()

# Länder rausfiltern (NL, PT, FR)
flows = flows[~flows['ms'].isin(['NL', 'PT', 'FR'])].copy()

flows = flows.rename(columns={
    'NUTS 2 Code': 'NUTS2_code',
    'NUTS 1 Code': 'NUTS1_code',
    'ms': 'MS'
})

# Technical Assistance raus
flows = flows[flows['Policy Category Title'] != 'Technical Assistance'].copy()

# Nur gewünschte 4 Policy Categories
selected_categories = [
    "Innovation and Economic Transformation",
    "Decarbonization",
    "Labour and Reskilling",
    "Social Infrastructure"
]
flows = flows[flows['Policy Category Title'].isin(selected_categories)].copy()

# Numerisch machen
flows['eu_amount'] = pd.to_numeric(flows['eu_amount'], errors='coerce')
flows['cofinancing_rate'] = pd.to_numeric(flows['cofinancing_rate'], errors='coerce')

flows['total_amount'] = flows['eu_amount'] / flows['cofinancing_rate']
flows = flows.replace([np.inf, -np.inf], np.nan)
flows = flows.dropna(subset=['total_amount'])

# Matching
valid_codes = set(vul['NUTS 2 Code'].tolist())

def pick_region_code(row):
    for col in ['NUTS2_code', 'NUTS1_code', 'MS']:
        code = row.get(col, None)
        if pd.notna(code) and code in valid_codes:
            return code
    return np.nan

flows['Region_code'] = flows.apply(pick_region_code, axis=1)
flows = flows.dropna(subset=['Region_code']).copy()

# Aggregation
region_totals = (
    flows.groupby('Region_code')['total_amount']
    .sum()
    .rename('region_total_amount')
    .reset_index()
)

agg = (
    flows.groupby(['Region_code', 'Policy Category Title'], as_index=False)['total_amount']
    .sum()
)

agg = agg.merge(region_totals, on='Region_code', how='left')
agg['share'] = agg['total_amount'] / agg['region_total_amount']
agg['share_pct'] = agg['share'] * 100

# Merge mit Vulnerability
vul_subset = vul[['NUTS 2 Code', 'Corresponding NUTS2 level',
                  'Share High Carbon Employment NUTS 2 2019']].copy()
vul_subset = vul_subset.rename(columns={
    'NUTS 2 Code': 'Region_code',
    'Corresponding NUTS2 level': 'Region_name',
    'Share High Carbon Employment NUTS 2 2019': 'Share_High_Carbon_2019'
})
vul_subset['Share_High_Carbon_2019'] = pd.to_numeric(
    vul_subset['Share_High_Carbon_2019'], errors='coerce'
)

data = agg.merge(vul_subset, on='Region_code', how='inner')

# Nur NUTS1/2 (NUTS0 raus)
data = data[data['Region_code'].str.len() > 2].copy()


# Silesia-Referenz für Bubble-Skalierung
silesia_row = data[
    (data['Region_name'] == 'Silesia')
]

if not silesia_row.empty:
    ref_amount = float(silesia_row['total_amount'].iloc[0])
else:
    # Fallback: globales Maximum, falls Silesia/Decarbonization nicht gefunden
    ref_amount = float(data['total_amount'].max())
    print("WARNUNG: Silesia+Decarbonization nicht gefunden – verwende globales Maximum als Referenz.")

def scale_bubble_size(amount, min_size=20, max_size=400, ref=ref_amount):
    if pd.isna(amount) or ref <= 0:
        return min_size
    ratio = amount / ref
    ratio = min(ratio, 1.0)  # Silesia = größte Bubble, alles darüber wird gecappt
    return min_size + ratio * (max_size - min_size)

data['bubble_size'] = data['total_amount'].apply(scale_bubble_size)

# Top 3 Regionen nach High Carbon Share
top3_regions = (
    data[['Region_code', 'Share_High_Carbon_2019']]
    .drop_duplicates()
    .sort_values('Share_High_Carbon_2019', ascending=False)
    .head(3)['Region_code']
    .tolist()
)

# Name-Formatting
def format_region_name(region_name: str) -> str:
    if region_name == "Lower Silesia":
        return "Lower\nSilesia"
    elif region_name == "Northern and Southeastern (BG)":
        return "Northern and\nSoutheastern\n(BG)"
    elif region_name == "Moravian-Silesian Region":
        return "Moravian\nSilesian\nRegion"
    elif region_name == "Northwest (CZ)":
        return "Northwest\n(CZ)"
    elif region_name == "Mainland (FI)":
        return "Mainland\n(FI)"
    elif region_name == "South-West Oltenia":
        return "South-West\nOltenia"
    elif region_name == "Province of Hainaut":
        return "Province\nof Hainaut"
    elif region_name == "Central and Western Lithuania":
        return "Central\nand Western\nLithuania"
    else:
        return region_name

data['Region_name_formatted'] = data['Region_name'].apply(format_region_name)

# Bubble-Legende: 4 Stufen relativ zur Silesia-Summe
legend_amounts = np.array([0.25, 0.5, 0.75, 1.0]) * ref_amount
legend_sizes = [scale_bubble_size(a, ref=ref_amount) for a in legend_amounts]
legend_labels = [f"{a/1e6:.1f} Mio €" for a in legend_amounts]

# ------------- # ------------- PLOT-ABSCHNITT ------------- #

# Bestehendes Output (1x4 ohne Regression) bleibt:
# output_file = os.path.join(output_dir, "JTF_LabourMarketExposure_Bubbles_HighCarbonShare.png")

# Zusätzliche Output-Files
output_file_1x4 = output_file
output_file_1x4_reg = os.path.join(
    output_dir,
    "JTF_LabourMarketExposure_Bubbles_HighCarbonShare_withRegression.png"
)
output_file_2x2 = os.path.join(
    output_dir,
    "JTF_LabourMarketExposure_Bubbles_HighCarbonShare_2x2.png"
)
output_file_2x2_reg = os.path.join(
    output_dir,
    "JTF_LabourMarketExposure_Bubbles_HighCarbonShare_2x2_withRegression.png"
)

# ------------- PLOT-FUNKTION ------------- #

def make_bubble_plot(add_regression: bool, outfile: str, layout: str = "1x4"):
    # Layout wählen
    if layout == "1x4":
        fig, axes = plt.subplots(1, 4, figsize=(20, 5), sharex=True, sharey=True)
    elif layout == "2x2":
        fig, axes = plt.subplots(2, 2, figsize=(14, 10), sharex=True, sharey=True)
        axes = axes.flatten()
    else:
        raise ValueError("layout muss '1x4' oder '2x2' sein.")

    policy_order = [
        "Innovation and Economic Transformation",
        "Decarbonization",
        "Labour and Reskilling",
        "Social Infrastructure"
    ]

    for ax, policy in zip(axes, policy_order):
        subset = data[data['Policy Category Title'] == policy].copy()
        cat = policy
        color = policy_colors.get(policy, "#000000")

        # Anzahl der Regionen im Panel berechnen
        n_regions = subset['Region_code'].nunique()

        # n oben rechts in die Achse schreiben
        ax.text(
            0.98, 0.98,
            f"n = {n_regions}",
            transform=ax.transAxes,   # relative Achsenkoordinaten
            fontsize=7,
            ha='right',
            va='top'
        )

        
        # Scatterplot – BLEIBT GENAU GLEICH
        sc = ax.scatter(
            subset['Share_High_Carbon_2019'],
            subset['share_pct'],
            s=subset['bubble_size'],
            alpha=0.6,
            edgecolors='black',
            linewidth=0.5,
            color=color
        )

        ax.set_xlim(0.009, 0.085)
        ax.set_title(policy, fontsize=10)
        ax.grid(True, linestyle='--', linewidth=0.5, alpha=0.5)

        # -------------------------------------------------
        # OPTIONAL: Lineare Regressionslinie pro Panel
        # -------------------------------------------------
        if add_regression:
            x = subset['Share_High_Carbon_2019'].to_numpy()
            y = subset['share_pct'].to_numpy()
            mask = np.isfinite(x) & np.isfinite(y)

            if mask.sum() >= 2:
                m, b = np.polyfit(x[mask], y[mask], 1)
                x_line = np.linspace(x[mask].min(), x[mask].max(), 100)
                y_line = m * x_line + b

                ax.plot(
                    x_line,
                    y_line,
                    linewidth=1.0,
                    color="black"   # neutrale Linie
                )

        # --------------------------------------------
        # 1) Auswahl der zu beschriftenden Regionen
        # --------------------------------------------
        top5_amount_codes = (
            subset.sort_values('total_amount', ascending=False)
            .head(5)['Region_code']
            .tolist()
        )
        top2_share_codes = (
            subset.sort_values('share_pct', ascending=False)
            .head(2)['Region_code']
            .tolist()
        )

        # Union: Top 5 amount + Top 2 share + globale Top-3 High-Carbon-Regions
        label_codes = set(top5_amount_codes + top2_share_codes + top3_regions)

        # -----------------------------------------------------
        # 2) Spezialfälle + Standard-Beschriftung
        #    (1:1 aus deinem bestehenden Code übernommen)
        # -----------------------------------------------------
        for _, row in subset.iterrows():
            region_code = row['Region_code']
            if region_code not in label_codes:
                continue  # nur ausgewählte Regionen beschriften

            region_name = row['Region_name']
            display_name = row['Region_name_formatted']
            x_val = row['Share_High_Carbon_2019']
            y_val = row['share_pct']

            if (cat == "Labour and Reskilling") and (region_name == "Province of Hainaut"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(12, 9),
                    textcoords="offset points",
                    fontsize=7,
                    ha="left",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=3
                    )
                )
            elif (cat == "Labour and Reskilling") and (region_name == "Silesia"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(-12, 9),
                    textcoords="offset points",
                    fontsize=7,
                    ha="right",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=6
                    )
                )
            elif (cat == "Decarbonization") and (region_name == "Northern and Southeastern (BG)"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(12, 9),
                    textcoords="offset points",
                    fontsize=7,
                    ha="left",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=3
                    )
                )
            elif (cat == "Decarbonization") and (region_name == "Moravian-Silesian Region"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(-20, -12),
                    textcoords="offset points",
                    fontsize=7,
                    ha="right",
                    va="top",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=5,
                    )
                )
            elif (cat == "Labour and Reskilling") and (region_name == "Moravian-Silesian Region"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(0, 39),
                    textcoords="offset points",
                    fontsize=7,
                    ha="center",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=3
                    )
                )
            elif (cat == "Innovation and Economic Transformation") and (region_name == "Moravian-Silesian Region"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(0, 20),
                    textcoords="offset points",
                    fontsize=7,
                    ha="center",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=8
                    )
                )
            elif (cat == "Labour and Reskilling") and (region_name == "South-West Oltenia"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(12, 14),
                    textcoords="offset points",
                    fontsize=7,
                    ha="left",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=3
                    )
                )
            elif (cat == "Labour and Reskilling") and (region_name == "Northwest (CZ)"):
                text_dx = 0.004
                text_dy = 0
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(x_val + text_dx, y_val + text_dy),
                    textcoords="data",
                    fontsize=7,
                    ha="left",
                    va="center",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=6,
                    )
                )
            elif (cat == "Labour and Reskilling") and (region_name in ["Apulia"]):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(0, 20),
                    textcoords="offset points",
                    fontsize=7,
                    ha="center",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=8
                    )
                )

            elif (cat == "Labour and Reskilling") and (region_name in ["Sardinia"]):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(0, 20),
                    textcoords="offset points",
                    fontsize=7,
                    ha="center",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=8
                    )
                )
            elif (cat == "Social Infrastructure") and (region_name in ["Lower Silesia", "Brandenburg"]):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(0, 20),
                    textcoords="offset points",
                    fontsize=7,
                    ha="center",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=8
                    )
                )
            elif (cat == "Social Infrastructure") and (region_name == "Moravian-Silesian Region"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(0, 20),
                    textcoords="offset points",
                    fontsize=7,
                    ha="center",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=8
                    )
                )
            elif (cat == "Innovation and Economic Transformation") and (region_name == "Mainland (FI)"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(-12, 9),
                    textcoords="offset points",
                    fontsize=7,
                    ha="right",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=6
                    )
                )
            elif (cat == "Innovation and Economic Transformation") and (region_name == "Croatia"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(12, 9),
                    textcoords="offset points",
                    fontsize=7,
                    ha="left",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=3
                    )
                )
            elif (cat == "Innovation and Economic Transformation") and (region_name == "Brandenburg"):
                text_dx = 0.01
                text_dy = 0.04
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(x_val + text_dx, y_val + text_dy),
                    textcoords="data",
                    fontsize=7,
                    ha="left",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=5,
                    )
                )
            elif (cat == "Innovation and Economic Transformation") and (region_name == "South-West Oltenia"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(15, -12),
                    textcoords="offset points",
                    fontsize=7,
                    ha="left",
                    va="top",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=5,
                    )
                )
            elif (cat == "Innovation and Economic Transformation") and (region_name == "Northwest (CZ)"):
                ax.annotate(
                    display_name,
                    xy=(x_val, y_val),
                    xytext=(12, 9),
                    textcoords="offset points",
                    fontsize=7,
                    ha="left",
                    va="bottom",
                    arrowprops=dict(
                        arrowstyle="-|>",
                        lw=0.8,
                        color="black",
                        shrinkA=0,
                        shrinkB=3
                    )
                )
            else:
                ax.text(
                    x_val,
                    y_val + 0.00,
                    display_name,
                    fontsize=7,
                    ha="center",
                    va="center"
                )

    # gemeinsame Achsentitel
    axes[0].set_ylabel("Share of total amount", fontsize=11)
    for ax in axes:
        ax.set_xlabel("Share High Carbon Employment", fontsize=10)

    # etwas anderer Abstand für 1x4 vs 2x2, aber gleiche Logik
    if layout == "1x4":
        plt.subplots_adjust(bottom=0.25, wspace=0.12)
    else:  # 2x2
        plt.subplots_adjust(bottom=0.20, wspace=0.12, hspace=0.20)

       # ------------- BUBBLE-LEGENDE (Silesia-Referenz + kleinste Bubble) ------------- #

    # Kleinster positiver total_amount im Datensatz
    valid_totals = data['total_amount'].to_numpy()
    valid_totals = valid_totals[np.isfinite(valid_totals) & (valid_totals > 0)]
    if valid_totals.size > 0:
        min_total = valid_totals.min()
    else:
        # Fallback, falls irgendwas schief geht: wie bisher ca. 0.25 * ref_amount
        min_total = 0.25 * ref_amount

    # Eine mittlere Bubble (statt zwei mittleren) – z.B. 0.5 * Referenz
    mid_amount = 0.5 * ref_amount

    # Drei Legendeneinträge: kleinster Wert, Mitte, Maximum (Referenz/Silesia)
    legend_amounts = [min_total, mid_amount, ref_amount]
    legend_sizes = [scale_bubble_size(a, ref=ref_amount) for a in legend_amounts]
    legend_labels = [f"{a/1e6:.1f} Mio €" for a in legend_amounts]

    legend_handles = [
        plt.scatter([], [], s=s, edgecolors='black', linewidth=0.5, alpha=0.6, color="#888888")
        for s in legend_sizes
    ]

    leg = fig.legend(
        legend_handles,
        legend_labels,
        title="Total amount per region & policy (million €)",
        loc='lower center',
        ncol=3,          # jetzt 3 Bubbles in der Legende
        frameon=True
    )

    frame = leg.get_frame()
    frame.set_edgecolor('black')
    frame.set_linewidth(1.0)
    try:
        frame.set_boxstyle("square", pad=0.3)
    except Exception:
        pass


    plt.savefig(outfile, dpi=300, bbox_inches='tight')
    plt.close(fig)


# ----------------- AUFRUFE ----------------- #

# 1) Original-Layout 1x4 ohne Regression (wie bisher)
make_bubble_plot(add_regression=False, outfile=output_file_1x4, layout="1x4")

# 2) Original-Layout 1x4 mit Regression
make_bubble_plot(add_regression=True, outfile=output_file_1x4_reg, layout="1x4")

# 3) Neues Layout 2x2 ohne Regression
make_bubble_plot(add_regression=False, outfile=output_file_2x2, layout="2x2")

# 4) Neues Layout 2x2 mit Regression
make_bubble_plot(add_regression=True, outfile=output_file_2x2_reg, layout="2x2")

# ------------------------------------------------------------
# Durchschnittlicher Policy-Mix für das Scatterplot-Sample
# (alle Policy Categories, NUTS2-only, gleiche Regionen wie in den Plots)
# ------------------------------------------------------------

# 1) Sample-Regionen bestimmen: alle Regionen aus den Plots, aber NUR NUTS2 (Code-Länge = 4)
sample_regions = sorted({
    r for r in data['Region_code'].dropna().unique()
    if len(str(r)) == 4
})

print(f"Anzahl NUTS2-Regionen im Sample für Policy-Mix: {len(sample_regions)}")

# 2) Flows noch einmal laden – diesmal mit ALLEN Policy Categories (inkl. Technical Assistance etc.)
flows_all = pd.read_csv(flows_path, dtype=str)

# Grundbereinigung wie oben
for col in ['NUTS 2 Code', 'NUTS 1 Code', 'ms', 'dimension_type',
            'Policy Category Title', 'eu_amount', 'cofinancing_rate']:
    if col in flows_all.columns:
        flows_all[col] = flows_all[col].astype(str).str.strip()

# "AT1/AT2" und "HU2/HU3" leeren
if 'NUTS 1 Code' in flows_all.columns:
    flows_all.loc[flows_all['NUTS 1 Code'].isin(['AT1/AT2', 'HU2/HU3']), 'NUTS 1 Code'] = np.nan

# Nur Intervention Field wie in der Plot-Analyse
flows_all = flows_all[flows_all['dimension_type'] == 'Intervention Field'].copy()

# Länder NL, PT, FR wie oben ausschließen
flows_all = flows_all[~flows_all['ms'].isin(['NL', 'PT', 'FR'])].copy()

# Spalten umbenennen wie oben
flows_all = flows_all.rename(columns={
    'NUTS 2 Code': 'NUTS2_code',
    'NUTS 1 Code': 'NUTS1_code',
    'ms': 'MS'
})

# Numerisch machen
flows_all['eu_amount'] = pd.to_numeric(flows_all['eu_amount'], errors='coerce')
flows_all['cofinancing_rate'] = pd.to_numeric(flows_all['cofinancing_rate'], errors='coerce')

# total_amount = EU-Betrag / Cofinancing Rate
flows_all['total_amount'] = flows_all['eu_amount'] / flows_all['cofinancing_rate']
flows_all = flows_all.replace([np.inf, -np.inf], np.nan)
flows_all = flows_all.dropna(subset=['total_amount'])

# Matching mit derselben Funktion wie oben
flows_all['Region_code'] = flows_all.apply(pick_region_code, axis=1)
flows_all = flows_all.dropna(subset=['Region_code']).copy()

# Nur NUTS2-Regionen aus dem Scatterplot-Sample behalten
flows_all = flows_all[flows_all['Region_code'].isin(sample_regions)].copy()

# 3) Regionstotale über ALLE Policy Categories (inkl. Technical Assistance, Other, Mobility etc.)
region_totals_all = (
    flows_all.groupby('Region_code')['total_amount']
    .sum()
    .rename('region_total_amount')
    .reset_index()
)

# 4) Summe pro Region & Policy Category
agg_all = (
    flows_all.groupby(['Region_code', 'Policy Category Title'], as_index=False)['total_amount']
    .sum()
)

# Regionstotale mergen und Shares berechnen
agg_all = agg_all.merge(region_totals_all, on='Region_code', how='left')
agg_all['share'] = agg_all['total_amount'] / agg_all['region_total_amount']

# 5) Vollständige Matrix Region x Policy Category erzeugen
all_categories = sorted(agg_all['Policy Category Title'].unique())
idx = pd.MultiIndex.from_product(
    [sample_regions, all_categories],
    names=['Region_code', 'Policy Category Title']
)
full_matrix = pd.DataFrame(index=idx).reset_index()

# Shares in die vollständige Matrix mergen, fehlende = 0 (Region investiert 0 % in diese Kategorie)
shares_full = full_matrix.merge(
    agg_all[['Region_code', 'Policy Category Title', 'share']],
    on=['Region_code', 'Policy Category Title'],
    how='left'
)
shares_full['share'] = shares_full['share'].fillna(0.0)

# 6) Durchschnittlicher Anteil pro Policy Category (optional: Median und Std für Bericht)
category_stats = (
    shares_full
    .groupby('Policy Category Title')['share']
    .agg(['mean', 'median', 'std'])
    .sort_values('mean', ascending=False)
)

category_stats['mean_percent'] = category_stats['mean'] * 100
category_stats['median_percent'] = category_stats['median'] * 100

# Ausgabe auf eine Nachkommastelle gerundet – gut zitierfähig für die Thesis
print("\nDurchschnittlicher Policy-Mix (alle Policy Categories, NUTS2, Sample wie in den Plots):")
print(category_stats[['mean_percent', 'median_percent']].round(1))

# Optional: als CSV speichern
mix_outfile = os.path.join(
    output_dir,
    "JTF_Average_Policy_Mix_NUTS2_ScatterSample.csv"
)
category_stats.to_csv(mix_outfile)
print(f"\nPolicy-Mix-Tabelle gespeichert unter: {mix_outfile}")



print(f"Fertig! 1x4 ohne Regression: {output_file_1x4}")
print(f"Fertig! 1x4 mit Regression: {output_file_1x4_reg}")
print(f"Fertig! 2x2 ohne Regression: {output_file_2x2}")
print(f"Fertig! 2x2 mit Regression: {output_file_2x2_reg}")
