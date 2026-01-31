import pandas as pd
from pathlib import Path
import numpy as np
from sklearn.decomposition import PCA
from math import log
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
import textwrap



# --- Pfade ---
master_path = Path(
    "/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/02_Master_Framework/output/Master_Framework.xlsx"
)

output_dir = Path(
    "/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/02_Master_Framework/output/JTF Regions"
)
output_dir.mkdir(parents=True, exist_ok=True)

output_file = output_dir / "01_JTF_Regions_Ranking.xlsx"

pdf_dir = Path(
    "/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/02_Master_Framework/output/JTF Regions/PDF"
)
pdf_dir.mkdir(parents=True, exist_ok=True)


# --- 1. Masterdatei einlesen (Sheet 'Index Data') ---
df = pd.read_excel(master_path, sheet_name="Index Data")
# PT herausfiltern (Portugal entfernen)
df = df[df["Country Code"].astype(str).str.strip() != "PT"]

# --- 2. Relevante Spalten definieren ---
cols_to_keep = [
    # Basisinfos
    "Country Code",
    "Country Name",
    "Corresponding NUTS2 level",
    "NUTS 2 Code",
    "Corresponding NUTS1 level",
    "NUTS 1 Code",
    # Vulnerabilitätsindikatoren (inkl. der neuen)
    "Emission Intensity / GDP for selected sectors",
    "National Exports 2019 € Share High Carbon products",
    "National Energy Mix 2019 Share High Carbon",
    "National Share High Carbon Employment 2019",
    "Share High Carbon Employment NUTS 2 2019",
    "Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019",
    "Share low educational attainment, level 0-2, 2019, NUTS 2",
    "Share of the Population aged 50 to 64, 2019, NUTS 2",
    "Cost of Capital Average Rank 2019",
    "Share Investment Capacity / GVA, 2019, NUTS 2",
    "Subnational HDI 2019",
    "Regional Development Gap 2019",
    # Flag
    "JTF Region",
]

# --- 3. Fehlende Spalten prüfen ---
missing = [c for c in cols_to_keep if c not in df.columns]
if missing:
    raise ValueError(f"Folgende Spalten fehlen in 'Index Data': {missing}")

# --- 4. Nur JTF-Regions (JTF Region == 1) behalten ---
jtf_df = df[df["JTF Region"] == 1].copy()

# --- 5. Nur gewünschte Spalten behalten ---
jtf_df = jtf_df[cols_to_keep]

# --- 6. NUTS 2 Code säubern und Doppelte nach NUTS2 entfernen ---
jtf_df["NUTS 2 Code"] = jtf_df["NUTS 2 Code"].astype(str).str.strip()
jtf_df = jtf_df.drop_duplicates(subset=["NUTS 2 Code"], keep="first")

# ---------- MIN–MAX NORMALISIERUNG / RANKING ----------

# Hilfsfunktion für Min–Max (inkl. Richtung)
def minmax_series(s, invert=False):
    # in numerisch umwandeln (nicht numerische -> NaN)
    s_num = pd.to_numeric(s, errors="coerce")
    min_val = s_num.min()
    max_val = s_num.max()

    # Falls alle Werte gleich oder nur NaN -> alles 0
    if pd.isna(min_val) or pd.isna(max_val) or max_val == min_val:
        result = pd.Series(0.0, index=s.index)
    else:
        scaled = (s_num - min_val) / (max_val - min_val)
        if invert:
            scaled = 1 - scaled
        result = scaled

    # Original-NaNs bleiben NaN
    result[s_num.isna()] = pd.NA
    return result

# 1. Gruppe: höherer Wert = vulnerabler (0 -> niedrigster, 1 -> höchster) und gegenteil bei adaptive capacity
group1_cols = [
    "Emission Intensity / GDP for selected sectors",
    "National Exports 2019 € Share High Carbon products",
    "National Energy Mix 2019 Share High Carbon",
    "Share High Carbon Employment NUTS 2 2019",
    "Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019",
    "Share of the Population aged 50 to 64, 2019, NUTS 2",
    "Share Investment Capacity / GVA, 2019, NUTS 2",
]

# 2. Gruppe: höherer Wert = weniger vulnerabel (umgedreht; 1 = niedrigster Wert), und gegenteil bei adaptive capacity
group2_cols = [
    "Cost of Capital Average Rank 2019",
    "Subnational HDI 2019",
    "Regional Development Gap 2019",
]

# Ranking-Spalten hinzufügen
for col in group1_cols:
    ranking_col = f"Ranking {col}"
    jtf_df[ranking_col] = minmax_series(jtf_df[col], invert=False)

for col in group2_cols:
    ranking_col = f"Ranking {col}"
    jtf_df[ranking_col] = minmax_series(jtf_df[col], invert=True)

# ---- Originalspalte duplizieren und umbenennen ----
original_col = "Ranking Share High Carbon Employment NUTS 2 2019"
new_col = "Index High Carbon Employment"

# Prüfen, ob die Spalte existiert
if original_col not in jtf_df.columns:
    raise ValueError(f"Die Spalte '{original_col}' existiert nicht im DataFrame.")

# Neue Spalte ans Ende setzen (Kopie der Originalwerte)
jtf_df[new_col] = jtf_df[original_col].copy()

 
# ---------- DIMENSIONS-INDIZES AUS DEN RANKING-SPALTEN BILDEN ----------

def min_max_normalize(series):
    return (series - series.min()) / (series.max() - series.min())

# 1a) Index Economic Exposure
economic_cols = [
    "Ranking Emission Intensity / GDP for selected sectors",
    "Ranking National Exports 2019 € Share High Carbon products",
    "Ranking National Energy Mix 2019 Share High Carbon",
]

# Prüfe Spalten
missing_econ = [c for c in economic_cols if c not in jtf_df.columns]
if missing_econ:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index Economic Exposure' fehlen: {missing_econ}")

# Berechnung
jtf_df["Index Economic Exposure"] = jtf_df[economic_cols].sum(axis=1)
jtf_df["Index Economic Exposure"] = min_max_normalize(jtf_df["Index Economic Exposure"])



# 1b) Index Economic Exposure ohne Exporte
economic2_cols = [
    "Ranking Emission Intensity / GDP for selected sectors",
    "Ranking National Energy Mix 2019 Share High Carbon",
]

# Prüfe Spalten
missing_econ2 = [c for c in economic2_cols if c not in jtf_df.columns]
if missing_econ2:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index Economic Exposure' fehlen: {missing_econ2}")

# Berechnung
jtf_df["Index Economic Exposure 2 no exports"] = jtf_df[economic2_cols].sum(axis=1)
jtf_df["Index Economic Exposure 2 no exports"] = min_max_normalize(
    jtf_df["Index Economic Exposure 2 no exports"]
)



# 2) Index Adaptive Capacity (Finanzielle Kapazität)
adaptive_fin_cols = [
    "Ranking Cost of Capital Average Rank 2019",
    "Ranking Share Investment Capacity / GVA, 2019, NUTS 2",
]

missing_adapt_fin = [c for c in adaptive_fin_cols if c not in jtf_df.columns]
if missing_adapt_fin:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index Adaptive Capacity' fehlen: {missing_adapt_fin}")

# Berechnung
jtf_df["Index Adaptive Capacity"] = jtf_df[adaptive_fin_cols].sum(axis=1)
jtf_df["Index Adaptive Capacity"] = min_max_normalize(jtf_df["Index Adaptive Capacity"])


# 3a) Index Socioeconomic Sensitivity
adaptive_soc_cols = [
    "Ranking Subnational HDI 2019",
    "Ranking Regional Development Gap 2019",
    "Ranking Share of the Population aged 50 to 64, 2019, NUTS 2",
]

missing_adapt_soc = [c for c in adaptive_soc_cols if c not in jtf_df.columns]
if missing_adapt_soc:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index Socioeconomic Sensitivity' fehlen: {missing_adapt_soc}")

# Berechnung
jtf_df["Index Socioeconomic Sensitivity"] = jtf_df[adaptive_soc_cols].sum(axis=1)
jtf_df["Index Socioeconomic Sensitivity"] = min_max_normalize(
    jtf_df["Index Socioeconomic Sensitivity"]
)


# 3b) Index Subnational HDI
adaptive_soc_cols2 = [
    "Ranking Subnational HDI 2019",
]

missing_adapt_soc2 = [c for c in adaptive_soc_cols2 if c not in jtf_df.columns]
if missing_adapt_soc2:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index Subnational HDI' fehlen: {missing_adapt_soc2}")

# Berechnung
jtf_df["Index Subnational HDI"] = jtf_df[adaptive_soc_cols2].sum(axis=1)
jtf_df["Index Subnational HDI"] = min_max_normalize(jtf_df["Index Subnational HDI"])


# 3c) Index Development Gap
adaptive_soc_cols3 = [
    "Ranking Regional Development Gap 2019",
]

missing_adapt_soc3 = [c for c in adaptive_soc_cols3 if c not in jtf_df.columns]
if missing_adapt_soc3:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index Development Gap' fehlen: {missing_adapt_soc3}")

# Berechnung
jtf_df["Index Development Gap"] = jtf_df[adaptive_soc_cols3].sum(axis=1)
jtf_df["Index Development Gap"] = min_max_normalize(jtf_df["Index Development Gap"])


# 3d) Index Subnational HDI, Age, Unemployment
adaptive_soc_cols4 = [
    "Ranking Subnational HDI 2019",
    "Ranking Share of the Population aged 50 to 64, 2019, NUTS 2",
    "Ranking Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019",
]

missing_adapt_soc4 = [c for c in adaptive_soc_cols4 if c not in jtf_df.columns]
if missing_adapt_soc4:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index HDI, Age, Unemployment' fehlen: {missing_adapt_soc4}")

# Berechnung
jtf_df["Index HDI, Age, Unemployment"] = jtf_df[adaptive_soc_cols4].sum(axis=1)
jtf_df["Index HDI, Age, Unemployment"] = min_max_normalize(
    jtf_df["Index HDI, Age, Unemployment"]
)


# 3e) Index Development Gap, Age, Unemployment
adaptive_soc_cols5 = [
    "Ranking Regional Development Gap 2019",
    "Ranking Share of the Population aged 50 to 64, 2019, NUTS 2",
    "Ranking Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019",
]

missing_adapt_soc5 = [c for c in adaptive_soc_cols5 if c not in jtf_df.columns]
if missing_adapt_soc5:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index Development Gap, Age, Unemployment' fehlen: {missing_adapt_soc5}")

# Berechnung
jtf_df["Index Development Gap, Age, Unemployment"] = jtf_df[adaptive_soc_cols5].sum(axis=1)
jtf_df["Index Development Gap, Age, Unemployment"] = min_max_normalize(
    jtf_df["Index Development Gap, Age, Unemployment"]
)

# 3f) Index HDI, Gap
adaptive_soc_cols6 = [
    "Ranking Regional Development Gap 2019",
    "Ranking Subnational HDI 2019",
]

missing_adapt_soc6 = [c for c in adaptive_soc_cols5 if c not in jtf_df.columns]
if missing_adapt_soc5:
    raise ValueError(f"Folgende Ranking-Spalten für 'Index HDI, Gap' fehlen: {missing_adapt_soc5}")

# Berechnung
jtf_df["Index HDI, Gap"] = jtf_df[adaptive_soc_cols5].sum(axis=1)
jtf_df["Index HDI, Gap"] = min_max_normalize(
    jtf_df["Index HDI, Gap"]
)

# -------------------------------------------------------------
# NATIONAL WEIGHTINGS (0.5) UND NEUE INDEX-VARIANTEN ERSTELLEN
# -------------------------------------------------------------

# Pfad für neue Datei
weights_output_file = output_dir / "02_JTF_Regions_Ranking_weights_national_indicators.xlsx"

# -----------------------------
# 1) Neue Index-Berechnungen
# -----------------------------

# Index Economic Exposure mit national weightings 0.5
jtf_df["Index Economic Exposure national weightings 0.5"] = (
    jtf_df["Ranking Emission Intensity / GDP for selected sectors"]
    + 0.5 * jtf_df["Ranking National Energy Mix 2019 Share High Carbon"]
)

# Index Adaptive Capacity mit national weightings 0.5
jtf_df["Index Adaptive Capacity national weightings 0.5"] = (
    0.5 * jtf_df["Ranking Cost of Capital Average Rank 2019"]
    + jtf_df["Ranking Share Investment Capacity / GVA, 2019, NUTS 2"]
)

# Hinweis: "Index Socioeconomic Sensitivity" existiert bereits aus vorherigem Schritt

# ---------------------------------------------------------
# 2) Reduzierte Tabelle mit NUR den geforderten Spalten
# ---------------------------------------------------------

reduced_cols = [
    "Country Code",
    "Country Name",
    "Corresponding NUTS2 level",
    "NUTS 2 Code",
    "Corresponding NUTS1 level",
    "NUTS 1 Code",
    "Index Economic Exposure national weightings 0.5",
    "Index High Carbon Employment",
    "Index Adaptive Capacity national weightings 0.5",
    "Index Socioeconomic Sensitivity",
]

# prüfen, ob alle benötigten Spalten existieren
missing_reduced = [c for c in reduced_cols if c not in jtf_df.columns]
if missing_reduced:
    raise ValueError(f"Folgende Spalten fehlen für die reduzierte Tabelle: {missing_reduced}")

weights_df = jtf_df[reduced_cols].copy()

def dfs_to_pdf(dfs, pdf_path, decimals=4, wrap_width=18, rows_per_page=35):
    """
    - Rundet numerische Werte nur für PDF.
    - Bricht lange Zelltexte um (Word-Wrap).
    - Skaliert Zeilenhöhe, damit umgebrochener Text sichtbar bleibt.

    wrap_width: grobe Zeichenanzahl pro Zeile (je kleiner, desto mehr Umbrüche)
    rows_per_page: Zeilen pro PDF-Seite (reduzieren bei sehr vielen Spalten)
    """
    with PdfPages(pdf_path) as pdf:
        for section_title, df in dfs:
            if df is None or df.empty:
                fig = plt.figure(figsize=(11.69, 8.27))  # A4 quer
                plt.axis("off")
                pdf.savefig(fig, bbox_inches="tight")
                plt.close(fig)
                continue

            # --- nur für PDF: runden ---
            df_pdf = df.copy()
            num_cols = df_pdf.select_dtypes(include=["number"]).columns
            df_pdf[num_cols] = df_pdf[num_cols].round(decimals)

            # --- alles in Strings umwandeln für kontrollierten Wrap ---
            df_str = df_pdf.copy()

            def wrap_cell(x):
                if pd.isna(x):
                    return ""
                s = str(x)
                # Sehr lange Wörter/IDs (z.B. NUTS Codes) lieber nicht mitten im Wort trennen:
                # falls du das doch willst, setze break_long_words=True
                return "\n".join(
                    textwrap.wrap(
                        s,
                        width=wrap_width,
                        break_long_words=False,
                        break_on_hyphens=True,
                    )
                )

            # Wrap auf alle Zellen (inkl. Spaltennamen später separat)
            df_str = df_str.applymap(wrap_cell)

            n_rows = len(df_str)

            for start in range(0, n_rows, rows_per_page):
                chunk = df_str.iloc[start:start + rows_per_page]

                fig = plt.figure(figsize=(11.69, 8.27))  # A4 quer
                plt.axis("off")

                # Spaltennamen ebenfalls wrappen
                wrapped_cols = [
                    "\n".join(
                        textwrap.wrap(
                            str(c),
                            width=wrap_width,
                            break_long_words=False,
                            break_on_hyphens=True,
                        )
                    )
                    for c in chunk.columns
                ]

                table = plt.table(
                    cellText=chunk.values,
                    colLabels=wrapped_cols,
                    cellLoc="left",
                    loc="center",
                )

                table.auto_set_font_size(False)
                table.set_fontsize(7)

                # --- Dynamische Zeilenhöhe pro Tabellenzeile ---
                # Matplotlib Table nutzt Row-Index:
                # row=0 ist Header, data rows beginnen bei 1
                # Wir erhöhen die Höhe abhängig von max. Anzahl Zeilenumbrüche in der jeweiligen Data-Row.
                base_height = table[(1, 0)].get_height() if (1, 0) in table._cells else 0.03

                # Headerhöhe: oft mehrzeilig wegen wrapped_cols
                header_max_lines = max((str(c).count("\n") + 1 for c in wrapped_cols), default=1)
                for col_i in range(len(wrapped_cols)):
                    if (0, col_i) in table._cells:
                        table[(0, col_i)].set_height(base_height * max(1.2, header_max_lines * 1.1))

                # Datenzeilen
                for r in range(len(chunk)):
                    max_lines = 1
                    for c in range(len(chunk.columns)):
                        val = chunk.iat[r, c]
                        lines = str(val).count("\n") + 1
                        if lines > max_lines:
                            max_lines = lines

                    # Set height for all cells in this row
                    for c in range(len(chunk.columns)):
                        cell_key = (r + 1, c)
                        if cell_key in table._cells:
                            table[cell_key].set_height(base_height * max(1.0, max_lines * 1.05))

                # Optional: leichte Skalierung in y-Richtung
                table.scale(1.0, 1.0)

                pdf.savefig(fig, bbox_inches="tight")
                plt.close(fig)



# ---------------------------------------------------------
# 4) Neue Excel-Datei schreiben
# ---------------------------------------------------------

weights_df.to_excel(weights_output_file, index=False, sheet_name="JTF Regions Weighted 0.5")

print(f"Datei mit reduzierten Spalten und Weightings gespeichert unter:\n{weights_output_file}")

weights_pdf_file = pdf_dir / "02_JTF_Regions_Ranking_weights_national_indicators.pdf"
dfs_to_pdf([("JTF Regions Weighted 0.5", weights_df)], weights_pdf_file)
print(f"PDF gespeichert unter:\n{weights_pdf_file}")

# -------------------------------------------------------------
# PCA-WEIGHTINGS FÜR DIE INDIZES UND NEUE INDEXSPALTEN
# -------------------------------------------------------------

# Ausgehend von jtf_df, das bereits alle Ranking-Spalten und
# "Index Socioeconomic Sensitivity" enthält.

# Pfad für neue PCA-Datei
pca_output_file = output_dir / "03_JTF_Regions_Ranking_PCA.xlsx"

# ------------ Hilfsfunktion: PCA-Weights berechnen ------------

def compute_pca_weights(df, cols, index_name):
    """
    df: DataFrame mit allen Daten (jtf_df)
    cols: Liste der Spaltennamen (Ranking-Spalten) für diesen Index
    index_name: Name des Index (z.B. 'Index Economic Exposure PCA')

    Rückgabe:
    - weights: dict {col -> weight}
    - loadings: dict {col -> loading der 1. Hauptkomponente}
    """
    # Werte extrahieren und numerisch machen
    X = df[cols].apply(pd.to_numeric, errors="coerce")

    # Zeilen mit fehlenden Werten für PCA verwerfen
    X_valid = X.dropna(axis=0, how="any")

    if X_valid.shape[0] < 2:
        # Zu wenige Daten für PCA → gleiche Gewichte
        n = len(cols)
        equal_w = 1.0 / n if n > 0 else 0.0
        weights = {col: equal_w for col in cols}
        loadings = {col: np.nan for col in cols}
        return weights, loadings

    # PCA auf 1 Komponente
    pca = PCA(n_components=1)
    pca.fit(X_valid.values)

    # Loadings der ersten Komponente
    loadings_vec = pca.components_[0]  # Länge = len(cols)

    # Aus Loadings positive Gewichte ableiten (Beträge, normalisiert auf Summe = 1)
    abs_loadings = np.abs(loadings_vec)
    if abs_loadings.sum() == 0:
        n = len(cols)
        equal_w = 1.0 / n if n > 0 else 0.0
        weights_vec = np.array([equal_w] * n)
    else:
        weights_vec = abs_loadings / abs_loadings.sum()

    weights = {col: w for col, w in zip(cols, weights_vec)}
    loadings = {col: l for col, l in zip(cols, loadings_vec)}

    return weights, loadings


# ------------ 1) Spaltengruppen für die drei Indizes ------------

economic_cols_pca = [
    "Ranking Emission Intensity / GDP for selected sectors",
    "Ranking National Energy Mix 2019 Share High Carbon",
]

adaptive_cols_pca = [
    "Ranking Cost of Capital Average Rank 2019",
    "Ranking Share Investment Capacity / GVA, 2019, NUTS 2",
]

socio_cols_pca = [
    "Ranking Subnational HDI 2019",
    "Ranking Regional Development Gap 2019",
]

# Prüfen, ob alle benötigten Spalten existieren
for group_name, cols in [
    ("Economic Exposure", economic_cols_pca),
    ("Adaptive Capacity", adaptive_cols_pca),
    ("Socioeconomic Sensitivity", socio_cols_pca),
]:
    missing = [c for c in cols if c not in jtf_df.columns]
    if missing:
        raise ValueError(f"Fehlende Ranking-Spalten für PCA in {group_name}: {missing}")


# ------------ 2) PCA-Weights je Index berechnen ------------

pca_weight_rows = []

# Economic Exposure
econ_weights, econ_loadings = compute_pca_weights(jtf_df, economic_cols_pca, "Index Economic Exposure PCA")
jtf_df["Index Economic Exposure PCA"] = sum(
    econ_weights[col] * jtf_df[col] for col in economic_cols_pca
)

for col in economic_cols_pca:
    pca_weight_rows.append({
        "Index": "Index Economic Exposure PCA",
        "Indicator": col,
        "PCA Loading": econ_loadings[col],
        "PCA Weight": econ_weights[col],
    })

# Adaptive Capacity
adapt_weights, adapt_loadings = compute_pca_weights(jtf_df, adaptive_cols_pca, "Index Adaptive Capacity PCA")
jtf_df["Index Adaptive Capacity PCA"] = sum(
    adapt_weights[col] * jtf_df[col] for col in adaptive_cols_pca
)

for col in adaptive_cols_pca:
    pca_weight_rows.append({
        "Index": "Index Adaptive Capacity PCA",
        "Indicator": col,
        "PCA Loading": adapt_loadings[col],
        "PCA Weight": adapt_weights[col],
    })

# Socioeconomic Sensitivity
socio_weights, socio_loadings = compute_pca_weights(jtf_df, socio_cols_pca, "Index Socioeconomic Sensitivity PCA")
jtf_df["Index Socioeconomic Sensitivity PCA"] = sum(
    socio_weights[col] * jtf_df[col] for col in socio_cols_pca
)

for col in socio_cols_pca:
    pca_weight_rows.append({
        "Index": "Index Socioeconomic Sensitivity PCA",
        "Indicator": col,
        "PCA Loading": socio_loadings[col],
        "PCA Weight": socio_weights[col],
    })

# Tabelle mit PCA-Gewichten
pca_weights_df = pd.DataFrame(pca_weight_rows)


# ------------ 3) Output-Format für Regionen-Tabelle (analog zur 02er-Datei) ------------

# Achtung: wir nutzen weiter "Index High Carbon Employment"
# und ersetzen die bisherigen Index-Spalten durch die PCA-Varianten

pca_region_cols = [
    "Country Code",
    "Country Name",
    "Corresponding NUTS2 level",
    "NUTS 2 Code",
    "Corresponding NUTS1 level",
    "NUTS 1 Code",
    "Index Economic Exposure PCA",
    "Index High Carbon Employment",
    "Index Adaptive Capacity PCA",
    "Index Socioeconomic Sensitivity PCA",
]

missing_pca_region = [c for c in pca_region_cols if c not in jtf_df.columns]
if missing_pca_region:
    raise ValueError(f"Fehlende Spalten für die PCA-Regionstabelle: {missing_pca_region}")

pca_regions_df = jtf_df[pca_region_cols].copy()


# ------------ 4) Excel mit zwei Tabellenblättern schreiben ------------

with pd.ExcelWriter(pca_output_file, engine="openpyxl") as writer:
    pca_regions_df.to_excel(writer, index=False, sheet_name="JTF Regions PCA Indices")
    pca_weights_df.to_excel(writer, index=False, sheet_name="PCA Weights")

print(f"PCA-Datei gespeichert unter:\n{pca_output_file}")

pca_pdf_file = pdf_dir / "03_JTF_Regions_Ranking_PCA.pdf"
dfs_to_pdf(
    [
        ("JTF Regions PCA Indices", pca_regions_df),
        ("PCA Weights", pca_weights_df),
    ],
    pca_pdf_file
)
print(f"PCA-PDF gespeichert unter:\n{pca_pdf_file}")

# -------------------------------------------------------------
# ENTROPY WEIGHTING FOR INDICES AND NEW ENTROPY-BASED INDICES
# -------------------------------------------------------------

entropy_output_file = output_dir / "04_JTF_Regions_Ranking_Entropy.xlsx"

# --- Helper: compute entropy weights for a set of ranking columns ---

def compute_entropy_weights(df, cols):
    """
    df: DataFrame with data (jtf_df)
    cols: list of column names (ranking columns)

    Returns:
    - weights: dict {col -> entropy weight}
    - entropies: dict {col -> entropy value e_j}
    """
    X = df[cols].apply(pd.to_numeric, errors="coerce")
    weights = {}
    entropies = {}

    diversifications = {}

    for col in cols:
        s = X[col].dropna()

        # If no valid data: no info -> entropy = 1, diversification = 0
        if len(s) == 0:
            entropies[col] = 1.0
            diversifications[col] = 0.0
            continue

        col_sum = s.sum()

        # If all values are zero -> no variation, no info
        if col_sum == 0:
            entropies[col] = 1.0
            diversifications[col] = 0.0
            continue

        # Proportions p_ij
        p = s / col_sum

        # Entropy e_j = -k * sum(p_ij * ln p_ij), k = 1 / ln(n)
        n_j = len(s)
        k = 1.0 / np.log(n_j)

        # Avoid log(0): restrict to p > 0
        p_nonzero = p[p > 0]
        e_j = -k * (p_nonzero * np.log(p_nonzero)).sum()

        entropies[col] = e_j
        diversifications[col] = 1.0 - e_j

    # Convert diversification into weights
    div_values = np.array(list(diversifications.values()))
    cols_list = list(diversifications.keys())

    # If all diversifications are zero -> equal weights
    if np.all(div_values <= 0):
        m = len(cols_list)
        w = np.array([1.0 / m] * m) if m > 0 else np.array([])
    else:
        # Negative diversifications are set to zero
        div_values = np.clip(div_values, a_min=0.0, a_max=None)
        w = div_values / div_values.sum()

    for col, w_j in zip(cols_list, w):
        weights[col] = float(w_j)

    return weights, entropies


# --- Indicator groups (same as for PCA) ---

economic_cols_entropy = [
    "Ranking Emission Intensity / GDP for selected sectors",
    "Ranking National Energy Mix 2019 Share High Carbon",
]

adaptive_cols_entropy = [
    "Ranking Cost of Capital Average Rank 2019",
    "Ranking Share Investment Capacity / GVA, 2019, NUTS 2",
]

socio_cols_entropy = [
    "Ranking Subnational HDI 2019",
    "Ranking Regional Development Gap 2019",
    "Ranking Share of the Population aged 50 to 64, 2019, NUTS 2",
]

# Check required columns
for group_name, cols in [
    ("Economic Exposure", economic_cols_entropy),
    ("Adaptive Capacity", adaptive_cols_entropy),
    ("Socioeconomic Sensitivity", socio_cols_entropy),
]:
    missing = [c for c in cols if c not in jtf_df.columns]
    if missing:
        raise ValueError(f"Missing ranking columns for entropy in {group_name}: {missing}")


# --- 1) Compute entropy weights and new indices ---

entropy_weight_rows = []

# Economic Exposure Entropy Index
econ_w, econ_e = compute_entropy_weights(jtf_df, economic_cols_entropy)
jtf_df["Index Economic Exposure Entropy"] = sum(
    econ_w[col] * jtf_df[col] for col in economic_cols_entropy
)

for col in economic_cols_entropy:
    entropy_weight_rows.append({
        "Index": "Index Economic Exposure Entropy",
        "Indicator": col,
        "Entropy": econ_e[col],
        "Entropy Weight": econ_w[col],
    })

# Adaptive Capacity Entropy Index
adapt_w, adapt_e = compute_entropy_weights(jtf_df, adaptive_cols_entropy)
jtf_df["Index Adaptive Capacity Entropy"] = sum(
    adapt_w[col] * jtf_df[col] for col in adaptive_cols_entropy
)

for col in adaptive_cols_entropy:
    entropy_weight_rows.append({
        "Index": "Index Adaptive Capacity Entropy",
        "Indicator": col,
        "Entropy": adapt_e[col],
        "Entropy Weight": adapt_w[col],
    })

# Socioeconomic Sensitivity Entropy Index
socio_w, socio_e = compute_entropy_weights(jtf_df, socio_cols_entropy)
jtf_df["Index Socioeconomic Sensitivity Entropy"] = sum(
    socio_w[col] * jtf_df[col] for col in socio_cols_entropy
)

for col in socio_cols_entropy:
    entropy_weight_rows.append({
        "Index": "Index Socioeconomic Sensitivity Entropy",
        "Indicator": col,
        "Entropy": socio_e[col],
        "Entropy Weight": socio_w[col],
    })

entropy_weights_df = pd.DataFrame(entropy_weight_rows)


# --- 2) Region-level output (same structure as PCA / weighted file) ---

entropy_region_cols = [
    "Country Code",
    "Country Name",
    "Corresponding NUTS2 level",
    "NUTS 2 Code",
    "Corresponding NUTS1 level",
    "NUTS 1 Code",
    "Index Economic Exposure Entropy",
    "Index High Carbon Employment",
    "Index Adaptive Capacity Entropy",
    "Index Socioeconomic Sensitivity Entropy",
]

missing_entropy_region = [c for c in entropy_region_cols if c not in jtf_df.columns]
if missing_entropy_region:
    raise ValueError(f"Missing columns for entropy region table: {missing_entropy_region}")

entropy_regions_df = jtf_df[entropy_region_cols].copy()


# --- 3) Write Excel with two sheets: indices + weights ---

with pd.ExcelWriter(entropy_output_file, engine="openpyxl") as writer:
    entropy_regions_df.to_excel(writer, index=False, sheet_name="JTF Regions Entropy Indices")
    entropy_weights_df.to_excel(writer, index=False, sheet_name="Entropy Weights")

print(f"Entropy weighting file saved to:\n{entropy_output_file}")

entropy_pdf_file = pdf_dir / "04_JTF_Regions_Ranking_Entropy.pdf"
dfs_to_pdf(
    [
        ("JTF Regions Entropy Indices", entropy_regions_df),
        ("Entropy Weights", entropy_weights_df),
    ],
    entropy_pdf_file
)
print(f"Entropy-PDF gespeichert unter:\n{entropy_pdf_file}")


# -------------------------------------------------------------
# REDUCED CORE INDICES PDF (NO EXPORTS VERSION)
# -------------------------------------------------------------

pdf_reduced_cols = [
    "Country Code",
    "Country Name",
    "Corresponding NUTS2 level",
    "NUTS 2 Code",
    "Corresponding NUTS1 level",
    "NUTS 1 Code",
    "Index Economic Exposure 2 no exports",
    "Index High Carbon Employment",
    "Index Adaptive Capacity",
    "Index Socioeconomic Sensitivity",
]

pdf_reduced_df = jtf_df[pdf_reduced_cols].copy()

pdf_reduced_df = pdf_reduced_df.rename(
    columns={"Index Economic Exposure 2 no exports": "Index Economic Exposure"}
)

reduced_indices_pdf_file = pdf_dir / "05_JTF_Regions_Core_Indices.pdf"

dfs_to_pdf(
    [("JTF Regions Core Indices", pdf_reduced_df)],
    reduced_indices_pdf_file
)

print(f"Reduzierte Indizes-PDF gespeichert unter:\n{reduced_indices_pdf_file}")



# ---------- Datei schreiben ----------
jtf_df.to_excel(output_file, index=False, sheet_name="JTF Regions Ranking")

ranking_pdf_file = pdf_dir / "01_JTF_Regions_Ranking.pdf"
dfs_to_pdf([("JTF Regions Ranking", jtf_df)], ranking_pdf_file)
print(f"PDF gespeichert unter:\n{ranking_pdf_file}")


print(f"Fertig! Datei gespeichert unter:\n{output_file}")
