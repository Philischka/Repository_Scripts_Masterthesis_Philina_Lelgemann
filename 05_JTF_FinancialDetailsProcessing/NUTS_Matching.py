import pandas as pd
from pathlib import Path

# Pfade anpassen, falls nötig
csv_path = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/04_JTF_Finances_Details/2021-2027_JTF_Finances_Details_20251115.csv")
eligible_path = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/01_Eligible Regions/Eligible JTF Regions.xlsx")

output_dir = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/04_JTF_Finances_Details/Data_used")
output_dir.mkdir(parents=True, exist_ok=True)
output_path = output_dir / "2021-2027_JTF_Finances_Details_with_NUTS_20251115.csv"

# 1. CSV mit JTF-Finanzflüssen einlesen
df = pd.read_csv(csv_path)

# === total_amount in einheitliches numerisches Euro-Format (ganze Euro) umwandeln ===

import numpy as np
import re

def parse_amount_int(x):
    """
    Wandelt einen Betrag wie '2,667,228', '97 100 000', '2.667.228 €'
    robust in einen Integer-Eurobetrag um.
    Entfernt alle Nicht-Ziffern (außer Minus).
    """
    if pd.isna(x):
        return np.nan

    s = str(x).strip()
    if s == "":
        return np.nan

    # Alles entfernen außer Ziffern und Minus
    s = re.sub(r"[^0-9\-]", "", s)

    if s == "" or s == "-":
        return np.nan

    return int(s)  # <-- KONVERTIERT ZU ECHTER INTEGER-ZAHL

# Neue numerische Spalte
df["total_amount_eur"] = df["total_amount"].apply(parse_amount_int).astype("Int64")

print(df[["total_amount", "total_amount_eur"]].head())
print(df["total_amount_eur"].dtype)

# === eu_amount in einheitliches numerisches Euro-Format (ganze Euro) umwandeln ===

df["eu_amount_eur"] = df["eu_amount"].apply(parse_amount_int).astype("Int64")

print(df[["eu_amount", "eu_amount_eur"]].head())
print("Datentyp von eu_amount_eur:", df["eu_amount_eur"].dtype)


# === Intervention Fields einlesen und Policy Objectives mappen ===

intervention_path = Path(
    "/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/03_Intervention Fields/Intervention Fields-1.xlsx"
)

# Excel mit Intervention Fields einlesen
interventions = pd.read_excel(intervention_path)

# Spaltennamen säubern (Leerzeichen, Groß-/Kleinschreibung etc.)
interventions.columns = interventions.columns.str.strip()

# Dynamisch die Spalte für die Policy-Category-Interpretation finden
policy_cat_col = None
for col in interventions.columns:
    if col.strip().lower() == "policy category interpretation".lower():
        policy_cat_col = col
        break

# Prüfen, ob die Pflichtspalten existieren
needed_cols = ["Intervention Field", "Policy Objective"]
missing_cols = [c for c in needed_cols if c not in interventions.columns]
if missing_cols:
    raise ValueError(f"In 'Intervention Fields-1.xlsx' fehlen folgende Spalten: {missing_cols}")

# --- Sonderfälle für Intervention Field Codes 145a und 145b ---
df["category_code"] = df["category_code"].astype(str).str.strip()
df.loc[df["category_code"] == "145a", "category_code"] = "1451"
df.loc[df["category_code"] == "145b", "category_code"] = "1452"

# --- CSV-Seite: Intervention Field aus category_code, NUMERISCH ---
df["Intervention Field"] = pd.to_numeric(df["category_code"], errors="coerce").astype("Int64")

# --- Excel-Seite: Intervention Field & Policy Objective NUMERISCH ---
interventions["Intervention Field"] = (
    pd.to_numeric(interventions["Intervention Field"], errors="coerce")
      .astype("Int64")
)
interventions["Policy Objective"] = (
    pd.to_numeric(interventions["Policy Objective"], errors="coerce")
      .astype("Int64")
)

# Spalten auswählen, die wir übernehmen wollen
cols_to_keep = ["Intervention Field", "Policy Objective"]
if "Innovation and Economic Transformation" in interventions.columns:
    cols_to_keep.append("Innovation and Economic Transformation")
if policy_cat_col is not None:
    cols_to_keep.append(policy_cat_col)

interventions = interventions[cols_to_keep]

# --- Merge: numerischer Join über Intervention Field ---
df = df.merge(
    interventions,
    on="Intervention Field",
    how="left",     # alle Zeilen aus der Finanz-CSV behalten
    validate="m:1"  # viele Finanzzeilen -> genau 1 Mapping-Zeile pro Intervention Field
)

# Neue Spalte "Policy Category Title" befüllen:
if policy_cat_col is not None:
    # Textbeschreibung aus der Excel übernehmen
    df["Policy Category Title"] = df[policy_cat_col]
else:
    # Fallback: Mapping von numeric Policy Objective -> Titel (aus deiner Beschreibung)
    po_to_title = {
        1: "Innovation and Economic Transformation",
        2: "Decarbonization",
        3: "Mobility and Infrastructure",
        4: "Social Infrastructure",
        5: "Local communities/tourism/culture and natural heritage",
        6: "Other",
        7: "Technical Assistance",
        8: "Labour and Reskilling"
    }
    df["Policy Category Title"] = df["Policy Objective"].map(po_to_title)

# Kontrolle der Datentypen (sollten Int64 sein)
print("Dtypes nach Merge (Intervention Field / Policy Objective):")
print(df[["Intervention Field", "Policy Objective"]].dtypes)

# Optional: wie viele Zeilen haben keinen Policy-Objective-Match?
no_match = df["Policy Objective"].isna().sum()
print(f"Zeilen ohne Intervention-Field-Match (Policy Objective NaN): {no_match}")

print("Spalte 'Policy Category Title' erfolgreich hinzugefügt.")



# 2. Excel mit den NUTS-Informationen einlesen
# Falls mehrere Sheets vorhanden sind, ggf. sheet_name anpassen
eligible = pd.read_excel(eligible_path)

# Prüfe kurz, ob die erwarteten Spalten existieren
required_cols = ["CCI", "NUTS 2 Code", "NUTS 1 Code"]
missing = [c for c in required_cols if c not in eligible.columns]
if missing:
    raise ValueError(f"Folgende Spalten fehlen in 'Eligible JTF Regions.xlsx': {missing}")

# 3. Neue Spalten in der CSV hinzufügen (zunächst leer)
if "NUTS 2 Code" not in df.columns:
    df["NUTS 2 Code"] = pd.NA
if "NUTS 1 Code" not in df.columns:
    df["NUTS 1 Code"] = pd.NA

# 4. Matching für die Länder
#  Belgien: Zeilen aus der Eligible-Tabelle filtern
#    (Annahme: in der CCI-Spalte steht BE für Belgien, z.B. '2021BE16FFPR001')
eligible_be = eligible[eligible["CCI"].astype(str).str.contains("BE", na=False)]

# Mapping-Tabellen von CCI -> NUTS Codes erstellen
cci_to_nuts1_be = dict(zip(eligible_be["CCI"], eligible_be["NUTS 1 Code"]))
cci_to_nuts2_be = dict(zip(eligible_be["CCI"], eligible_be["NUTS 2 Code"]))


# 5. Für alle Zeilen der CSV, deren CCI in den belgischen CCI-Werten vorkommt,
#    die NUTS 2 / NUTS 1 Codes zuordnen
# Sicherstellen, dass CCI als String behandelt wird
df["CCI"] = df["CCI"].astype(str)

mask_be = df["CCI"].isin(eligible_be["CCI"])

df.loc[mask_be, "NUTS 2 Code"] = df.loc[mask_be, "CCI"].map(cci_to_nuts2_be)
df.loc[mask_be, "NUTS 1 Code"] = df.loc[mask_be, "CCI"].map(cci_to_nuts1_be)

# Optional: kurze Kontrolle, wie viele belgische Zeilen gematched wurden
print(f"Anzahl gematchter belgischer Zeilen: {mask_be.sum()}")

# === Bulgaria Matching (nur NUTS 1) ===

# 1. Bulgarien-Zeilen in der Eligible-Datei filtern
eligible_bg = eligible[eligible["CCI"].astype(str) == "2021BG16FFPR003"]

# 2. Mapping CCI -> NUTS 1 Code erstellen
cci_to_nuts1_bg = dict(zip(eligible_bg["CCI"], eligible_bg["NUTS 1 Code"]))

# 3. Zeilen in der Finanz-CSV mit diesem bulgarischen CCI finden
mask_bg = df["CCI"].astype(str) == "2021BG16FFPR003"

# 4. Nur NUTS 1 Code setzen (NUTS 2 bleibt wie es ist / NA)
df.loc[mask_bg, "NUTS 1 Code"] = df.loc[mask_bg, "CCI"].map(cci_to_nuts1_bg)

print(f"Anzahl gematchter bulgarischer Zeilen (nur NUTS 1): {mask_bg.sum()}")

# === Czech Republic Matching über priority_name ===

# Relevante Prioritäten definieren
cz_priority_to_nuts2 = {
    "Priorita Karlovarský kraj": "CZ04",
    "Priorita Ústecký kraj": "CZ04",
    "Priorita Moravskoslezský kraj": "CZ08"
}

cz_priorities = list(cz_priority_to_nuts2.keys())

# 1. Eligible-Datei filtern
eligible_cz = eligible[eligible["priority_name"].isin(cz_priorities)]

# 2. Mapping priority_name -> NUTS 1 Code aus Eligible-Datei
priority_to_nuts1_cz = dict(zip(eligible_cz["priority_name"], eligible_cz["NUTS 1 Code"]))

# 3. In der Finanz-CSV: Zeilen mit diesen priority_name-Werten finden
mask_cz = df["priority_name"].isin(cz_priorities)

# 4. NUTS 2 Code setzen (hart kodiert)
df.loc[mask_cz, "NUTS 2 Code"] = df.loc[mask_cz, "priority_name"].map(cz_priority_to_nuts2)

# 5. NUTS 1 Code aus Eligible-JTF übernehmen
df.loc[mask_cz, "NUTS 1 Code"] = df.loc[mask_cz, "priority_name"].map(priority_to_nuts1_cz)

print(f"Anzahl gematchter tschechischer Zeilen: {mask_cz.sum()}")

# === Sonderregel: Technická pomoc ===
mask_tp = df["priority_name"] == "Technická pomoc"

df.loc[mask_tp, "NUTS 1 Code"] = "CZ0"

print(f"Anzahl Zeilen mit 'Technická pomoc': {mask_tp.sum()}")

# === Denmark Matching (nur NUTS 1) ===

# 1. Dänemark-Zeilen in der Eligible-Datei über CCI filtern
eligible_dk = eligible[eligible["CCI"].astype(str) == "2021DK16JTPR001"]

# 2. Mapping CCI -> NUTS 1 Code erstellen
cci_to_nuts1_dk = dict(zip(eligible_dk["CCI"], eligible_dk["NUTS 1 Code"]))

# 3. Zeilen in der Finanz-CSV mit diesem dänischen CCI finden
mask_dk = df["CCI"].astype(str) == "2021DK16JTPR001"

# 4. Nur NUTS 1 Code setzen (NUTS 2 bleibt unverändert)
df.loc[mask_dk, "NUTS 1 Code"] = df.loc[mask_dk, "CCI"].map(cci_to_nuts1_dk)

print(f"Anzahl gematchter dänischer Zeilen (nur NUTS 1): {mask_dk.sum()}")

# === Germany Matching ===

# Sicherstellen, dass CCI als String behandelt wird
df["CCI"] = df["CCI"].astype(str)
eligible["CCI"] = eligible["CCI"].astype(str)

# --- Fall 1: CCI 2021DE16FFPR002 oder 2021DE05FFPR001 -> NUR NUTS 1 Code,
#             gematcht auf CCI 2021DE16FFPR002 in der Eligible-Datei
eligible_de_002 = eligible[eligible["CCI"] == "2021DE16FFPR002"]

if not eligible_de_002.empty:
    nuts1_de_002 = eligible_de_002["NUTS 1 Code"].iloc[0]
    mask_de_002_005 = df["CCI"].isin(["2021DE16FFPR002", "2021DE05FFPR001"])
    df.loc[mask_de_002_005, "NUTS 1 Code"] = nuts1_de_002
    print(f"DE: NUTS 1 für CCI 2021DE16FFPR002/2021DE05FFPR001 gesetzt: {mask_de_002_005.sum()} Zeilen")
else:
    print("Warnung: Kein Eintrag für CCI 2021DE16FFPR002 in Eligible-Tabelle gefunden.")

# --- Fall 2: priority_name Schwedt/Oder -> NUTS 2 + NUTS 1 per priority_name
schwedt_name = "Unterstützung des Strukturwandels in der Raffinerieregion Schwedt/Oder in der Uckermark"
eligible_schwedt = eligible[eligible["priority_name"] == schwedt_name]

if not eligible_schwedt.empty:
    nuts2_schwedt = eligible_schwedt["NUTS 2 Code"].iloc[0]
    nuts1_schwedt = eligible_schwedt["NUTS 1 Code"].iloc[0]
    mask_schwedt = df["priority_name"] == schwedt_name
    df.loc[mask_schwedt, "NUTS 2 Code"] = nuts2_schwedt
    df.loc[mask_schwedt, "NUTS 1 Code"] = nuts1_schwedt
    print(f"DE: Schwedt/Oder-Zeilen gematcht: {mask_schwedt.sum()}")
else:
    print("Warnung: Kein Eintrag für Schwedt/Oder priority_name in Eligible-Tabelle gefunden.")

# --- Fall 3: CCI 2021DE16FFPR004 -> NUTS 2 + NUTS 1 per CCI
eligible_de_004 = eligible[eligible["CCI"] == "2021DE16FFPR004"]

if not eligible_de_004.empty:
    nuts2_de_004 = eligible_de_004["NUTS 2 Code"].iloc[0]
    nuts1_de_004 = eligible_de_004["NUTS 1 Code"].iloc[0]
    mask_de_004 = df["CCI"] == "2021DE16FFPR004"
    df.loc[mask_de_004, "NUTS 2 Code"] = nuts2_de_004
    df.loc[mask_de_004, "NUTS 1 Code"] = nuts1_de_004
    print(f"DE: Zeilen mit CCI 2021DE16FFPR004 gematcht: {mask_de_004.sum()}")
else:
    print("Warnung: Kein Eintrag für CCI 2021DE16FFPR004 in Eligible-Tabelle gefunden.")

# --- Fall 4: CCI 2021DE16FFPR003 -> NUR NUTS 1 per CCI
eligible_de_003 = eligible[eligible["CCI"] == "2021DE16FFPR003"]

if not eligible_de_003.empty:
    nuts1_de_003 = eligible_de_003["NUTS 1 Code"].iloc[0]
    mask_de_003 = df["CCI"] == "2021DE16FFPR003"
    df.loc[mask_de_003, "NUTS 1 Code"] = nuts1_de_003
    print(f"DE: Zeilen mit CCI 2021DE16FFPR003 (nur NUTS 1) gematcht: {mask_de_003.sum()}")
else:
    print("Warnung: Kein Eintrag für CCI 2021DE16FFPR003 in Eligible-Tabelle gefunden.")

# --- Fall 5: priority_name Lausitz (Brandenburg) -> NUTS 2 + NUTS 1 per priority_name
lausitz_name = "Unterstützung des Strukturwandels im Braunkohlerevier Lausitz (Brandenburg)"
eligible_lausitz = eligible[eligible["priority_name"] == lausitz_name]

if not eligible_lausitz.empty:
    nuts2_lausitz = eligible_lausitz["NUTS 2 Code"].iloc[0]
    nuts1_lausitz = eligible_lausitz["NUTS 1 Code"].iloc[0]
    mask_lausitz = df["priority_name"] == lausitz_name
    df.loc[mask_lausitz, "NUTS 2 Code"] = nuts2_lausitz
    df.loc[mask_lausitz, "NUTS 1 Code"] = nuts1_lausitz
    print(f"DE: Lausitz-Zeilen gematcht: {mask_lausitz.sum()}")
else:
    print("Warnung: Kein Eintrag für Lausitz priority_name in Eligible-Tabelle gefunden.")

# === Estonia Matching (nur NUTS 1) ===

# Eligible-Tabelle nach diesem CCI filtern
eligible_ee = eligible[eligible["CCI"] == "2021EE16FFPR001"]

if not eligible_ee.empty:
    nuts1_ee = eligible_ee["NUTS 1 Code"].iloc[0]
    
    # entsprechende Zeilen in der CSV finden
    mask_ee = df["CCI"] == "2021EE16FFPR001"
    
    # Nur NUTS 1 setzen
    df.loc[mask_ee, "NUTS 1 Code"] = nuts1_ee
    
    print(f"EE: NUTS 1 Code für CCI 2021EE16FFPR001 gesetzt: {mask_ee.sum()} Zeilen")
else:
    print("Warnung: Kein Eintrag für CCI 2021EE16FFPR001 in Eligible-Tabelle gefunden.")

# === France Matching ===

# zur Sicherheit als String behandeln
df["CCI"] = df["CCI"].astype(str)
eligible["CCI"] = eligible["CCI"].astype(str)

# Gruppe 1: vollen NUTS 1 + NUTS 2 übernehmen
fr_full_ccis = [
    "2021FR16FFPR010",
    "2021FR16FFPR006",
    "2021FR16FFPR003",
    "2021FR16FFPR018",
    "2021FR16FFPR001"
]

for cci_val in fr_full_ccis:
    eligible_fr = eligible[eligible["CCI"] == cci_val]
    if not eligible_fr.empty:
        nuts2_fr = eligible_fr["NUTS 2 Code"].iloc[0]
        nuts1_fr = eligible_fr["NUTS 1 Code"].iloc[0]

        mask_fr = df["CCI"] == cci_val
        df.loc[mask_fr, "NUTS 2 Code"] = nuts2_fr
        df.loc[mask_fr, "NUTS 1 Code"] = nuts1_fr

        print(f"FR: NUTS 1+2 für CCI {cci_val} gesetzt: {mask_fr.sum()} Zeilen")
    else:
        print(f"Warnung: Kein Eintrag für CCI {cci_val} in Eligible-Tabelle gefunden.")

# Gruppe 2: nur NUTS 1 übernehmen (2021FR16FFPR014)
cci_fr_only_nuts1 = "2021FR16FFPR014"
eligible_fr_014 = eligible[eligible["CCI"] == cci_fr_only_nuts1]

if not eligible_fr_014.empty:
    nuts1_fr_014 = eligible_fr_014["NUTS 1 Code"].iloc[0]

    mask_fr_014 = df["CCI"] == cci_fr_only_nuts1
    df.loc[mask_fr_014, "NUTS 1 Code"] = nuts1_fr_014

    print(f"FR: nur NUTS 1 für CCI {cci_fr_only_nuts1} gesetzt: {mask_fr_014.sum()} Zeilen")
else:
    print(f"Warnung: Kein Eintrag für CCI {cci_fr_only_nuts1} in Eligible-Tabelle gefunden.")

# === Ireland Matching (NUTS 1 + NUTS 2) ===

cci_ie = "2021IE16JTPR001"

eligible_ie = eligible[eligible["CCI"] == cci_ie]

if not eligible_ie.empty:
    nuts2_ie = eligible_ie["NUTS 2 Code"].iloc[0]
    nuts1_ie = eligible_ie["NUTS 1 Code"].iloc[0]

    mask_ie = df["CCI"] == cci_ie
    df.loc[mask_ie, "NUTS 2 Code"] = nuts2_ie
    df.loc[mask_ie, "NUTS 1 Code"] = nuts1_ie

    print(f"IE: NUTS 1+2 für CCI {cci_ie} gesetzt: {mask_ie.sum()} Zeilen")
else:
    print(f"Warnung: Kein Eintrag für CCI {cci_ie} in Eligible-Tabelle gefunden.")

# === Greece Matching: Δράσεις Περιφέρειας Νοτίου Αιγαίου ===

gr_priority = "Δράσεις Περιφέρειας Νοτίου Αιγαίου"

# 1. Passende Zeile in der Eligible-Datei suchen
eligible_gr = eligible[eligible["priority_name"] == gr_priority]

if not eligible_gr.empty:
    nuts2_gr = eligible_gr["NUTS 2 Code"].iloc[0]
    nuts1_gr = eligible_gr["NUTS 1 Code"].iloc[0]

    # 2. Entsprechende Zeilen in der Finanz-CSV finden
    mask_gr = df["priority_name"] == gr_priority

    # 3. NUTS 2 und NUTS 1 setzen
    df.loc[mask_gr, "NUTS 2 Code"] = nuts2_gr
    df.loc[mask_gr, "NUTS 1 Code"] = nuts1_gr

    print(f"GR: NUTS 1+2 für '{gr_priority}' gesetzt: {mask_gr.sum()} Zeilen")
else:
    print(f"Warnung: Kein Eintrag für priority_name '{gr_priority}' in Eligible-Tabelle gefunden.")

# === Spain Matching (priority_name + priority_name_2) ===

# Sicherstellen, dass die Hilfsspalte existiert
if "priority_name_2" not in eligible.columns:
    raise ValueError("In der Eligible-Datei fehlt die Spalte 'priority_name_2'.")

# 1) Direktes Matching über priority_name (ohne STEP)

spain_primary_names = [
    "A Coruña",
    "Asturias",
    "León y Palencia",
    "Teruel",
    "Almería",
    "Córdoba",
    "Cádiz",
    "Zona de Transición Justa de Alcudia"
]

for name in spain_primary_names:
    elig_row = eligible[eligible["priority_name"] == name]
    if not elig_row.empty:
        nuts2 = elig_row["NUTS 2 Code"].iloc[0]
        nuts1 = elig_row["NUTS 1 Code"].iloc[0]

        mask = df["priority_name"] == name
        df.loc[mask, "NUTS 2 Code"] = nuts2
        df.loc[mask, "NUTS 1 Code"] = nuts1

        print(f"ES: NUTS 1+2 über priority_name '{name}' gesetzt: {mask.sum()} Zeilen")
    else:
        print(f"ES Warnung: Kein Eintrag in Eligible für priority_name '{name}' gefunden.")

# 2) Matching über priority_name_2 (STEP-Varianten)

spain_step_names = [
    "A Coruña STEP",
    "Asturias STEP",
    "León y Palencia STEP",
    "Teruel STEP",
    "Andalucía STEP",
    "Zona de Transición Justa de Alcudia STEP"
]

for step_name in spain_step_names:
    elig_row = eligible[eligible["priority_name_2"] == step_name]
    if not elig_row.empty:
        nuts2 = elig_row["NUTS 2 Code"].iloc[0]
        nuts1 = elig_row["NUTS 1 Code"].iloc[0]

        # In der CSV steht der gleiche STEP-Name in priority_name
        mask = df["priority_name"] == step_name
        df.loc[mask, "NUTS 2 Code"] = nuts2
        df.loc[mask, "NUTS 1 Code"] = nuts1

        print(f"ES: NUTS 1+2 über priority_name_2 '{step_name}' (CSV priority_name) gesetzt: {mask.sum()} Zeilen")
    else:
        print(f"ES Warnung: Kein Eintrag in Eligible für priority_name_2 '{step_name}' gefunden.")

# === Croatia Matching (nur NUTS 1) ===

cci_hr = "2021HR16FFPR002"

eligible_hr = eligible[eligible["CCI"] == cci_hr]

if not eligible_hr.empty:
    nuts1_hr = eligible_hr["NUTS 1 Code"].iloc[0]

    mask_hr = df["CCI"] == cci_hr
    df.loc[mask_hr, "NUTS 1 Code"] = nuts1_hr

    print(f"HR: NUR NUTS 1 für CCI {cci_hr} gesetzt: {mask_hr.sum()} Zeilen")
else:
    print(f"Warnung: Kein Eintrag für CCI {cci_hr} in Eligible-Tabelle gefunden.")

# === Italy Matching (priority_name, NUTS 1 + NUTS 2) ===

it_priority_names = [
    "Sostegno alla transizione del Sulcis Iglesiente",
    "Sostegno alla transizione della Provincia di Taranto"
]

for pname in it_priority_names:
    elig_it = eligible[eligible["priority_name"] == pname]

    if not elig_it.empty:
        nuts2_it = elig_it["NUTS 2 Code"].iloc[0]
        nuts1_it = elig_it["NUTS 1 Code"].iloc[0]

        mask_it = df["priority_name"] == pname
        df.loc[mask_it, "NUTS 2 Code"] = nuts2_it
        df.loc[mask_it, "NUTS 1 Code"] = nuts1_it

        print(f"IT: NUTS 1+2 für '{pname}' gesetzt: {mask_it.sum()} Zeilen")

    else:
        print(f"Italien Warnung: Kein Eintrag für priority_name '{pname}' in Eligible-Tabelle gefunden.")

# === Cyprus Matching (NUTS 1 + NUTS 2) ===

cci_cy = "2021CY16FFPR001"

eligible_cy = eligible[eligible["CCI"] == cci_cy]

if not eligible_cy.empty:
    nuts2_cy = eligible_cy["NUTS 2 Code"].iloc[0]
    nuts1_cy = eligible_cy["NUTS 1 Code"].iloc[0]

    mask_cy = df["CCI"] == cci_cy
    df.loc[mask_cy, "NUTS 2 Code"] = nuts2_cy
    df.loc[mask_cy, "NUTS 1 Code"] = nuts1_cy

    print(f"CY: NUTS 1+2 für CCI {cci_cy} gesetzt: {mask_cy.sum()} Zeilen")

else:
    print(f"Warnung: Kein Eintrag für CCI {cci_cy} in Eligible-Tabelle gefunden.")

# === Latvia Matching (NUTS 1 + NUTS 2) ===

cci_lv = "2021LV16FFPR001"

eligible_lv = eligible[eligible["CCI"] == cci_lv]

if not eligible_lv.empty:
    nuts2_lv = eligible_lv["NUTS 2 Code"].iloc[0]
    nuts1_lv = eligible_lv["NUTS 1 Code"].iloc[0]

    mask_lv = df["CCI"] == cci_lv
    df.loc[mask_lv, "NUTS 2 Code"] = nuts2_lv
    df.loc[mask_lv, "NUTS 1 Code"] = nuts1_lv

    print(f"LV: NUTS 1+2 für CCI {cci_lv} gesetzt: {mask_lv.sum()} Zeilen")

else:
    print(f"Warnung: Kein Eintrag für CCI {cci_lv} in Eligible-Tabelle gefunden.")


# === Lithuania Matching (NUTS 1 + NUTS 2) ===

cci_lt = "2021LT16FFPR001"

eligible_lt = eligible[eligible["CCI"] == cci_lt]

if not eligible_lt.empty:
    nuts2_lt = eligible_lt["NUTS 2 Code"].iloc[0]
    nuts1_lt = eligible_lt["NUTS 1 Code"].iloc[0]

    mask_lt = df["CCI"] == cci_lt
    df.loc[mask_lt, "NUTS 2 Code"] = nuts2_lt
    df.loc[mask_lt, "NUTS 1 Code"] = nuts1_lt

    print(f"LT: NUTS 1+2 für CCI {cci_lt} gesetzt: {mask_lt.sum()} Zeilen")

else:
    print(f"Warnung: Kein Eintrag für CCI {cci_lt} in Eligible-Tabelle gefunden.")

# === Luxembourg Matching (NUTS 1 + NUTS 2) ===

lu_ccis = ["2021LU16FFPR001", "2021LU05FFPR001"]

for cci_lu in lu_ccis:
    eligible_lu = eligible[eligible["CCI"] == cci_lu]

    if not eligible_lu.empty:
        nuts2_lu = eligible_lu["NUTS 2 Code"].iloc[0]
        nuts1_lu = eligible_lu["NUTS 1 Code"].iloc[0]

        mask_lu = df["CCI"] == cci_lu
        df.loc[mask_lu, "NUTS 2 Code"] = nuts2_lu
        df.loc[mask_lu, "NUTS 1 Code"] = nuts1_lu

        print(f"LU: NUTS 1+2 für CCI {cci_lu} gesetzt: {mask_lu.sum()} Zeilen")

    else:
        print(f"Warnung: Kein Eintrag für CCI {cci_lu} in Eligible-Tabelle gefunden.")

# === Hungary Matching (nur NUTS 1 = 'HU2/HU3') ===

# CCI-Werte in der CSV, die zu Ungarn gehören
hu_ccis_csv = ["2021HU16FFPR002", "2021HU16FFTA001"]

# Optional: prüfen, ob es in der Eligible-Datei den Eintrag 2021HU16FFPR002 gibt
eligible_hu = eligible[eligible["CCI"] == "2021HU16FFPR002"]
if eligible_hu.empty:
    print("HU Warnung: Kein Eintrag für CCI 2021HU16FFPR002 in Eligible-Tabelle gefunden.")

# Zeilen in der CSV mit den ungarischen CCIs finden
mask_hu = df["CCI"].isin(hu_ccis_csv)

# NUR NUTS 1 Code setzen, fest auf 'HU2/HU3' (nicht aus der xlsx übernehmen)
df.loc[mask_hu, "NUTS 1 Code"] = "HU2/HU3"

print(f"HU: NUR NUTS 1 = 'HU2/HU3' für CCI {hu_ccis_csv} gesetzt: {mask_hu.sum()} Zeilen")

# === Malta Matching (NUTS 1 + NUTS 2) ===

cci_mt = "2021MT16FFPR001"

eligible_mt = eligible[eligible["CCI"] == cci_mt]

if not eligible_mt.empty:
    nuts2_mt = eligible_mt["NUTS 2 Code"].iloc[0]
    nuts1_mt = eligible_mt["NUTS 1 Code"].iloc[0]

    mask_mt = df["CCI"] == cci_mt
    df.loc[mask_mt, "NUTS 2 Code"] = nuts2_mt
    df.loc[mask_mt, "NUTS 1 Code"] = nuts1_mt

    print(f"MT: NUTS 1+2 für CCI {cci_mt} gesetzt: {mask_mt.sum()} Zeilen")

else:
    print(f"Warnung: Kein Eintrag für CCI {cci_mt} in Eligible-Tabelle gefunden.")

# === Netherlands Matching (priority_name, NUTS 1 + NUTS 2) ===

nl_priority_names = [
    "Zeeuws-Vlaanderen",
    "West-Noord-Brabant",
    "Groot-Rijnmond",
    "IJmond",
    "Groningen-Emmen",
    "Zuid-Limburg"
]

for pname in nl_priority_names:
    elig_nl = eligible[eligible["priority_name"] == pname]

    if not elig_nl.empty:
        nuts2_nl = elig_nl["NUTS 2 Code"].iloc[0]
        nuts1_nl = elig_nl["NUTS 1 Code"].iloc[0]

        mask_nl = df["priority_name"] == pname
        df.loc[mask_nl, "NUTS 2 Code"] = nuts2_nl
        df.loc[mask_nl, "NUTS 1 Code"] = nuts1_nl

        print(f"NL: NUTS 1+2 für '{pname}' gesetzt: {mask_nl.sum()} Zeilen")
    else:
        print(f"NL Warnung: Kein Eintrag für priority_name '{pname}' in Eligible-Tabelle gefunden.")

# === Austria Matching (nur NUTS 1 = 'AT1/AT2') ===

at_ccis = ["2021AT05FFPR001", "2021AT16FFPR001"]

# Optional: check in Eligible-Tabelle, ob die CCIs existieren
for cci_at in at_ccis:
    if eligible[eligible["CCI"] == cci_at].empty:
        print(f"AT Warnung: Kein Eintrag für CCI {cci_at} in Eligible-Tabelle gefunden.")

# In der CSV: Zeilen mit diesen CCIs finden
mask_at = df["CCI"].isin(at_ccis)

# NUR NUTS 1 setzen, fest auf 'AT1/AT2' (nicht aus der xlsx übernehmen)
df.loc[mask_at, "NUTS 1 Code"] = "AT1/AT2"

print(f"AT: NUR NUTS 1 = 'AT1/AT2' für CCI {at_ccis} gesetzt: {mask_at.sum()} Zeilen")

# === Poland Matching (NUTS 1 + NUTS 2) ===

pl_ccis = [
    "2021PL16FFPR001",
    "2021PL16FFPR015",
    "2021PL16FFPR005",
    "2021PL16FFPR006",
    "2021PL16FFPR012"
]

for cci_pl in pl_ccis:
    elig_pl = eligible[eligible["CCI"] == cci_pl]

    if not elig_pl.empty:
        nuts2_pl = elig_pl["NUTS 2 Code"].iloc[0]
        nuts1_pl = elig_pl["NUTS 1 Code"].iloc[0]

        mask_pl = df["CCI"] == cci_pl
        df.loc[mask_pl, "NUTS 2 Code"] = nuts2_pl
        df.loc[mask_pl, "NUTS 1 Code"] = nuts1_pl

        print(f"PL: NUTS 1+2 für CCI {cci_pl} gesetzt: {mask_pl.sum()} Zeilen")
    else:
        print(f"PL Warnung: Kein Eintrag für CCI {cci_pl} in Eligible-Tabelle gefunden.")

# === Portugal Matching (NUTS 1 + NUTS 2) ===

pt_ccis = [
    "2021PT16FFPR003",
    "2021PT16FFPR004",
    "2021PT16FFPR005"
]

for cci_pt in pt_ccis:
    elig_pt = eligible[eligible["CCI"] == cci_pt]

    if not elig_pt.empty:
        nuts2_pt = elig_pt["NUTS 2 Code"].iloc[0]
        nuts1_pt = elig_pt["NUTS 1 Code"].iloc[0]

        mask_pt = df["CCI"] == cci_pt
        df.loc[mask_pt, "NUTS 2 Code"] = nuts2_pt
        df.loc[mask_pt, "NUTS 1 Code"] = nuts1_pt

        print(f"PT: NUTS 1+2 für CCI {cci_pt} gesetzt: {mask_pt.sum()} Zeilen")
    else:
        print(f"PT Warnung: Kein Eintrag für CCI {cci_pt} in Eligible-Tabelle gefunden.")

# === Romania Matching (priority_name, NUTS 1 + NUTS 2) ===

ro_priority_names = [
    "Atenuarea impactului socio-economic al tranziției la neutralitatea climatică în județul Dolj",
    "Atenuarea impactului socio-economic al tranziției la neutralitatea climatică în județul Gorj",
    "Atenuarea impactului socio-economic al tranziției la neutralitatea climatică în în județul Hunedoara",
    "Atenuarea impactului socio-economic al tranziției la neutralitatea climatică în județul Mureș",
    "Atenuarea impactului socio-economic al tranziției la neutralitatea climatică în județul Prahova",
    "Atenuarea impactului socio-economic al tranziției la neutralitatea climatică în județul Galați"
]

for pname in ro_priority_names:
    elig_ro = eligible[eligible["priority_name"] == pname]

    if not elig_ro.empty:
        nuts2_ro = elig_ro["NUTS 2 Code"].iloc[0]
        nuts1_ro = elig_ro["NUTS 1 Code"].iloc[0]

        mask_ro = df["priority_name"] == pname
        df.loc[mask_ro, "NUTS 2 Code"] = nuts2_ro
        df.loc[mask_ro, "NUTS 1 Code"] = nuts1_ro

        print(f"RO: NUTS 1+2 für '{pname}' gesetzt: {mask_ro.sum()} Zeilen")
    else:
        print(f"RO Warnung: Kein Eintrag für priority_name '{pname}' in Eligible-Tabelle gefunden.")

# === Slovenia Matching (NUTS 1 + NUTS 2) ===

cci_si = "2021SI16FFPR001"

eligible_si = eligible[eligible["CCI"] == cci_si]

if not eligible_si.empty:
    nuts2_si = eligible_si["NUTS 2 Code"].iloc[0]
    nuts1_si = eligible_si["NUTS 1 Code"].iloc[0]

    mask_si = df["CCI"] == cci_si
    df.loc[mask_si, "NUTS 2 Code"] = nuts2_si
    df.loc[mask_si, "NUTS 1 Code"] = nuts1_si

    print(f"SI: NUTS 1+2 für CCI {cci_si} gesetzt: {mask_si.sum()} Zeilen")
else:
    print(f"Warnung: Kein Eintrag für CCI {cci_si} in Eligible-Tabelle gefunden.")

# === Slovakia Matching (nur NUTS 1) ===

cci_sk = "2021SK16FFPR001"

eligible_sk = eligible[eligible["CCI"] == cci_sk]

if not eligible_sk.empty:
    nuts1_sk = eligible_sk["NUTS 1 Code"].iloc[0]

    mask_sk = df["CCI"] == cci_sk
    df.loc[mask_sk, "NUTS 1 Code"] = nuts1_sk

    print(f"SK: NUR NUTS 1 für CCI {cci_sk} gesetzt: {mask_sk.sum()} Zeilen")

else:
    print(f"Warnung: Kein Eintrag für CCI {cci_sk} in Eligible-Tabelle gefunden.")

# === Finland Matching (nur NUTS 1 – robustes CCI-Matching) ===

cci_fi = "2021FI16FFPR001"

# 1. Eligible-Datei: genaue Zeile suchen
eligible_fi = eligible.loc[eligible["CCI"].astype(str) == cci_fi]

if not eligible_fi.empty:

    # NUTS-1-Code aus der Excel holen
    nuts1_fi = eligible_fi["NUTS 1 Code"].iloc[0]

    # 2. CSV: alle Zeilen finden, die exakt diesen CCI haben
    mask_fi = df["CCI"].astype(str) == cci_fi

    # 3. Diesen Zeilen den NUTS-1-Code eintragen
    df.loc[mask_fi, "NUTS 1 Code"] = nuts1_fi

    print(f"FI: NUR NUTS 1 für CCI {cci_fi} gesetzt — {mask_fi.sum()} Zeilen")

else:
    print(f"FI WARNUNG: Kein Matching-Eintrag für {cci_fi} in der Eligible-Tabelle gefunden.")

# === Sweden Matching (priority_name, NUTS 1 + NUTS 2) ===

se_priority_names = [
    "Stålindustrin ställer om till koldioxidneutralitet i Norrbottens län",
    "Metallindustrin ställer om till koldioxidneutralitet i Västerbottens län",
    "Mineralindustrin ställer om till koldioxidneutralitet i Gotlands län"
]

for pname in se_priority_names:
    elig_se = eligible[eligible["priority_name"] == pname]

    if not elig_se.empty:
        nuts2_se = elig_se["NUTS 2 Code"].iloc[0]
        nuts1_se = elig_se["NUTS 1 Code"].iloc[0]

        mask_se = df["priority_name"] == pname
        df.loc[mask_se, "NUTS 2 Code"] = nuts2_se
        df.loc[mask_se, "NUTS 1 Code"] = nuts1_se

        print(f"SE: NUTS 1+2 für '{pname}' gesetzt: {mask_se.sum()} Zeilen")
    else:
        print(f"SE Warnung: Kein Eintrag für priority_name '{pname}' in Eligible-Tabelle gefunden.")

# 7. Spalten neu anordnen: NUTS 2 Code und NUTS 1 Code ganz vorne
first_cols = ["NUTS 2 Code", "NUTS 1 Code"]
other_cols = [col for col in df.columns if col not in first_cols]
df = df[first_cols + other_cols]


# 6. Ergebnis speichern
df.to_csv(output_path, index=False)
print(f"Datei mit NUTS-Spalten gespeichert unter: {output_path}")
