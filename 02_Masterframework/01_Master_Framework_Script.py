# -*- coding: utf-8 -*-
"""
Erstellt eine Masterdatei mit NUTS3-Regionen aus:
  /Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/01_Eligible Regions/NUTS Offiziell/NUTS2021-NUTS2024.xlsx

Ausgabe:
  /Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/02_Master_Framework/output/Master_Framework.xlsx

Aufbau
1. Country Codes (Nuts 1, 2, 3) and labels
2. Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019
3. National Share High Carbon Employment 2019

"""

from pathlib import Path
import pandas as pd
# === Pfade anpassen, falls nötig ===
INPUT_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/01_Eligible Regions/NUTS Offiziell/NUTS2021-NUTS2024.xlsx")
SHEET_NAME = "NUTS2024"
OUTPUT_DIR = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/02_Master_Framework/output")
OUTPUT_FILE = OUTPUT_DIR / "Master_Framework.xlsx"
import unicodedata
import warnings

# (Optional) openpyxl-Style-Warnung ausblenden
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl.styles.stylesheet")

def _normkey(s: str) -> str:
    """Für robuste Labelvergleiche: Kleinbuchstaben, Akzente weg, Bindestriche/Spaces vereinheitlichen."""
    s = str(s or "").strip()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.lower().replace("’", "'").replace("-", " ").replace("  ", " ").strip()
    return s

# Eurostat-Varianten -> Master-Schreibweisen (nur die gewünschten Fälle!)
ALT_LABEL_EQUIV = {
    # Frankreich
    "ile de france": "Ile-de-France",
    # Griechenland – hier NUR Akzent-/Schreibweisen-Harmonisierung,
    # KEIN inhaltliches Umpoolen auf andere Regionen!
    "dytiki ellada": "Dytiki Ellada",
    "sterea ellada": "Sterea Ellada",
}

def maybe_apply_alt_label_equiv(series):
    """Wendet ALT_LABEL_EQUIV nur an, wenn die Serie betroffene Werte enthält.
    Erwartet eine pandas.Series (eine Spalte)."""
    import pandas as pd
    if not isinstance(series, pd.Series):
        raise TypeError("maybe_apply_alt_label_equiv erwartet eine pandas.Series (z. B. df['Spaltenname']).")
    norm = series.astype(str).map(_normkey)
    if norm.isin(ALT_LABEL_EQUIV.keys()).any():
        # punktgenaue Ersetzung: nur wenn ein Key vorkommt
        return series.astype(str).apply(lambda x: ALT_LABEL_EQUIV.get(_normkey(x), x))
    return series

def _normalize_cols(df):
    """Hilfsfunktion: mappt lower-strippte Col-Namen auf Originale."""
    mapping = {}
    for c in df.columns:
        key = str(c).strip().lower()
        mapping[key] = c
    return mapping
def maybe_apply_alt_label_equiv(series):
    import pandas as pd
    if not isinstance(series, pd.Series):
        raise TypeError(
            "maybe_apply_alt_label_equiv erwartet eine pandas.Series "
            "(z. B. df['Spaltenname'])."
        )
    norm = series.astype(str).map(_normkey)
    if norm.isin(list(ALT_LABEL_EQUIV.keys())).any():
        return series.astype(str).apply(lambda x: ALT_LABEL_EQUIV.get(_normkey(x), x))
    return series

def main():
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"Eingabedatei nicht gefunden: {INPUT_FILE}")

    # Excel einlesen
    df = pd.read_excel(INPUT_FILE, sheet_name=SHEET_NAME, dtype=str)
        # Sonderkorrektur: Schreibweise für Val-d’Oise vereinheitlichen
    df.replace({"Val-d’Oise": "Val-d'Oise"}, inplace=True)
    # Sonderkorrekturen: Griechische und Bulgarische Labels in lateinische Umschrift ändern
    greek_bulgarian_mapping = {
        "Κύπρος": "Cyprus",
        "Северна и Югоизточна България": "Severna i Yugoiztochna Balgariya",
        "Северозападен": "Severozapaden",
        "Видин": "Vidin",
        "Монтана": "Montana",
        "Враца": "Vratsa",
        "Плевен": "Pleven",
        "Ловеч": "Lovech",
        "Северен централен": "Severen tsentralen",
        "Велико Търново": "Veliko Tarnovo",
        "Габрово": "Gabrovo",
        "Русе": "Ruse",
        "Разград": "Razgrad",
        "Силистра": "Silistra",
        "Североизточен": "Severoiztochen",
        "Варна": "Varna",
        "Добрич": "Dobrich",
        "Шумен": "Shumen",
        "Търговище": "Targovishte",
        "Югоизточен": "Yugoiztochen",
        "Бургас": "Burgas",
        "Сливен": "Sliven",
        "Ямбол": "Yambol",
        "Стара Загора": "Stara Zagora",
        "Югозападна и Южна централна България": "Yugozapadna i Yuzhna tsentralna Balgariya",
        "Югозападен": "Yugozapaden",
        "София (столица)": "Sofia (stolitsa)",
        "София": "Sofia",
        "Благоевград": "Blagoevgrad",
        "Перник": "Pernik",
        "Кюстендил": "Kyustendil",
        "Южен централен": "Yuzhen tsentralen",
        "Пловдив": "Plovdiv",
        "Хасково": "Haskovo",
        "Пазарджик": "Pazardzhik",
        "Смолян": "Smolyan",
        "Кърджали": "Kardzhali",
        "Αττική": "Attiki",
        "Aττική": "Attiki",
        "Βόρειος Τομέας Αθηνών": "Voreios Tomeas Athinon",
        "Δυτικός Τομέας Αθηνών": "Dytikos Tomeas Athinon",
        "Κεντρικός Τομέας Αθηνών": "Kentrikos Tomeas Athinon",
        "Νότιος Τομέας Αθηνών": "Notios Tomeas Athinon",
        "Ανατολική Αττική": "Anatoliki Attiki",
        "Δυτική Αττική": "Dytiki Attiki",
        "Πειραιάς, Νήσοι": "Peiraias, Nisoi",
        "Νησιά Αιγαίου, Κρήτη": "Nisia Aigaiou, Kriti",
        "Βόρειο Αιγαίο": "Voreio Aigaio",
        "Λέσβος, Λήμνος": "Lesvos, Limnos",
        "Ικαρία, Σάμος": "Ikaria, Samos",
        "Χίος": "Chios",
        "Νότιο Αιγαίο": "Notio Aigaio",
        "Κάλυμνος, Κάρπαθος – Ηρωική Νήσος Κάσος, Κως, Ρόδος": "Kalymnos, Karpathos – Iroiki Nisos Kasos, Kos, Rodos",
        "Άνδρος, Θήρα, Κέα, Μήλος, Μύκονος, Νάξος, Πάρος, Σύρος, Τήνος": "Andros, Thira, Kea, Milos, Mykonos, Naxos, Paros, Syros, Tinos",
        "Κρήτη": "Kriti",
        "Ηράκλειο": "Irakleio",
        "Λασίθι": "Lasithi",
        "Ρέθυμνο": "Rethymni",
        "Χανιά": "Chania",
        "Βόρεια Ελλάδα": "Voreia Ellada",
        "Aνατολική Μακεδονία, Θράκη": "Anatoliki Makedonia, Thraki",
        "Έβρος": "Evros",
        "Ξάνθη": "Xanthi",
        "Ροδόπη": "Rodopi",
        "Δράμα": "Drama",
        "Θάσος, Καβάλα": "Thasos, Kavala",
        "Κεντρική Μακεδονία": "Kentriki Makedonia",
        "Ημαθία": "Imathia",
        "Θεσσαλονίκη": "Thessaloniki",
        "Κιλκίς": "Kilkis",
        "Πέλλα": "Pella",
        "Πιερία": "Pieria",
        "Σέρρες": "Serres",
        "Χαλκιδική": "Chalkidiki",
        "Δυτική Μακεδονία": "Dytiki Makedonia",
        "Γρεβενά, Κοζάνη": "Grevena, Kozani",
        "Καστοριά": "Kastoria",
        "Φλώρινα": "Florina",
        "Ήπειρος": "Ipeiros",
        "Άρτα, Πρέβεζα": "Arta, Preveza",
        "Θεσπρωτία": "Thesprotia",
        "Ιωάννινα": "Ioannina",
        "Κεντρική Ελλάδα": "Kentriki Ellada",
        "Θεσσαλία": "Thessalia",
        "Καρδίτσα, Τρίκαλα": "Karditsa, Trikala",
        "Λάρισα": "Larisa",
        "Μαγνησία, Σποράδες": "Magnisia, Sporades",
        "Ιόνια Νησιά": "Ionia Nisia",
        "Ζάκυνθος": "Zakynthos",
        "Κέρκυρα": "Kerkyra",
        "Ιθάκη, Κεφαλληνία": "Ithaki, Kefallinia",
        "Λευκάδα": "Lefkada",
        "Δυτική Ελλάδα": "Dytiki Ellada",
        "Αιτωλοακαρνανία": "Aitoloakarnania",
        "Αχαΐα": "Achaia",
        "Ηλεία": "Ileia",
        "Στερεά Ελλάδα": "Sterea Ellada",
        "Βοιωτία": "Voiotia",
        "Εύβοια": "Evvoia",
        "Ευρυτανία": "Evrytania",
        "Φθιώτιδα": "Fthiotida",
        "Φωκίδα": "Fokida",
        "Πελοπόννησος": "Peloponnisos",
        "Αργολίδα, Αρκαδία": "Argolida, Arkadia",
        "Κορινθία": "Korinthia",
        "Λακωνία, Μεσσηνία": "Lakonia, Messinia"
    }

    # Anwenden
    df.replace(greek_bulgarian_mapping, inplace=True)
# 1. Country Codes and labels
    # Spaltennamen normalisieren
    colmap = _normalize_cols(df)

    # Versuche, semantische Spaltennamen zu finden
    col_level = colmap.get("nuts level") or colmap.get("level")  # erwartete Spalte D
    col_label = colmap.get("nuts label") or colmap.get("label")  # erwartete Spalte C
    col_code  = colmap.get("nuts code")  or colmap.get("code")   # erwartete Spalte B

    # Falls keine semantischen Namen, via Positionen (A=0, B=1, C=2, D=3)
    if col_level is None or col_label is None or col_code is None:
        # Sicherstellen, dass mind. 4 Spalten existieren
        if df.shape[1] < 4:
            raise ValueError(
                f"Unerwartetes Format: Sheet '{SHEET_NAME}' hat nur {df.shape[1]} Spalten; "
                "erwarte mindestens 4 (A–D)."
            )
        # Positionsbasierte Zuordnung
        # B -> Code (Index 1), C -> Label (Index 2), D -> Level (Index 3)
        col_code  = df.columns[1]
        col_label = df.columns[2]
        col_level = df.columns[3]

    # --- NUTS3 filtern ---
    df_filtered = df[df[col_level].astype(str).str.strip() == "3"].copy()
    if df_filtered.empty:
        raise ValueError("Kein Eintrag mit NUTS level == 3 gefunden. Bitte Quell-Datei/Sheet prüfen.")

    # --- NUTS2-Mapping vorbereiten (Code -> Label) ---
    df_nuts2 = df[df[col_level].astype(str).str.strip() == "2"].copy()
    nuts2_map = dict(zip(df_nuts2[col_code].str.strip(), df_nuts2[col_label].str.strip()))

    # --- NUTS1-Mapping vorbereiten (Code -> Label) ---
    df_nuts1 = df[df[col_level].astype(str).str.strip() == "1"].copy()
    nuts1_map = dict(zip(df_nuts1[col_code].str.strip(), df_nuts1[col_label].str.strip()))

    # --- NUTS2-/NUTS1-Codes aus NUTS3-Code ableiten ---
    nuts3_code_series = df_filtered[col_code].str.strip()
    parent_nuts2_code = nuts3_code_series.str.slice(0, 4)  # z. B. BE345 -> BE34
    parent_nuts1_code = nuts3_code_series.str.slice(0, 3)  # z. B. BE345 -> BE3

    # --- Labels via Mapping holen ---
    parent_nuts2_label = parent_nuts2_code.map(nuts2_map)
    parent_nuts1_label = parent_nuts1_code.map(nuts1_map)

    # --- Ausgabe-DF zusammenbauen ---
    # A: NUTS 3 label | B: NUTS code | C: Corresponding NUTS2 level | D: NUTS1-Code | E: NUTS1-Label | F: NUTS2-Code
    out_df = pd.DataFrame({
        "NUTS 3 label": df_filtered[col_label].values,           # Spalte A
        "NUTS 3 code": df_filtered[col_code].values,             # Spalte B
        "Corresponding NUTS2 level": parent_nuts2_label,       # Spalte C
        "NUTS 2 Code": parent_nuts2_code,                       # Spalte D 
        "Corresponding NUTS1 level": parent_nuts1_label,       # Spalte E 
        "NUTS 1 Code": parent_nuts1_code                      # Spalte F 
    })
       # Kürzel aus NUTS3-Code ableiten (erste 2 Zeichen genügen i.d.R.)
    out_df.insert(
        0,  # Spalte A
        "Country Code",
        out_df["NUTS 3 code"].astype(str).str[:2]
    )
# 2. Unemployment Rate  
    # === Eurostat: Unemployment (NUTS2) anhängen ===
    EUROSTAT_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/06_Unemployment rate/lfst_r_lfu3rt__custom_17554786_spreadsheet.xlsx")
    EUROSTAT_SHEET = "Sheet 1"

    # Robustes Einlesen: ab Zeile 13 beginnen die Daten (-> skiprows=12)
    euro = pd.read_excel(
        EUROSTAT_FILE,
        sheet_name=EUROSTAT_SHEET,
        dtype=str,
        skiprows=12,
        usecols=[0, 1, 2],  # A: Code, B: Label, C: Wert
        header=None,        # wir benennen gleich selbst
        names=["NUTS code", "NUTS label", "value_raw"]
    )

    # Zeilen ohne Code verwerfen (leere Fußnoten/Zeilen)
    euro = euro[euro["NUTS code"].notna()].copy()
    euro["NUTS code"] = euro["NUTS code"].astype(str).str.strip()

    # Werte säubern: Eurostat hat manchmal ":" (fehlend) oder Flags ("25.3 b")
    # -> Nur die Zahl extrahieren; Dezimaltrennzeichen ggf. angleichen
    # 1) Kommas zu Punkten
    euro["value_clean"] = euro["value_raw"].astype(str).str.replace(",", ".", regex=False)
    # 2) Nur die führende Zahl (inkl. Dezimalen) extrahieren
    euro["value_num"] = (
        euro["value_clean"]
        .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
        .astype(float)
    )

    # Falls ein NUTS2-Code mehrfach vorkommt (z.B. mehrere Untergruppen),
    # aggregieren wir defensiv auf den Mittelwert (nur als fallback).
    euro_agg = (
        euro.groupby("NUTS code", as_index=False)["value_num"]
        .mean()
        .rename(columns={"value_num": "unemployment_rate"})
    )

    # Mapping von NUTS2-Code -> Arbeitslosenquote
    nuts2_to_unemp = dict(zip(euro_agg["NUTS code"], euro_agg["unemployment_rate"]))
    # --- Zusatz: auch Label -> Wert vorbereiten (braucht 'euro' und 'value_num')
    label_to_value = (
        euro.groupby("NUTS label", as_index=False)["value_num"]
        .mean()
        .set_index("NUTS label")["value_num"]
        .to_dict()
)


    # Auf Master (out_df) mappen: kleinste verfügbare Ebene ist NUTS2
    # Dein Master hat den NUTS2-Code in Spalte D unter "NUTS 2 Code"
    new_col_name = "Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019"
    out_df[new_col_name] = out_df["NUTS 2 Code"].astype(str).str.strip().map(nuts2_to_unemp)

        # Auf Master (out_df) mappen
    new_col_name = "Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019"
    out_df[new_col_name] = out_df["NUTS 2 Code"].astype(str).str.strip().map(nuts2_to_unemp)

    # ---------------------------------------------------------------
    # SONDERFÄLLE / FALLBACKS über "Corresponding NUTS2 level"
    # ---------------------------------------------------------------
    fallback_region_map = {
        "Åland": "Finland",
        "Zuid-Holland": "West-Nederland",
        "Utrecht": "West-Nederland",
    }

    corr_col = "Corresponding NUTS2 level"
    if corr_col in out_df.columns:
        corr_vals = out_df[corr_col].astype(str).str.strip()

        # Ziel-Labels (Finland / West-Nederland) bestimmen und zu Werten mappen
        targets = corr_vals.map(fallback_region_map)          # Serie mit Ziel-Labels oder NaN
        fallback_values = targets.map(label_to_value)         # Serie mit Ziel-Werten oder NaN

        # Nur dort überschreiben, wo ein definierter Sonderfall *und* ein Wert existiert
        mask = corr_vals.isin(fallback_region_map.keys()) & fallback_values.notna()
        out_df.loc[mask, new_col_name] = fallback_values.loc[mask].values
    else:
        print(f"Warnung: Spalte '{corr_col}' nicht gefunden – Sonderfälle nicht angewendet.")


    
# 3. High Carbon employment
    # === Share High Carbon Employment (landesweit) anhängen ===
    SHARE_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/01_Indicators/05_High Carbon Employment/output/Share_high_carbon_occupation.xlsx")
    SHARE_SHEET = "Eurostat_2019"
    share_col_name = "Share_Total_High_Carbon"  # Quelle: Spalte AB im Sheet

    # Einlesen (wir gehen davon aus, dass die Kopfzeile in Zeile 1 steht)
    share_df = pd.read_excel(
        SHARE_FILE,
        sheet_name=SHARE_SHEET,
        dtype=str
    )
    # Spaltennamen säubern
    share_df.columns = [str(c).strip() for c in share_df.columns]

    # Sicherstellen, dass Country Code und die Zielspalte existieren
    if "Country Code" not in share_df.columns:
        raise KeyError("In 'Share_high_carbon_occupation.xlsx' fehlt die Spalte 'Country Code'.")

    if share_col_name not in share_df.columns:
        # Falls der Name leicht abweicht, versuche robust zu finden
        candidates = [c for c in share_df.columns if c.strip().lower() == "share_total_high_carbon"]
        if not candidates:
            raise KeyError(f"In 'Share_high_carbon_occupation.xlsx' fehlt die Spalte '{share_col_name}'.")
        share_col_name = candidates[0]

    # Werte säubern -> Float
    tmp_vals = (
        share_df[share_col_name]
        .astype(str)
        .str.replace(",", ".", regex=False)
        .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
    )
    share_df["share_high_carbon_num"] = tmp_vals.astype(float)

    # Mapping Country Code -> Share
    cc_to_share = dict(zip(share_df["Country Code"].astype(str).str.strip(),
                           share_df["share_high_carbon_num"]))

    # In Master (out_df) per Country Code mappen
    target_col = "National Share High Carbon Employment 2019"

    # Spalte I ist Index 8 (0-basiert). Falls out_df weniger Spalten hätte, fällt insert automatisch ans Ende.
    insert_at = 8
    out_df.insert(
        insert_at,
        target_col,
        out_df["Country Code"].astype(str).str.strip().map(cc_to_share)
    )
    # 4. Total Gross Value Added at basic prices (NUTS3) – inkl. Fallbacks (PT: NUTS2, NUTS1)
    GVA_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/01.1_GDP Dependency/nama_10r_3gva__custom_17895898_spreadsheet.xlsx")
    GVA_SHEET = "Sheet 1"

    # Einlesen: ab Zeile 11 beginnen die Daten -> skiprows=10
    gva_df = pd.read_excel(
        GVA_FILE,
        sheet_name=GVA_SHEET,
        dtype=str,
        skiprows=10,
        usecols=[0, 1],   # A: Geo label, B: Wert
        header=None,
        names=["Geo label", "value_raw"]
    )

    # Nur Zeilen mit Geo label behalten
    gva_df = gva_df[gva_df["Geo label"].notna()].copy()

    # Werte säubern (Dezimaltrennzeichen anpassen, Zahlen extrahieren)
    gva_df["value_clean"] = gva_df["value_raw"].astype(str).str.replace(",", ".", regex=False)
    gva_df["value_num"] = (
        gva_df["value_clean"]
        .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
        .astype(float)   # <--- NEU hinzugefügt
    )

    # Mapping: Geo label → Wert
    gva_map = dict(zip(gva_df["Geo label"].astype(str).str.strip(), gva_df["value_num"]))

    # Zielsäulename im Master
    new_col_gva = "Total Gross value added at basic prices by NUTS 3 region 2019"

    # 1) Primär-Mapping über NUTS 3 label (Spalte B im Master)
    out_df[new_col_gva] = out_df["NUTS 3 label"].astype(str).str.strip().map(gva_map)

    # 2) Fallback-Matching über NUTS2-Label (Spalte C im Master) für bestimmte PT-Labels
    special_pt_geo_labels_nuts2 = {
        "Portugal",
        "Continente",
        "Norte",
        "Alto Minho",
        "Cávado",
        "Ave",
        "Área Metropolitana do Porto",
        "Alto Tâmega e Barroso",
        "Tâmega e Sousa",
        "Douro",
        "Terras de Trás-os-Montes",
        "Algarve"
    }

    mask_pt = out_df["Country Code"].astype(str).str.upper().eq("PT")
    nuts2_labels_series = out_df["Corresponding NUTS2 level"].astype(str).str.strip()
    fallback_mask_nuts2 = mask_pt & (
        out_df[new_col_gva].isna() |
        nuts2_labels_series.isin(special_pt_geo_labels_nuts2)
    )

    # Fallback via NUTS2-Label
    out_df.loc[fallback_mask_nuts2, new_col_gva] = nuts2_labels_series.loc[fallback_mask_nuts2].map(gva_map)

    # 3) Zweiter Fallback: PT-Fälle ohne NUTS2-Wert -> NUTS1-Ebene nutzen (Spalte F: "NUTS 1 Code")
    #    Betroffene NUTS3-Labels (wie von dir angegeben):
    special_pt_geo_labels_nuts1 = {
        "Região de Aveiro",
        "Região de Coimbra",
        "Região de Leiria",
        "Viseu Dão Lafões",
        "Beira Baixa",
        "Beiras e Serra da Estrela",
        "Grande Lisboa",
        "Península de Setúbal",
        "Alentejo Litoral",
        "Baixo Alentejo",
        "Alto Alentejo",
        "Alentejo Central",
        "Oeste",
        "Médio Tejo",
        "Lezíria do Tejo"
    }

    # Zeilen, die noch leer sind und deren NUTS3-Label in obiger Liste ist
    mask_need_nuts1 = mask_pt & out_df[new_col_gva].isna() & out_df["NUTS 3 label"].astype(str).str.strip().isin(special_pt_geo_labels_nuts1)

    if mask_need_nuts1.any():
        # Aus Spalte F (NUTS 1 Code) -> NUTS1-Label via nuts1_map -> GVA via gva_map
        nuts1_code_series = out_df.loc[mask_need_nuts1, "NUTS 1 Code"].astype(str).str.strip()
        # nuts1_map existiert bereits oben (Code -> Label). Für Sicherheit lower/strip nicht nötig, Codes sind normiert.
        nuts1_labels = nuts1_code_series.map(nuts1_map).astype(str).str.strip()
        out_df.loc[mask_need_nuts1, new_col_gva] = nuts1_labels.map(gva_map)

    # Final: nicht gefundene Werte kennzeichnen
    out_df[new_col_gva] = out_df[new_col_gva].fillna("not found")

    # 5. Nace B-E Gross Value Added at basic prices (NUTS3) – inkl. Fallbacks (PT: NUTS2, NUTS1)
    GVA_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/01.1_GDP Dependency/nama_10r_3gva__custom_17895898_spreadsheet.xlsx")
    GVA_SHEET = "Sheet 2"

    # Einlesen: ab Zeile 11 beginnen die Daten -> skiprows=10
    gva_df = pd.read_excel(
        GVA_FILE,
        sheet_name=GVA_SHEET,
        dtype=str,
        skiprows=10,
        usecols=[0, 1],   # A: Geo label, B: Wert
        header=None,
        names=["Geo label", "value_raw"]
    )

    # Nur Zeilen mit Geo label behalten
    gva_df = gva_df[gva_df["Geo label"].notna()].copy()

    # Werte säubern (Dezimaltrennzeichen anpassen, Zahlen extrahieren)
    gva_df["value_clean"] = gva_df["value_raw"].astype(str).str.replace(",", ".", regex=False)
    gva_df["value_num"] = (
        gva_df["value_clean"]
        .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
        .astype(float)   # <--- NEU hinzugefügt
    )

    # Mapping: Geo label → Wert
    gva_map = dict(zip(gva_df["Geo label"].astype(str).str.strip(), gva_df["value_num"]))

    # Zielsäulename im Master
    new_col_gva = "Nace B-E Gross value added at basic prices by NUTS 3 region 2019"

    # 1) Primär-Mapping über NUTS 3 label (Spalte B im Master)
    out_df[new_col_gva] = out_df["NUTS 3 label"].astype(str).str.strip().map(gva_map)

    # 2) Fallback-Matching über NUTS2-Label (Spalte C im Master) für bestimmte PT-Labels
    special_pt_geo_labels_nuts2 = {
        "Portugal",
        "Continente",
        "Norte",
        "Alto Minho",
        "Cávado",
        "Ave",
        "Área Metropolitana do Porto",
        "Alto Tâmega e Barroso",
        "Tâmega e Sousa",
        "Douro",
        "Terras de Trás-os-Montes",
        "Algarve"
    }

    mask_pt = out_df["Country Code"].astype(str).str.upper().eq("PT")
    nuts2_labels_series = out_df["Corresponding NUTS2 level"].astype(str).str.strip()
    fallback_mask_nuts2 = mask_pt & (
        out_df[new_col_gva].isna() |
        nuts2_labels_series.isin(special_pt_geo_labels_nuts2)
    )

    # Fallback via NUTS2-Label
    out_df.loc[fallback_mask_nuts2, new_col_gva] = nuts2_labels_series.loc[fallback_mask_nuts2].map(gva_map)

    # 3) Zweiter Fallback: PT-Fälle ohne NUTS2-Wert -> NUTS1-Ebene nutzen (Spalte F: "NUTS 1 Code")
    #    Betroffene NUTS3-Labels (wie von dir angegeben):
    special_pt_geo_labels_nuts1 = {
        "Região de Aveiro",
        "Região de Coimbra",
        "Região de Leiria",
        "Viseu Dão Lafões",
        "Beira Baixa",
        "Beiras e Serra da Estrela",
        "Grande Lisboa",
        "Península de Setúbal",
        "Alentejo Litoral",
        "Baixo Alentejo",
        "Alto Alentejo",
        "Alentejo Central",
        "Oeste",
        "Médio Tejo",
        "Lezíria do Tejo"
    }

    # Zeilen, die noch leer sind und deren NUTS3-Label in obiger Liste ist
    mask_need_nuts1 = mask_pt & out_df[new_col_gva].isna() & out_df["NUTS 3 label"].astype(str).str.strip().isin(special_pt_geo_labels_nuts1)

    if mask_need_nuts1.any():
        # Aus Spalte F (NUTS 1 Code) -> NUTS1-Label via nuts1_map -> GVA via gva_map
        nuts1_code_series = out_df.loc[mask_need_nuts1, "NUTS 1 Code"].astype(str).str.strip()
        # nuts1_map existiert bereits oben (Code -> Label). Für Sicherheit lower/strip nicht nötig, Codes sind normiert.
        nuts1_labels = nuts1_code_series.map(nuts1_map).astype(str).str.strip()
        out_df.loc[mask_need_nuts1, new_col_gva] = nuts1_labels.map(gva_map)

    # Final: nicht gefundene Werte kennzeichnen
    out_df[new_col_gva] = out_df[new_col_gva].fillna("not found")

            ######### 5b. Nace C Gross Value Added at basic prices (NUTS3) – robustes Mapping + Fallbacks
    GVA_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/01.1_GDP Dependency/nama_10r_3gva__custom_17895898_spreadsheet.xlsx")
    GVA_SHEET = "Sheet 3"  # NACE C

    # Einlesen: ab Zeile 11 -> skiprows=10
    gva_c_df = pd.read_excel(
        GVA_FILE,
        sheet_name=GVA_SHEET,
        dtype=str,
        skiprows=10,
        usecols=[0, 1],   # A: Geo label, B: Wert
        header=None,
        names=["Geo label", "value_raw"]
    )

    # Nur Zeilen mit Geo label behalten
    gva_c_df = gva_c_df[gva_c_df["Geo label"].notna()].copy()

    # Werte säubern -> Float
    gva_c_df["value_num"] = (
        gva_c_df["value_raw"].astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
    )

    # ---- Normalisierung für zuverlässiges Matching (Jura & Co.) ----
    import unicodedata, re
    def _normlabel(s: str) -> str:
        s = "" if pd.isna(s) else str(s)
        s = unicodedata.normalize("NFKD", s)
        s = "".join(ch for ch in s if not unicodedata.combining(ch))
        s = re.sub(r"\s+", " ", s).strip().lower()
        return s

    # Quelle (Eurostat Sheet 3) normalisieren + Dubletten mitteln
    gva_c_df["__label_norm__"] = gva_c_df["Geo label"].apply(_normlabel)
    gva_c_agg = gva_c_df.groupby("__label_norm__", as_index=False)["value_num"].mean()
    gva_c_map = dict(zip(gva_c_agg["__label_norm__"], gva_c_agg["value_num"]))

    # Zielspaltenname
    new_col_gva_c = "Nace C Gross value added at basic prices by NUTS 3 region 2019"

    # 1) Primär-Mapping: NUTS3-Label normalisieren und mappen
    nuts3_labels_norm = out_df["NUTS 3 label"].astype(str).apply(_normlabel)
    out_df[new_col_gva_c] = nuts3_labels_norm.map(gva_c_map)

    # 2) Fallback-Matching über NUTS2-Label (für bestimmte PT-Labels)
    special_pt_geo_labels_nuts2 = {
        "Portugal", "Continente", "Norte", "Alto Minho", "Cávado", "Ave",
        "Área Metropolitana do Porto", "Alto Tâmega e Barroso", "Tâmega e Sousa",
        "Douro", "Terras de Trás-os-Montes", "Algarve"
    }
    mask_pt = out_df["Country Code"].astype(str).str.upper().eq("PT")
    nuts2_labels_series = out_df["Corresponding NUTS2 level"].astype(str).str.strip()
    fallback_mask_nuts2 = mask_pt & (
        out_df[new_col_gva_c].isna() |
        nuts2_labels_series.isin(special_pt_geo_labels_nuts2)
    )
    out_df.loc[fallback_mask_nuts2, new_col_gva_c] = (
        nuts2_labels_series.loc[fallback_mask_nuts2].apply(_normlabel).map(gva_c_map)
    )

    # 3) Zweiter Fallback: PT-Fälle ohne NUTS2-Wert -> NUTS1-Ebene nutzen
    special_pt_geo_labels_nuts1 = {
        "Região de Aveiro", "Região de Coimbra", "Região de Leiria", "Viseu Dão Lafões",
        "Beira Baixa", "Beiras e Serra da Estrela", "Grande Lisboa", "Península de Setúbal",
        "Alentejo Litoral", "Baixo Alentejo", "Alto Alentejo", "Alentejo Central",
        "Oeste", "Médio Tejo", "Lezíria do Tejo"
    }
    mask_need_nuts1 = mask_pt & out_df[new_col_gva_c].isna() & \
                    out_df["NUTS 3 label"].astype(str).str.strip().isin(special_pt_geo_labels_nuts1)

    if mask_need_nuts1.any():
        nuts1_code_series = out_df.loc[mask_need_nuts1, "NUTS 1 Code"].astype(str).str.strip()
        nuts1_labels = nuts1_code_series.map(nuts1_map).astype(str).str.strip()
        out_df.loc[mask_need_nuts1, new_col_gva_c] = (
            nuts1_labels.apply(_normlabel).map(gva_c_map)
        )

    # Final: fehlende Werte kennzeichnen (kannst du weglassen, wenn du lieber NaN behältst)
    out_df[new_col_gva_c] = out_df[new_col_gva_c].fillna("not found")


    # 6. Anteil Carbon Intensive GVA berechnen
    out_df["Share Carbon Intense Gross value added at basic prices by NUTS 3 region 2019"] = (
    out_df["Nace B-E Gross value added at basic prices by NUTS 3 region 2019"]
    / out_df["Total Gross value added at basic prices by NUTS 3 region 2019"]
    )

        # 6b) Anteil Carbon Intensive GVA OHNE Manufacturing berechnen
    col_be  = "Nace B-E Gross value added at basic prices by NUTS 3 region 2019"
    col_c   = "Nace C Gross value added at basic prices by NUTS 3 region 2019"
    col_tot = "Total Gross value added at basic prices by NUTS 3 region 2019"
    col_out = "Share Carbon Intense Gross value added without Manufacturing at basic prices by NUTS 3 region 2019"

    # Robust: alles numerisch machen (Strings wie "not found" -> NaN)
    for c in (col_be, col_c, col_tot):
        out_df[c] = pd.to_numeric(out_df[c], errors="coerce")

    # Zähler: B-E minus C
    num = out_df[col_be] - out_df[col_c]

    # Optional: negative Differenzen als NaN (hinweis auf Daten-/Matchingproblem)
    num = num.mask(num < 0)

    # Nenner: Total (0 vermeiden)
    den = out_df[col_tot].replace(0, pd.NA)

    # Anteil berechnen
    out_df[col_out] = num / den

    # Optional (nur wenn du garantierte 0..1 willst; sonst weglassen, um Ausreißer zu sehen):
    # out_df[col_out] = out_df[col_out].clip(lower=0, upper=1)

        # === Country Name zuordnen (ohne frühere Logik zu beeinflussen) ===
    country_name_map = {
        "AT": "Austria",
        "BE": "Belgium",
        "BG": "Bulgaria",
        "HR": "Croatia",
        "CY": "Cyprus",
        "CZ": "Czechia",
        "DK": "Denmark",
        "EE": "Estonia",
        "FI": "Finland",
        "FR": "France",
        "DE": "Germany",
        "EL": "Greece",          # EU nutzt EL
        "HU": "Hungary",
        "IS": "Iceland",
        "IE": "Ireland",
        "IT": "Italy",
        "LV": "Latvia",
        "LT": "Lithuania",
        "LU": "Luxembourg",
        "MT": "Malta",
        "ME": "Montenegro",
        "NL": "Netherlands",
        "MK": "North Macedonia",
        "NO": "Norway",
        "PL": "Poland",
        "PT": "Portugal",
        "RO": "Romania",
        "RS": "Serbia",
        "SK": "Slovakia",
        "SI": "Slovenia",
        "ES": "Spain",
        "SE": "Sweden",
        "CH": "Switzerland",
        "TR": "Türkiye",
        "UK": "United Kingdom",
        # Aggregate (falls jemals auftauchen sollten)
        "EA20": "Euro area - 20 countries (from 2023)",
        "EU27_2020": "European Union - 27 countries (from 2020)",
        # ggf. Balkan
        "BA": "Bosnia and Herzegovina",
    }

    # Spalte hinzufügen (erstmal am Ende, damit vorherige Index-Operationen stabil bleiben)
    out_df["Country Name"] = out_df["Country Code"].astype(str).map(country_name_map).fillna("Unknown")

    # Country Name direkt hinter Country Code positionieren (nur für die Ausgabe)
    cols = list(out_df.columns)
    if "Country Name" in cols and "Country Code" in cols:
        cols.remove("Country Name")
        insert_pos = cols.index("Country Code") + 1
        cols.insert(insert_pos, "Country Name")
        out_df = out_df[cols]
    
        # ======= Eurostat: Exports Economic Dependency (ds-059327) =======
    EURO_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/02_Exports Economic Dependency/ds-059327__custom_17498991_spreadsheet.xlsx")
    EU_SHEET = "Sheet 1"     # anpassen, falls anders
    EU_VALUE_COL_INDEX = 1   # 0-basiert: 0=A (Country), 1=B (Wert). Falls der Wert woanders steht, hier die Indexzahl ändern.
    new_col_name = "National Exports 2019 € Coal and lignite"

    if not EURO_FILE.exists():
        raise FileNotFoundError(f"Eurostat-Datei nicht gefunden: {EURO_FILE}")

    # Ab Zeile 13 beginnen die Daten -> skiprows=12. Wir lesen Spalte A (Country) + die gewünschte Wertespalte.
    # usecols gibt die Spaltenindizes an; wir bauen sie dynamisch aus dem Index.
    usecols = [0, EU_VALUE_COL_INDEX]
    eu_raw = pd.read_excel(
        EURO_FILE,
        sheet_name=EU_SHEET,
        dtype=str,
        skiprows=12,
        header=None
    )

    # Safety: falls die Datei weniger Spalten hat als erwartet
    if EU_VALUE_COL_INDEX >= eu_raw.shape[1]:
        raise IndexError(
            f"Die angegebene Wertespalte Index={EU_VALUE_COL_INDEX} existiert nicht. "
            f"Datei hat nur {eu_raw.shape[1]} Spalten (0-basiert)."
        )

    # Nur Country (A) + gewünschte Wertespalte nehmen
    eu = eu_raw.iloc[:, usecols].copy()
    eu.columns = ["__country_raw__", "__value_raw__"]

    # Leerzeilen entfernen
    eu = eu[eu["__country_raw__"].notna()].copy()
    eu["__country_raw__"] = eu["__country_raw__"].astype(str).str.strip()

    # Werte säubern: ":" -> NaN, Komma als Dezimalpunkt zulassen, nur Zahl extrahieren
    eu["__value_num__"] = (
        eu["__value_raw__"].astype(str)
        .str.replace(",", ".", regex=False)
        .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
        .astype(float)
    )

    # --- Länderbezeichnungen aus Eurostat -> Master-"Country Name" normalisieren ---
    eurostat_to_master_country_map = {
        "Austria": "Austria",
        "Belgium (incl. Luxembourg 'LU' -> 1998)": "Belgium",
        "Bulgaria": "Bulgaria",
        "Croatia": "Croatia",
        "Cyprus": "Cyprus",
        "Czechia": "Czechia",
        "Denmark": "Denmark",
        "Estonia": "Estonia",
        "Finland": "Finland",
        "France (incl. Saint Barthélemy 'BL' -> 2012; incl. French Guiana 'GF', Guadeloupe 'GP', Martinique 'MQ', Réunion 'RE' from 1997; incl. Mayotte 'YT' from 2014)": "France",
        "Germany (incl. German Democratic Republic 'DD' from 1991)": "Germany",
        "Greece": "Greece",
        "Hungary": "Hungary",
        "Iceland": "Iceland",
        "Ireland (Eire)": "Ireland",
        "Italy (incl. San Marino 'SM' -> 1993)": "Italy",
        "Latvia": "Latvia",
        "Lithuania": "Lithuania",
        "Luxembourg": "Luxembourg",
        "Malta": "Malta",
        "Montenegro": "Montenegro",
        "Netherlands": "Netherlands",
        "North Macedonia": "North Macedonia",
        "Norway": "Norway",
        "Poland": "Poland",
        "Portugal": "Portugal",
        "Romania": "Romania",
        "Serbia": "Serbia",
        "Slovakia": "Slovakia",
        "Slovenia": "Slovenia",
        "Spain (incl. Canary Islands 'XB' from 1997)": "Spain",
        "Sweden": "Sweden",
        "Switzerland": "Switzerland",
        "Türkiye": "Türkiye",
        "United Kingdom": "United Kingdom",
        "Euro area - 20 countries (from 2023)": "Euro area - 20 countries (from 2023)",
        "European Union - 27 countries (from 2020)": "European Union - 27 countries (from 2020)",
        "Bosnia and Herzegovina": "Bosnia and Herzegovina",
    }

    def normalize_eurostat_country(series):
        s = series.astype(str).str.strip()
        # 1) Exakte Ersetzung
        s = s.replace(eurostat_to_master_country_map)
        # 2) Fallback: Klammerzusätze am Ende entfernen, falls noch nicht gemappt
        s_simple = s.str.replace(r"\s*\(.*\)$", "", regex=True).str.strip()
        s = s.where(s.isin(out_df["Country Name"].unique()), s_simple)
        return s

    eu["__country_norm__"] = normalize_eurostat_country(eu["__country_raw__"])

    # Mapping Country Name -> Wert
    cn_to_val = dict(zip(eu["__country_norm__"], eu["__value_num__"]))

    # Neue Spalte ins Master mappen (ohne Spaltenreihenfolge früher im Code zu beeinflussen)
    out_df[new_col_name] = out_df["Country Name"].map(cn_to_val)


        # ======= Eurostat: Exports Economic Dependency – weitere Sheets (2–11) =======
    EURO_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/02_Exports Economic Dependency/NEW_ds-059327__custom_18760724_spreadsheet.xlsx")
    EU_VALUE_COL_INDEX = 1   # 0=A (Country), 1=B (Wert)
    EU_SHEETS_AND_COLUMNS = [
        ("Sheet 1",  "National Exports 2019 € Coal and lignite"),
        ("Sheet 2",  "National Exports 2019 € Crude petroleum and natural gas"),
        ("Sheet 4",  "National Exports 2019 € Non-ferrous metal ores"),
        ("Sheet 5",  "National Exports 2019 € Coke and refined petroleum products"),
        ("Sheet 6",  "National Exports 2019 € Fertilisers and nitrogen compounds"),
        ("Sheet 7",  "National Exports 2019 € Cement, lime and plaster"),
        ("Sheet 8",  "National Exports 2019 € Basic iron and steel and ferro-alloys"),
        ("Sheet 9",  "National Exports 2019 € Tubes, pipes, hollow profiles and related fittings, of steel"),
        ("Sheet 10", "National Exports 2019 € Other products of the first processing of steel"),
        ("Sheet 11", "National Exports 2019 € Aluminium"),
        ("Sheet 12", "National Exports 2019 € Fabricated metal products, except machinery and equipment"),
        ("Sheet 13", "National Exports 2019 € Electricity, gas, steam and air conditioning"),
        ("Sheet 14", "National Exports 2019 € Total"),
    ]

    if not EURO_FILE.exists():
        raise FileNotFoundError(f"Eurostat-Datei nicht gefunden: {EURO_FILE}")

    for EU_SHEET, new_col_name in EU_SHEETS_AND_COLUMNS:
        # Ab Zeile 13 beginnen die Daten -> skiprows=12, keine Header
        eu_raw = pd.read_excel(
            EURO_FILE,
            sheet_name=EU_SHEET,
            dtype=str,
            skiprows=12,
            header=None
        )

        # Safety: mind. zwei Spalten erwartet (A=Country, B=Wert)
        if EU_VALUE_COL_INDEX >= eu_raw.shape[1]:
            raise IndexError(
                f"[{EU_SHEET}] Erwartete Wertespalte Index={EU_VALUE_COL_INDEX} existiert nicht. "
                f"Gefundene Spalten: {eu_raw.shape[1]} (0-basiert)."
            )

        # Country (A) + Wertespalte (B) extrahieren
        eu = eu_raw.iloc[:, [0, EU_VALUE_COL_INDEX]].copy()
        eu.columns = ["__country_raw__", "__value_raw__"]

        # Leere Länderzeilen verwerfen
        eu = eu[eu["__country_raw__"].notna()].copy()
        eu["__country_raw__"] = eu["__country_raw__"].astype(str).str.strip()

        # Werte säubern: ":" -> NaN, Komma als Dezimalpunkt, nur Zahl extrahieren
        eu["__value_num__"] = (
            eu["__value_raw__"].astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
        )

        # Länderbezeichnungen normalisieren (Eurostat -> Master "Country Name")
        # nutzt die bereits definierte Funktion normalize_eurostat_country(...)
        eu["__country_norm__"] = normalize_eurostat_country(eu["__country_raw__"])

        # Mapping: Country Name -> Wert
        cn_to_val = dict(zip(eu["__country_norm__"], eu["__value_num__"]))

        # Neue Spalte ins Master mappen (ohne frühere Spalten-Order zu stören)
        out_df[new_col_name] = out_df["Country Name"].map(cn_to_val)

        # === National Exports 2019 € High Carbon products (Summe) ===
    # Zielspalten laut Anforderung (wir tolerieren 1 Schreibvariante für "Other mining and quarrying products")
    wanted_cols = [
        "National Exports 2019 € Coal and lignite",
        "National Exports 2019 € Crude petroleum and natural gas",
        "National Exports 2019 € Non-ferrous metal ores",
        "National Exports 2019 € Coke and refined petroleum products",   # bevorzugte Schreibweise
        "National Exports 2019 € Fertilisers and nitrogen compounds",
        "National Exports 2019 € Cement, lime and plaster",
        "National Exports 2019 € Basic iron and steel and ferro-alloys",
        "National Exports 2019 € Tubes, pipes, hollow profiles and related fittings, of steel",
        "National Exports 2019 € Other products of the first processing of steel",
        "National Exports 2019 € Aluminium",
        "National Exports 2019 € Fabricated metal products, except machinery and equipment",
        "National Exports 2019 € Electricity, gas, steam and air conditioning",
    ]

    cols_to_sum = []
    for c in wanted_cols:
        c_actual = c
        if c not in out_df.columns:
            # Prüfe auf Alias (Groß-/Kleinschreibung von "Products")
            alias = alias_map.get(c)
            if alias and alias in out_df.columns:
                c_actual = alias
            else:
                # Spalte fehlt → überspringen
                continue
        cols_to_sum.append(c_actual)

    # Sicherstellen, dass die beteiligten Spalten numerisch sind
    for c in cols_to_sum:
        out_df[c] = (
            pd.to_numeric(
                out_df[c]
                .astype(str)
                .str.replace(",", ".", regex=False)
                .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False),
                errors="coerce"
            )
        )

    # Neue Summenspalte
    out_df["National Exports 2019 € Sum High Carbon products"] = out_df[cols_to_sum].sum(axis=1, min_count=1)


         # === Anteil High-Carbon Exporte an Total (Dezimalzahl 0–1) berechnen und Detailspalten löschen ===

    col_sum_hc   = "National Exports 2019 € Sum High Carbon products"
    col_total    = "National Exports 2019 € Total"
    col_share    = "National Exports 2019 € Share High Carbon products"

    # Helper: Strings -> Float
    def _to_float(series):
        return pd.to_numeric(
            series.astype(str)
                  .str.replace(",", ".", regex=False)
                  .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False),
            errors="coerce"
        )

    if col_sum_hc not in out_df.columns:
        raise KeyError(f"Erwartete Spalte fehlt: {col_sum_hc}")
    if col_total not in out_df.columns:
        raise KeyError(f"Erwartete Spalte fehlt: {col_total}")

    sum_hc = _to_float(out_df[col_sum_hc])
    total  = _to_float(out_df[col_total])

    # Anteil als Dezimalzahl (0–1)
    out_df[col_share] = sum_hc / total

    # Detailspalten der High-Carbon-Warengruppen entfernen
    detail_cols = [
        "National Exports 2019 € Coal and lignite",
        "National Exports 2019 € Crude petroleum and natural gas",
        "National Exports 2019 € Non-ferrous metal ores",
        "National Exports 2019 € Coke and refined petroleum products",   # bevorzugte Schreibweise
        "National Exports 2019 € Fertilisers and nitrogen compounds",
        "National Exports 2019 € Cement, lime and plaster",
        "National Exports 2019 € Basic iron and steel and ferro-alloys",
        "National Exports 2019 € Tubes, pipes, hollow profiles and related fittings, of steel",
        "National Exports 2019 € Other products of the first processing of steel",
        "National Exports 2019 € Aluminium",
        "National Exports 2019 € Fabricated metal products, except machinery and equipment",
        "National Exports 2019 € Electricity, gas, steam and air conditioning",
    ]
    
    cols_to_drop = []
    for c in detail_cols:
        if c in out_df.columns:
            cols_to_drop.append(c)
        else:
            alias = alias_map.get(c)
            if alias and alias in out_df.columns:
                cols_to_drop.append(alias)

    if cols_to_drop:
        out_df.drop(columns=cols_to_drop, inplace=True, errors="ignore")
    
        # ======= Eurostat: National Energy Mix 2019 (nrg_bal_c) – Sheets 1–8 =======
    ENERGY_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/03_Energy Mix/Energy mixnrg_bal_c__custom_17498043_spreadsheet.xlsx")

    # Mapping: Sheet -> Zielspaltenname in Master
    ENERGY_SHEETS = [
        ("Sheet 1", "National Energy Mix 2019 Total"),
        ("Sheet 2", "National Energy Mix 2019 Solid fossil fuels"),
        ("Sheet 3", "National Energy Mix 2019 Manufactured gases"),
        ("Sheet 4", "National Energy Mix 2019 Peat and peat products"),
        ("Sheet 5", "National Energy Mix 2019 Oil Shale and oil sands"),
        ("Sheet 6", "National Energy Mix 2019 Natural Gas"),
        ("Sheet 7", "National Energy Mix 2019 Oil and petroleum products (excluding biofuel portion)"),
        ("Sheet 8", "National Energy Mix 2019 Industrial waste (non-renewable)"),
    ]

    if not ENERGY_FILE.exists():
        raise FileNotFoundError(f"Energy-Mix-Datei nicht gefunden: {ENERGY_FILE}")

    # Helper, falls oben (bei den Exporten) normalize_eurostat_country nicht verfügbar wäre
    if 'normalize_eurostat_country' not in locals():
        eurostat_to_master_country_map_energy = {
            "Austria": "Austria",
            "Belgium (incl. Luxembourg 'LU' -> 1998)": "Belgium",
            "Bulgaria": "Bulgaria",
            "Croatia": "Croatia",
            "Cyprus": "Cyprus",
            "Czechia": "Czechia",
            "Denmark": "Denmark",
            "Estonia": "Estonia",
            "Finland": "Finland",
            "France (incl. Saint Barthélemy 'BL' -> 2012; incl. French Guiana 'GF', Guadeloupe 'GP', Martinique 'MQ', Réunion 'RE' from 1997; incl. Mayotte 'YT' from 2014)": "France",
            "Germany (incl. German Democratic Republic 'DD' from 1991)": "Germany",
            "Greece": "Greece",
            "Hungary": "Hungary",
            "Iceland": "Iceland",
            "Ireland (Eire)": "Ireland",
            "Italy (incl. San Marino 'SM' -> 1993)": "Italy",
            "Latvia": "Latvia",
            "Lithuania": "Lithuania",
            "Luxembourg": "Luxembourg",
            "Malta": "Malta",
            "Montenegro": "Montenegro",
            "Netherlands": "Netherlands",
            "North Macedonia": "North Macedonia",
            "Norway": "Norway",
            "Poland": "Poland",
            "Portugal": "Portugal",
            "Romania": "Romania",
            "Serbia": "Serbia",
            "Slovakia": "Slovakia",
            "Slovenia": "Slovenia",
            "Spain (incl. Canary Islands 'XB' from 1997)": "Spain",
            "Sweden": "Sweden",
            "Switzerland": "Switzerland",
            "Türkiye": "Türkiye",
            "United Kingdom": "United Kingdom",
            "Euro area - 20 countries (from 2023)": "Euro area - 20 countries (from 2023)",
            "European Union - 27 countries (from 2020)": "European Union - 27 countries (from 2020)",
            "Bosnia and Herzegovina": "Bosnia and Herzegovina",
        }
        def normalize_eurostat_country(series):
            s = series.astype(str).str.strip()
            s = s.replace(eurostat_to_master_country_map_energy)
            s_simple = s.str.replace(r"\s*\(.*\)$", "", regex=True).str.strip()
            return s.where(s.isin(out_df["Country Name"].unique()), s_simple)

    # Für jede gewünschte Tabelle: Spalte A (Geo label) + Spalte B (Wert) ab Zeile 12
    for sheet_name, target_col in ENERGY_SHEETS:
        # Ab Zeile 12 beginnen → skiprows=11 (1-basiert)
        em_raw = pd.read_excel(
            ENERGY_FILE,
            sheet_name=sheet_name,
            dtype=str,
            skiprows=11,
            header=None
        )

        # Safety: mind. 2 Spalten (A=Geo label, B=Wert)
        if em_raw.shape[1] < 2:
            raise ValueError(f"[{sheet_name}] Erwartet mind. 2 Spalten (Geo label, Wert), gefunden: {em_raw.shape[1]}")

        em = em_raw.iloc[:, [0, 1]].copy()
        em.columns = ["__geo__", "__val__"]

        # Leere Geo-Zeilen entfernen
        em = em[em["__geo__"].notna()].copy()
        em["__geo__"] = em["__geo__"].astype(str).str.strip()

        # Werte säubern (":" → NaN, Komma zulassen, nur Zahl extrahieren)
        em["__val_num__"] = (
            em["__val__"].astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
        )

        # Geo label (Ländername) an Master "Country Name" anpassen
        em["__country_norm__"] = normalize_eurostat_country(em["__geo__"])

        # Mapping Country Name -> Wert
        cn_to_val = dict(zip(em["__country_norm__"], em["__val_num__"]))

        # Neue Spalte in Master (Match auf Spalte B der Excel → 'Country Name' im DataFrame)
        out_df[target_col] = out_df["Country Name"].map(cn_to_val)

        

        # === National Energy Mix 2019 High Carbon (Summe aus Sheets 2–8) ===
    hc_cols = [
        "National Energy Mix 2019 Solid fossil fuels",
        "National Energy Mix 2019 Manufactured gases",
        "National Energy Mix 2019 Peat and peat products",
        "National Energy Mix 2019 Oil Shale and oil sands",
        "National Energy Mix 2019 Natural Gas",
        "National Energy Mix 2019 Oil and petroleum products (excluding biofuel portion)",
        "National Energy Mix 2019 Industrial waste (non-renewable)",
    ]

    # Numerik sicherstellen (robust gegen Kommas/Flags)
    for c in hc_cols:
        if c in out_df.columns:
            out_df[c] = pd.to_numeric(
                out_df[c]
                    .astype(str)
                    .str.replace(",", ".", regex=False)
                    .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False),
                errors="coerce"
            )

    # Zeilenweise Summe (ignoriere fehlende; min_count=1 verhindert 0 bei komplett fehlend)
    present_cols = [c for c in hc_cols if c in out_df.columns]
    out_df["National Energy Mix 2019 High Carbon"] = out_df[present_cols].sum(axis=1, min_count=1)
        # === National Energy Mix 2019 High Carbon (Summe aus Sheets 2–8) ===
    hc_cols = [
        "National Energy Mix 2019 Solid fossil fuels",
        "National Energy Mix 2019 Manufactured gases",
        "National Energy Mix 2019 Peat and peat products",
        "National Energy Mix 2019 Oil Shale and oil sands",
        "National Energy Mix 2019 Natural Gas",
        "National Energy Mix 2019 Oil and petroleum products (excluding biofuel portion)",
        "National Energy Mix 2019 Industrial waste (non-renewable)",
    ]

    # Numerik sicherstellen
    for c in hc_cols:
        if c in out_df.columns:
            out_df[c] = pd.to_numeric(
                out_df[c]
                    .astype(str)
                    .str.replace(",", ".", regex=False)
                    .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False),
                errors="coerce"
            )

    # High Carbon Summe
    present_cols = [c for c in hc_cols if c in out_df.columns]
    out_df["National Energy Mix 2019 High Carbon"] = out_df[present_cols].sum(axis=1, min_count=1)

    # Anteil High Carbon am Total
    col_hc    = "National Energy Mix 2019 High Carbon"
    col_total = "National Energy Mix 2019 Total"
    col_share = "National Energy Mix 2019 Share High Carbon"

    out_df[col_total] = pd.to_numeric(out_df[col_total], errors="coerce")
    out_df[col_share] = out_df[col_hc] / out_df[col_total]

    # Detailspalten löschen
    out_df.drop(columns=present_cols, inplace=True, errors="ignore")

    # Ausgabeverzeichnis sicherstellen
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        
        # ======= Eurostat: Share low educational attainment (ISCED 0–2), 2019, NUTS 2 =======
    EDU_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/07_Educational level/edat_lfse_04__custom_17559838_spreadsheet.xlsx")
    EDU_SHEET = "Sheet 1"  # Annahme: Daten stehen auf "Sheet 1"

    target_col_edu = "Share low educational attainment, level 0-2, 2019, NUTS 2"

    if not EDU_FILE.exists():
        raise FileNotFoundError(f"Bildungs-Datei nicht gefunden: {EDU_FILE}")

    # Ab Zeile 13 beginnen die Daten -> skiprows=12; Spalte A (NUTS2-Label), Spalte B (Wert)
    edu_raw = pd.read_excel(
        EDU_FILE,
        sheet_name=EDU_SHEET,
        dtype=str,
        skiprows=12,
        header=None,
        usecols=[0, 1]
    )
    edu_raw.columns = ["NUTS2_label_raw", "value_raw"]

    # Nur Zeilen mit Label behalten
    edu = edu_raw[edu_raw["NUTS2_label_raw"].notna()].copy()
    edu["NUTS2_label"] = edu["NUTS2_label_raw"].astype(str).str.strip()
    # Nur für diese Spalte: Eurostat-Varianten -> Master-Schreibweisen
    label_fix_map = {
        "Ile de France": "Ile-de-France",
        "Dytiki Elláda": "Dytiki Ellada",
        "Sterea Elláda": "Sterea Ellada",
    }
    edu["NUTS2_label"] = edu["NUTS2_label"].replace(label_fix_map, regex=False)

    # Werte säubern:
    # - Eurostat nutzt gelegentlich ":" für fehlend und Komma als Dezimaltrennzeichen
    # - Prozent in Dezimalzahl umwandeln (z. B. 34,5 -> 0.345)
    edu["value_num_pct"] = (
        edu["value_raw"].astype(str)
        .str.replace(",", ".", regex=False)
        .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
        .astype(float)
    )
    edu["value_decimal"] = edu["value_num_pct"] / 100.0

    # Falls dasselbe NUTS2-Label mehrfach vorkommt (Unterkategorien), gemittelt aggregieren
    edu_agg = (
        edu.groupby("NUTS2_label", as_index=False)["value_decimal"]
           .mean()
    )

    # Mapping: NUTS2-Label -> Dezimalwert
    nuts2label_to_val = dict(zip(edu_agg["NUTS2_label"], edu_agg["value_decimal"]))

    # Master-Match über Spalte "Corresponding NUTS2 level" (Labels)
    out_df[target_col_edu] = (
        out_df["Corresponding NUTS2 level"].astype(str).str.strip().map(nuts2label_to_val)
    )
        # ======= Eurostat: Share of the Population aged 50–64 (2019, NUTS 2) =======
    AGE_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/08_Age Workforce/demo_r_pjanind2__custom_17585546_spreadsheet.xlsx")
    AGE_SHEET = "Sheet 3"
    target_col_age = "Share of the Population aged 50 to 64, 2019, NUTS 2"

    if not AGE_FILE.exists():
        raise FileNotFoundError(f"Age-Workforce-Datei nicht gefunden: {AGE_FILE}")

    # Ab Zeile 11 -> skiprows=10; Spalte A (NUTS2-Code) & C (Wert)
    age_raw = pd.read_excel(
        AGE_FILE,
        sheet_name=AGE_SHEET,
        dtype=str,
        skiprows=10,
        header=None,
        usecols=[0, 2]  # A und C
    )
    age_raw.columns = ["NUTS2_code_raw", "value_raw"]

    # Nur Zeilen mit NUTS2-Code behalten
    age = age_raw[age_raw["NUTS2_code_raw"].notna()].copy()
    age["NUTS2_code"] = age["NUTS2_code_raw"].astype(str).str.strip().str.upper()

    # Werte bereinigen und Prozent -> Dezimal
    age["value_num_pct"] = (
        age["value_raw"].astype(str)
        .str.replace(",", ".", regex=False)
        .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
        .astype(float)
    )
    age["value_decimal"] = age["value_num_pct"] / 100.0

    # Doppelte NUTS2-Codes (falls vorhanden) mitteln
    age_agg = age.groupby("NUTS2_code", as_index=False)["value_decimal"].mean()

    # Mapping NUTS2-Code -> Dezimalwert
    nuts2_to_age = dict(zip(age_agg["NUTS2_code"], age_agg["value_decimal"]))

    # Master: robuste Ermittlung der NUTS-2-Code-Spalte (Groß/Kleinschreibung egal)
    nuts2_code_col = None
    for c in out_df.columns:
        if str(c).strip().lower() == "nuts 2 code":
            nuts2_code_col = c
            break
    if nuts2_code_col is None:
        raise KeyError("Spalte 'NUTS 2 Code' in der Master-Tabelle nicht gefunden.")

    # Map auf Master
    out_df[target_col_age] = (
        out_df[nuts2_code_col].astype(str).str.strip().str.upper().map(nuts2_to_age)
    )
        # ======= Robuster Fallback: NUTS2 -> NUTS1 (direkt über NUTS 1 Code bzw. Code-Slicing) =======
    # Problematische NUTS2-Codes (ohne Wert in Sheet 3), sollen auf NUTS1 aggregiert werden
    fallback_nuts2 = {"PT19", "PT1A", "PT1B", "PT1C", "PT1D", "NL35", "NL36"}

    # Mapping Code -> Wert aus der Age-Tabelle (enthält i. d. R. auch NUTS1-Codes)
    code_to_age_val = dict(zip(age_agg["NUTS2_code"].str.upper(), age_agg["value_decimal"]))

    # Spalten robust finden
    nuts2_code_col = next((c for c in out_df.columns if str(c).strip().lower() == "nuts 2 code"), None)
    if nuts2_code_col is None:
        raise KeyError("Spalte 'NUTS 2 Code' in der Master-Tabelle nicht gefunden (für Fallback).")
    nuts1_code_col = next((c for c in out_df.columns if str(c).strip().lower() == "nuts 1 code"), None)

    # Zeilen, die den Fallback brauchen (explizite Liste) und wo noch kein Wert gesetzt ist
    mask_fb = out_df[nuts2_code_col].astype(str).str.strip().str.upper().isin(fallback_nuts2)
    if target_col_age in out_df.columns:
        mask_fb = mask_fb & out_df[target_col_age].isna()

    if mask_fb.any():
        # NUTS1-Code ermitteln:
        # 1) Wenn 'NUTS 1 Code' existiert, nutze ihn (sauberste Lösung)
        # 2) Sonst: aus NUTS2-Code die ersten 3 Zeichen schneiden (z. B. PT19 -> PT1, NL36 -> NL3)
        if nuts1_code_col is not None:
            nuts1_codes = out_df.loc[mask_fb, nuts1_code_col].astype(str).str.strip().str.upper()
        else:
            nuts1_codes = out_df.loc[mask_fb, nuts2_code_col].astype(str).str.strip().str.upper().str[:3]

        # NUTS1-Wert mappen
        out_df.loc[mask_fb, target_col_age] = nuts1_codes.map(code_to_age_val)

        # Optional: (sanfter) Hinweis in der Konsole, falls nach Fallback noch NaNs übrig bleiben
        # print("Fallback NUTS1 fehlend für:", out_df.loc[mask_fb & out_df[target_col_age].isna(), [nuts2_code_col, nuts1_code_col or nuts2_code_col]].head())
            # ======= Fallback für NL: Utrecht & Zuid-Holland -> NUTS1 "West-Nederland" =======
        # Hinweis: 'nuts2label_to_val' kommt aus dem EDU-Block (Label -> Dezimalwert) und
        # enthält auch NUTS1-Zeilen, falls diese in der Eurostat-Datei vorhanden sind.

        # Kandidaten: die beiden NUTS2-Regionen (inkl. Tippfehler-Variante "Zaid-Holland" zur Sicherheit)
    nl_nuts2_needs_n1 = {"Utrecht", "Zuid-Holland", "Zaid-Holland"}

    # Zeilen finden, wo NUTS2 einer der Kandidaten ist UND noch kein EDU-Wert gemappt wurde
    mask_nl_fb = (
        out_df["Corresponding NUTS2 level"].astype(str).str.strip().isin(nl_nuts2_needs_n1)
        & out_df[target_col_edu].isna()
    )

    if mask_nl_fb.any():
        # NUTS1-Label aus Master (z. B. "West-Nederland")
        nuts1_labels = out_df.loc[mask_nl_fb, "Corresponding NUTS1 level"].astype(str).str.strip()

        # Auf EDU-Werte mappen (gleiche Mapping-Tabelle wie für NUTS2-Labels)
        out_df.loc[mask_nl_fb, target_col_edu] = nuts1_labels.map(nuts2label_to_val)

        # ======= Ranking Cost of Capital: "Average Rank" aus Sheet "Master", Spalte N, ab Zeile 3 =======
    RANK_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/09_Cost of Capital/Ranking Cost of Capital.xlsx")
    RANK_SHEET = "Master"
    target_col_rank = "Cost of Capital Average Rank 2019"

    if not RANK_FILE.exists():
        raise FileNotFoundError(f"Ranking-Datei nicht gefunden: {RANK_FILE}")

    # Spalte A (Länder) + Spalte N (Average Rank) ab Zeile 3:
    # -> skiprows=2 (weil ab Zeile 3), header=None (wir benennen selbst), usecols=[0,13] (A,N)
    rank_raw = pd.read_excel(
        RANK_FILE,
        sheet_name=RANK_SHEET,
        dtype=str,
        header=None,
        skiprows=2,
        usecols=[0, 13]
    )
    rank_raw.columns = ["Country Name", "Average Rank"]

    # Nur Zeilen mit Land behalten
    rank = rank_raw[rank_raw["Country Name"].notna()].copy()
    rank["Country Name"] = rank["Country Name"].astype(str).str.strip()

    # Average Rank säubern -> Float (Komma als Dezimaltrennzeichen & evtl. Flags abfangen)
    rank["Average Rank num"] = (
        rank["Average Rank"].astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
    )

    # Mapping: Country Name -> Average Rank
    country_to_rank = dict(zip(rank["Country Name"], rank["Average Rank num"]))

    # Master: passende Spalte für Ländernamen finden (laut Vorgabe Spalte B = "Country Name")
    country_name_col = next((c for c in out_df.columns if str(c).strip().lower() == "country name"), None)
    if country_name_col is None:
        raise KeyError("Spalte 'Country Name' in der Master-Tabelle nicht gefunden.")

    # Neue Spalte mappen
    out_df[target_col_rank] = out_df[country_name_col].astype(str).str.strip().map(country_to_rank)

        # ======= Investment Capacity, 2019, NUTS 2 (nama_10r_2gfcf) =======
    INV_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/10_Investment Capacity/nama_10r_2gfcf__custom_17614911_spreadsheet.xlsx")
    INV_SHEET = "Sheet 1"
    target_col_inv = "Investment Capacity, 2019, NUTS 2"

    if not INV_FILE.exists():
        raise FileNotFoundError(f"Investment-Capacity-Datei nicht gefunden: {INV_FILE}")

    # Ab Zeile 12 -> skiprows=11; Spalte A (NUTS2-Label), Spalte B (Wert)
    inv_raw = pd.read_excel(
        INV_FILE,
        sheet_name=INV_SHEET,
        dtype=str,
        header=None,
        skiprows=11,
        usecols=[0, 1]
    )
    inv_raw.columns = ["NUTS2_label_raw", "value_raw"]

    # Nur Zeilen mit Label behalten und säubern
    inv = inv_raw[inv_raw["NUTS2_label_raw"].notna()].copy()
    inv["NUTS2_label"] = inv["NUTS2_label_raw"].astype(str).str.strip()
        # Nur für diese Spalte: Eurostat-Varianten -> Master-Schreibweisen
    label_fix_map = {
        "Ile de France": "Ile-de-France",
        "Dytiki Elláda": "Dytiki Ellada",
        "Sterea Elláda": "Sterea Ellada",
    }
    inv["NUTS2_label"] = inv["NUTS2_label"].replace(label_fix_map, regex=False)


    # (Optional) Eurostat-Label-Varianten nur anwenden, wenn deine Helper vorhanden sind
    if "maybe_apply_alt_label_equiv" in locals():
        inv["NUTS2_label"] = maybe_apply_alt_label_equiv(inv["NUTS2_label"])

    # Werte robust säubern -> Float (Komma zulassen, Flags entfernen)
    inv["value_num"] = (
        inv["value_raw"].astype(str)
           .str.replace(",", ".", regex=False)
           .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
           .astype(float)
    )

    # Falls NUTS2-Label mehrfach vorkommt: Mittelwert (defensiv)
    inv_agg = inv.groupby("NUTS2_label", as_index=False)["value_num"].mean()

    # Mapping: NUTS2-Label -> Wert
    nuts2label_to_inv = dict(zip(inv_agg["NUTS2_label"], inv_agg["value_num"]))

    # Auf Master mappen: Spalte E "Corresponding NUTS2 level" (Labels)
    nuts2_labels_series = out_df["Corresponding NUTS2 level"].astype(str).str.strip()
    if "maybe_apply_alt_label_equiv" in locals():
        nuts2_labels_series = maybe_apply_alt_label_equiv(nuts2_labels_series)

    out_df[target_col_inv] = nuts2_labels_series.map(nuts2label_to_inv)

        # ======= Total Gross value added at basic prices by NUTS 2 region 2019 =======
    GVA_N2_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/01.1_GDP Dependency/nama_10r_3gva__custom_17895898_spreadsheet.xlsx")
    GVA_N2_SHEET = "Sheet 1"  # Werte in Spalte B ab Zeile 11; Geo Labels in Spalte A
    target_col_gva_n2 = "Total Gross value added at basic prices by NUTS 2 region 2019"

    if not GVA_N2_FILE.exists():
        raise FileNotFoundError(f"GVA (NUTS2) Datei nicht gefunden: {GVA_N2_FILE}")

    # Ab Zeile 11 → skiprows=10; A=Geo label, B=Wert
    gva_n2_raw = pd.read_excel(
        GVA_N2_FILE,
        sheet_name=GVA_N2_SHEET,
        dtype=str,
        header=None,
        skiprows=10,
        usecols=[0, 1]
    )
    gva_n2_raw.columns = ["Geo label", "value_raw"]

    # Nur Zeilen mit Label behalten und säubern
    gva_n2 = gva_n2_raw[gva_n2_raw["Geo label"].notna()].copy()
    gva_n2["Geo label"] = gva_n2["Geo label"].astype(str).str.strip()

        # Nur für diese Spalte: Eurostat-Varianten -> Master-Schreibweisen
    label_fix_map = {
        "Ile de France": "Ile-de-France",
        "Dytiki Elláda": "Dytiki Ellada",
        "Sterea Elláda": "Sterea Ellada",
    }
    gva_n2["Geo label"] = gva_n2["Geo label"].replace(label_fix_map, regex=False)

    # Optional: bekannte Label-Varianten nur dann harmonisieren, wenn Helper vorhanden
    if "maybe_apply_alt_label_equiv" in locals():
        gva_n2["Geo label"] = maybe_apply_alt_label_equiv(gva_n2["Geo label"])

    # Werte robust zu Float ("," → ".", nur Zahl extrahieren)
    gva_n2["value_num"] = (
        gva_n2["value_raw"].astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
    )

    # Doppelte Geo-Labels defensiv mitteln
    gva_n2_agg = gva_n2.groupby("Geo label", as_index=False)["value_num"].mean()

    # Mapping: Geo label (NUTS2-Label) -> Wert
    nuts2label_to_gva_n2 = dict(zip(gva_n2_agg["Geo label"], gva_n2_agg["value_num"]))

    # Master-Seite: NUTS2-Labels vorbereiten
    nuts2_labels_series = out_df["Corresponding NUTS2 level"].astype(str).str.strip()
    if "maybe_apply_alt_label_equiv" in locals():
        nuts2_labels_series = maybe_apply_alt_label_equiv(nuts2_labels_series)

    # Neue Spalte schreiben
    out_df[target_col_gva_n2] = nuts2_labels_series.map(nuts2label_to_gva_n2)
        # ======= Fallback NUTS1 für bestimmte PT-Regionen (nur diese 5) – vor Share-Berechnung =======
    special_regions_pt = {
        "Centro (PT)",
        "Grande Lisboa",
        "Península de Setúbal",
        "Alentejo",
        "Oeste e Vale do Tejo",
    }

    col_n2_label = "Corresponding NUTS2 level"
    col_n1_label = "Corresponding NUTS1 level"

    # Sicherstellen, dass die Mapping-Dicts vorhanden sind (kommen aus den Einlese-Blöcken direkt oberhalb)
    if "nuts2label_to_gva_n2" not in locals():
        raise RuntimeError("Fallback erwartet 'nuts2label_to_gva_n2' – bitte den Fallback nach dem GVA-NUTS2-Block platzieren.")
    if "nuts2label_to_inv" not in locals():
        raise RuntimeError("Fallback erwartet 'nuts2label_to_inv' – bitte den Fallback nach dem Investment-Capacity-Block platzieren.")

    # Zeilen der 5 NUTS2-Regionen
    mask_spec = out_df[col_n2_label].astype(str).str.strip().isin(special_regions_pt)

    # NUTS1-Label aus Master (Spalte G)
    nuts1_labels = out_df.loc[mask_spec, col_n1_label].astype(str).str.strip()

    # Optional: gleiche Label-Harmonisierung wie oben
    if "maybe_apply_alt_label_equiv" in locals():
        nuts1_labels = maybe_apply_alt_label_equiv(nuts1_labels)
    else:
        # falls du lokal label_fix_map definiert hast, kannst du es hier ebenfalls anwenden
        try:
            nuts1_labels = nuts1_labels.replace(label_fix_map, regex=False)
        except NameError:
            pass

    # --- GVA (NUTS2-Spalte) mit NUTS1-Wert füllen, nur wo bisher NaN ---
    to_fill_gva = mask_spec & out_df[target_col_gva_n2].isna()
    out_df.loc[to_fill_gva, target_col_gva_n2] = nuts1_labels.map(nuts2label_to_gva_n2)

    # --- Investment Capacity (NUTS2) mit NUTS1-Wert füllen, nur wo bisher NaN ---
    to_fill_inv = mask_spec & out_df[target_col_inv].isna()
    out_df.loc[to_fill_inv, target_col_inv] = nuts1_labels.map(nuts2label_to_inv)

        # ======= Share Investment Capacity / GVA, 2019, NUTS 2 =======
    col_gfcf = "Investment Capacity, 2019, NUTS 2"
    col_gva2 = "Total Gross value added at basic prices by NUTS 2 region 2019"
    target_col_share = "Share Investment Capacity / GVA, 2019, NUTS 2"

    # Numerik robust machen
    def _to_float(s):
        return pd.to_numeric(
            s.astype(str)
             .str.replace(",", ".", regex=False)
             .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False),
            errors="coerce"
        )

    out_df[col_gfcf] = _to_float(out_df[col_gfcf])
    out_df[col_gva2] = _to_float(out_df[col_gva2])

    # Anteil berechnen (dezimal)
    out_df[target_col_share] = out_df[col_gfcf] / out_df[col_gva2]

            # ======= Subnational HDI 2019 (GDL) – Match-Prio: NUTS3 -> NUTS2 -> NUTS1 =======
    HDI_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/11_Subnational HDI/GDL-Subnational-HDI-data-2.csv")
    target_col_hdi = "Subnational HDI 2019"

    if not HDI_FILE.exists():
        raise FileNotFoundError(f"HDI-Datei nicht gefunden: {HDI_FILE}")

    # CSV einlesen (Spalte F = Region, Spalte G = HDI)
    hdi_raw = pd.read_csv(HDI_FILE, dtype=str)

        # --- Malta-Zeile an den Anfang einfügen (A..J) ---
    # Erwartet mind. 10 Spalten (A–J) in der CSV
    if len(hdi_raw.columns) < 10:
        raise ValueError(
            f"GDL-CSV hat nur {len(hdi_raw.columns)} Spalten – "
            "für das Einfügen der Malta-Zeile werden mindestens 10 (A–J) benötigt."
        )

    # Werte gemäß Vorgabe (A..J). Als Strings, damit dtype=str konsistent bleibt.
    _row_vals = ["Malta", "Europe", "MT", "National", "MLTt", "Total",
                 0.905, 0.901, 0.912, 0.915]

    # Spaltennamen positionsbasiert zuordnen (A→col[0], …, J→col[9])
    _row_dict = {hdi_raw.columns[i]: _row_vals[i] for i in range(10)}

    # Zeile oben einfügen
    hdi_raw = pd.concat([pd.DataFrame([_row_dict]), hdi_raw], ignore_index=True)

    # (Optional) Falls du versehentliche Dubletten vermeiden willst (gleiche A–F-Kombination):
    # dedup_keys = [hdi_raw.columns[i] for i in range(6)]  # A..F
    # hdi_raw = hdi_raw.drop_duplicates(subset=dedup_keys, keep="first").reset_index(drop=True)


    # Robust die beiden Spalten abgreifen (Index 5 = F, 6 = G)
    if len(hdi_raw.columns) <= 6:
        raise KeyError("HDI-CSV hat zu wenige Spalten (erwarte mind. bis Spalte G).")

    hdi = hdi_raw.rename(columns={
        hdi_raw.columns[5]: "Region",   # F
        hdi_raw.columns[6]: "HDI"       # G
    })[["Region", "HDI"]].copy()

    # Säubern
    hdi["Region"] = hdi["Region"].astype(str).str.strip()

# --- Nur für HDI: alternative Schreibweisen aus der HDI-CSV -> Master-Schreibweise ---
    HDI_LABEL_FIX_MAP = {
          # Estland
        "Pohja-Eesti": "Põhja-Eesti",
        "Laane-Eesti": "Lääne-Eesti",
        "Louna-Eesti": "Lõuna-Eesti",
        "Kesk-Eesti": "Kesk-Eesti",
        "Kirde-Eesti": "Kirde-Eesti",

        # Irland
        "Border": "Border",
        "West": "West",
        "Mid-West": "Mid-West",
        "South-East": "South-East",
        "South-West": "South-West",
        "Dublin": "Dublin",
        "Mid-East": "Mid-East",
        "Midland": "Midland",

        # Kroatien
        "County of Virovitica-Podravina": "Virovitičko-podravska županija",
        "County of Bjelovar-Bilogora": "Bjelovarsko-bilogorska županija",
        "County of Pozega-Slavonia": "Požeško-slavonska županija",
        "County of Brod-Posavina": "Brodsko-posavska županija",
        "County of Osijek-Baranja": "Osječko-baranjska županija",
        "County of Vukovar-Srijem": "Vukovarsko-srijemska županija",
        "County of Karlovac": "Karlovačka županija",
        "County of Sisak-Moslavina": "Sisačko-moslavačka županija",
        "County of Primorje-Gorski Kotar": "Primorsko-goranska županija",
        "County of Lika-Senj": "Ličko-senjska županija",
        "County of Zadar": "Zadarska županija",
        "County of Sibenik-Knin": "Šibensko-kninska županija",
        "County of Split-Dalmatia": "Splitsko-dalmatinska županija",
        "County of Istria": "Istarska županija",
        "County of Dubrovnik-Neretva": "Dubrovačko-neretvanska županija",
        "County of Medimurje": "Međimurska županija",
        "County of Varazdin": "Varaždinska županija",
        "County of Koprivnica-Krizevc": "Koprivničko-križevačka županija",
        "County of Krapina-Zagorje": "Krapinsko-zagorska županija",
        "County of Zagreb": "Zagrebačka županija",

        # Lettland
        "Latgale region": "Latgale",
        "Zemgale region": "Zemgale",
        "Riga region": "Rīga",
        "Kurzeme region": "Kurzeme",
        "Vidzeme region": "Vidzeme",

        # Litauen
        "Vilnius County": "Vilniaus apskritis",
        "Alytus County": "Alytaus apskritis",
        "Kaunas County": "Kauno apskritis",
        "Klaipeda County": "Klaipėdos apskritis",
        "Marijampole County": "Marijampolės apskritis",
        "Panevezys County": "Panevėžio apskritis",
        "Siauliai County": "Šiaulių apskritis",
        "Taurage County": "Tauragės apskritis",
        "Telsiai County": "Telšių apskritis",
        "Utena County": "Utenos apskritis",

        # Slowenien
        "Pomurska": "Pomurska",
        "Podravska": "Podravska",
        "Koroska": "Koroška",
        "Savinjska": "Savinjska",
        "Zasavska": "Zasavska",
        "Posavska": "Posavska",
        "Jugovzhodna Slovenija": "Jugovzhodna Slovenija",
        "Primorsko-notranjska": "Primorsko-notranjska",
        "Osrednjeslovenska": "Osrednjeslovenska",
        "Gorenjska": "Gorenjska",
        "Goriska": "Goriška",
        "Obalno-kraska": "Obalno-kraška",

        # Belgien (Provinzen)
        "Prov. Limburg": "Prov. Limburg (BE)",
        "Prov. Brabant Wallon": "Prov. Brabant wallon",
        "Prov. Liege": "Prov. Liège",
        "Prov. Luxembourg": "Prov. Luxembourg (BE)",
        "Bruxelles - Brussel": "Arr. de Bruxelles-Capitale/Arr. Brussel-Hoofdstad",

        # Tschechien
        "Stredni Cechy": "Střední Čechy",
        "Jihozapad": "Jihozápad",
        "Severozapad": "Severozápad",
        "Severovychod": "Severovýchod",
        "Jihovychod": "Jihovýchod",
        "Stredni Morava": "Střední Morava",

        # Dänemark
        "Sjaelland": "Sjælland",

        # Deutschland
        "Baden-Wurttemberg": "Baden-Württemberg",
        "Thuringen": "Thüringen",

        # Spanien
        "Pais Vasco": "País Vasco",
        "Aragon": "Aragón",
        "Castilla y Leon": "Castilla y León",
        "Castilla-la Mancha": "Castilla-La Mancha",
        "Cataluna": "Cataluña",
        "Comunidad Valenciana": "Comunitat Valenciana",
        "Andalucia": "Andalucía",
        "Region de Murcia": "Región de Murcia",
        "Ciudad Autonoma de Ceuta": "Ciudad de Ceuta",
        "Ciudad Autonoma de Melilla": "Ciudad de Melilla",

        # Frankreich (alte Regionen/Übersee)
        "Centre": "Centre — Val de Loire",
        "Franche-Comte": "Franche-Comté",
        "Nord": "Nord-Pas de Calais",
        "Midi-Pyrenees": "Midi-Pyrénées",
        "Rhone-Alpes": "Rhône-Alpes",
        "Provence-Alpes-Cote dAzur": "Provence-Alpes-Côte d’Azur",
        "French Guyana": "Guyane",
        "Reunion": "La Réunion",

        # Italien
        "Valle dAosta": "Valle d’Aosta/Vallée d’Aoste",

        # Ungarn
        "Kozep-Dunantul": "Közép-Dunántúl",
        "Nyugat-Dunantul": "Nyugat-Dunántúl",
        "Del-Dunantul": "Dél-Dunántúl",
        "Eszak-Magyarorszag": "Észak-Magyarország",
        "Eszak-Alfold": "Észak-Alföld",
        "Del-Alfold": "Dél-Alföld",
        "Kozep-Magyarorszag": "Közép-Magyarország",

        # Niederlande
        "Friesland": "Friesland (NL)",
        "Limburg": "Limburg (NL)",

        # Österreich
        "Niederosterreich": "Niederösterreich",
        "Karnten": "Kärnten",
        "Oberosterreich": "Oberösterreich",

        # Polen
        "Malopolskie": "Małopolskie",
        "Slaskie": "Śląskie",
        "Dolnoslaskie": "Dolnośląskie",
        "Kujawsko-Pomorskie": "Kujawsko-pomorskie",
        "Warminsko-Mazurskie": "Warmińsko-mazurskie",
        "Lodzkie": "Łódzkie",
        "Swietokrzyskie": "Świętokrzyskie",


        # Portugal
        "Regiao Autonoma dos Acores": "Região Autónoma dos Açores",
        "Regiao Autonoma da Madeira": "Região Autónoma da Madeira",

        # Rumänien
        "Sud": "Sud-Muntenia",
        "Bucuresti": "Bucureşti-Ilfov",

        # Slowakei
        "Bratislavsky kraj": "Bratislavský kraj",
        "Zapadne Slovensko": "Západné Slovensko",
        "Stredne Slovensko": "Stredné Slovensko",
        "Vychodne Slovensko": "Východné Slovensko",

        # Finnland
        "Lansi-Suomi": "Länsi-Suomi",
        "Etela-Suomi": "Etelä-Suomi",
        "Pohjois-ja Ita-Suomi": "Pohjois- ja Itä-Suomi",
        "Aland": "Åland",

        # Schweden
        "Ostra Mellansverige": "Östra Mellansverige",
        "Smaland med oarna": "Småland med öarna",
        "Vastsverige": "Västsverige",
        "Ovre Norrland": "Övre Norrland",
        }

    hdi["Region"] = hdi["Region"].replace(HDI_LABEL_FIX_MAP, regex=False)

    # Optional zusätzliche Harmonisierung
    if "maybe_apply_alt_label_equiv" in locals():
        hdi["Region"] = maybe_apply_alt_label_equiv(hdi["Region"])
    else:
        _tmp_fix = {
            "Ile de France": "Ile-de-France",
            "Dytiki Elláda": "Dytiki Ellada",
            "Sterea Elláda": "Sterea Ellada",
        }
        hdi["Region"] = hdi["Region"].replace(_tmp_fix, regex=False)

    # HDI -> Float
    hdi["HDI_num"] = (
        hdi["HDI"].astype(str)
        .str.replace(",", ".", regex=False)
        .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
        .astype(float)
    )

    # Doppelte Regionsnamen defensiv mitteln
    hdi_agg = hdi.groupby("Region", as_index=False)["HDI_num"].mean()
    region_to_hdi = dict(zip(hdi_agg["Region"], hdi_agg["HDI_num"]))

        # --- NEU: Country-Map aus Spalte A ("Country") -> HDI (Mittelwert je Land) ---
    country_col = hdi_raw.columns[0]   # Spalte A in der CSV
    hdi_col     = hdi_raw.columns[6]   # Spalte G (HDI)

    hdi_country = hdi_raw[[country_col, hdi_col]].copy()
    hdi_country.columns = ["Country", "HDI"]
    hdi_country["Country"] = hdi_country["Country"].astype(str).str.strip()
    hdi_country["HDI_num"] = (
        hdi_country["HDI"].astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
    )
    # Land zu HDI (Durchschnitt über alle Subregionen des Landes)
    country_to_hdi = hdi_country.groupby("Country")["HDI_num"].mean().to_dict()


    # === AUSNAHMEN: explizite Zuordnungen (many-to-one und one-to-many) ===
    # Key = Label im Master (nach Harmonisierung),
    # Value = Liste von GDL-Regionen aus der HDI-CSV, deren HDI gemittelt wird.
    HDI_EXCEPTIONS = {
        # Portugal – demonstrativ: Master-Label kann auf mehrere GDL-Regionen zeigen
        "Oeste e Vale do Tejo": ["Centro"],
        "Centro (PT)": ["Centro"],  # bei Bedarf: ["Centro", "Oeste e Vale do Tejo"]

        "Grande Lisboa": ["Area Metropolitana de Lisboa"],
        "Península de Setúbal": ["Area Metropolitana de Lisboa"],

        # Polen – beide Teilregionen sollen Mazowieckie bekommen (many-to-one)
        "Warszawski stołeczny": ["Mazowieckie"],
        "Mazowiecki regionalny": ["Mazowieckie"],
    }

    def _hdi_lookup_single(label: str):
        """Gibt HDI (float) für ein einzelnes Master-Label zurück.
        Berücksichtigt HDI_EXCEPTIONS; bei Listen wird der Mittelwert gebildet."""
        lab = str(label or "").strip()
        if lab in HDI_EXCEPTIONS:
            vals = [region_to_hdi.get(r) for r in HDI_EXCEPTIONS[lab] if r in region_to_hdi]
            return (sum(vals) / len(vals)) if vals else None
        return region_to_hdi.get(lab)

    # --- 1) NUTS3-Matching ---
    nuts3_labels = out_df["NUTS 3 label"].astype(str).str.strip()
    if "maybe_apply_alt_label_equiv" in locals():
        nuts3_labels = maybe_apply_alt_label_equiv(nuts3_labels)
    else:
        _tmp_fix = {
            "Ile de France": "Ile-de-France",
            "Dytiki Elláda": "Dytiki Ellada",
            "Sterea Elláda": "Sterea Ellada",
        }
        nuts3_labels = nuts3_labels.replace(_tmp_fix, regex=False)

    out_df[target_col_hdi] = nuts3_labels.apply(_hdi_lookup_single)

    # --- 2) NUTS2-Fallback (nur wo noch NaN) ---
    need_n2 = out_df[target_col_hdi].isna()
    if need_n2.any():
        nuts2_labels = out_df.loc[need_n2, "Corresponding NUTS2 level"].astype(str).str.strip()
        if "maybe_apply_alt_label_equiv" in locals():
            nuts2_labels = maybe_apply_alt_label_equiv(nuts2_labels)
        else:
            _tmp_fix = {
                "Ile de France": "Ile-de-France",
                "Dytiki Elláda": "Dytiki Ellada",
                "Sterea Elláda": "Sterea Ellada",
            }
            nuts2_labels = nuts2_labels.replace(_tmp_fix, regex=False)
        out_df.loc[need_n2, target_col_hdi] = nuts2_labels.apply(_hdi_lookup_single)

    # --- 3) NUTS1-Fallback (nur wo noch NaN) ---
    need_n1 = out_df[target_col_hdi].isna()
    if need_n1.any():
        nuts1_labels = out_df.loc[need_n1, "Corresponding NUTS1 level"].astype(str).str.strip()
        if "maybe_apply_alt_label_equiv" in locals():
            nuts1_labels = maybe_apply_alt_label_equiv(nuts1_labels)
        else:
            _tmp_fix = {
                "Ile de France": "Ile-de-France",
                "Dytiki Elláda": "Dytiki Ellada",
                "Sterea Elláda": "Sterea Ellada",
            }
            nuts1_labels = nuts1_labels.replace(_tmp_fix, regex=False)
        out_df.loc[need_n1, target_col_hdi] = nuts1_labels.apply(_hdi_lookup_single)

            # --- 4) Country-Fallback (CSV-Spalte A "Country"  <->  Master "Corresponding NUTS1 level") ---
    need_country = out_df[target_col_hdi].isna()
    if need_country.any():
        nuts1_labels_for_country = (
            out_df.loc[need_country, "Corresponding NUTS1 level"]
                .astype(str)
                .str.strip()
        )
        # Optionale Harmonisierung (falls du sie oben nutzt)
        if "maybe_apply_alt_label_equiv" in locals():
            nuts1_labels_for_country = maybe_apply_alt_label_equiv(nuts1_labels_for_country)

        # 4a) Versuche DIRECT MATCH: NUTS1-Label == Country-Name in der GDL-CSV
        out_df.loc[need_country, target_col_hdi] = nuts1_labels_for_country.map(country_to_hdi)

        # (Optional, aber praktisch) 4b) Sicherungs-Fallback:
        # Falls der direkte Abgleich nicht klappt, versuche Country Name aus der Master-Tabelle.
        still_na = out_df[target_col_hdi].isna()
        if still_na.any():
            out_df.loc[still_na, target_col_hdi] = (
                out_df.loc[still_na, "Country Name"].astype(str).str.strip().map(country_to_hdi)
            )

                # ======= National HDI 2019 (GDL) – Match über Country Name =======
    # Voraussetzung: hdi_raw ist bereits per _read_gdl_csv(...) oder read_csv(...) geladen.

    # Kolonnamen der GDL-CSV bestimmen
    _cols = list(hdi_raw.columns)
    _col_country = _cols[0]   # Spalte A: Country
    _col_level   = _cols[3]   # Spalte D: Level

    # Spalte "2019" möglichst am Namen erkennen, ansonsten Index 6 (Spalte G) als Fallback
    _col_2019 = next((c for c in _cols if str(c).strip() == "2019" or "2019" in str(c)), _cols[6])

    nat = hdi_raw[[_col_country, _col_level, _col_2019]].copy()
    nat.columns = ["Country", "Level", "2019"]
    
        # Harmonisierung von Ländernamen (GDL -> Master)
    COUNTRY_NAME_EQUIV = {
        "Slovak Republic": "Slovakia",
        # hier ggf. weitere Fälle ergänzen:
        # "Czech Republic": "Czechia",
        # "Macedonia, FYR": "North Macedonia",
        # "UK": "United Kingdom",
    }
    nat["Country"] = (
        nat["Country"].astype(str).str.strip().replace(COUNTRY_NAME_EQUIV, regex=False)
    )


    # Nur nationale Zeilen
    nat = nat[nat["Level"].astype(str).str.strip().str.lower() == "national"].copy()

    # 2019-Wert säubern -> Float
    nat["HDI_2019_num"] = (
        nat["2019"].astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
    )

    # Mehrfache Länderzeilen mitteln
    nat_agg = nat.groupby("Country", as_index=False)["HDI_2019_num"].mean()

    # Mapping: Country -> National HDI 2019
    country_to_nat_hdi = dict(zip(nat_agg["Country"].astype(str).str.strip(), nat_agg["HDI_2019_num"]))

    # Auf Master mappen: Country Name (Spalte B im Excel, hier als DataFrame-Spalte "Country Name")
    series_nat_hdi = out_df["Country Name"].astype(str).str.strip().map(country_to_nat_hdi)

    # Spalte nach "Subnational HDI 2019" einfügen (oder ans Ende, falls die Subnational-Spalte fehlt)
    new_col_nat = "National HDI 2019"
    _insert_pos = out_df.columns.get_loc("Subnational HDI 2019") + 1 if "Subnational HDI 2019" in out_df.columns else len(out_df.columns)
    out_df.insert(_insert_pos, new_col_nat, series_nat_hdi)

        # ======= Regional Development Gap 2019 =======
    sub_col = "Subnational HDI 2019"
    nat_col = "National HDI 2019"
    gap_col = "Regional Development Gap 2019"

    # Sicherstellen, dass numerisch gerechnet wird (robust gegen Strings)
    out_df[sub_col] = pd.to_numeric(out_df[sub_col], errors="coerce")
    out_df[nat_col] = pd.to_numeric(out_df[nat_col], errors="coerce")

    # Differenz: Subnational - National
    out_df[gap_col] = out_df[sub_col] - out_df[nat_col]

    # Optional: neue Spalte direkt hinter "National HDI 2019" einsortieren
    if nat_col in out_df.columns:
        insert_at = out_df.columns.get_loc(nat_col) + 1
        col_tmp = out_df.pop(gap_col)
        out_df.insert(insert_at, gap_col, col_tmp)


            # === Emission Intensity / GDP for selected sectors (EDGAR) — LABEL→LABEL Mapping ===
    # Achtung: Ordnername "output" statt "ouput", falls nötig korrigieren
    EDGAR_FILE = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/05_Scripts/01_Indicators/01.1_ Emissions per GDP/ouput/EDGARv8.0_GHG_relevant_sectors_by_NUTS2_2019.xlsx")
    EDGAR_SHEET = "GHG relevant Sectors NUTS2 2019"
    target_col_edgar = "Emission Intensity / GDP for selected sectors"

    if not EDGAR_FILE.exists():
        raise FileNotFoundError(f"EDGAR-Datei nicht gefunden: {EDGAR_FILE}")

    # Spalte D: NUTS2_Level (Label), Spalte I: GHG/GDP Agri+Industry+Energy+Industry+Waste (Wert)
    edgar_raw = pd.read_excel(
        EDGAR_FILE,
        sheet_name=EDGAR_SHEET,
        dtype=str,
        usecols="D,I"
    )
    edgar_raw.columns = ["NUTS2_label", "value_raw"]

    # Werte säubern -> Float
    edgar_raw["value_num"] = (
        edgar_raw["value_raw"].astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
    )

    # Labels harmonisieren (Akzente/Binde-/Leerzeichen) und Mapping bauen
    # Nutzt deine bereits definierten Helper _normkey / maybe_apply_alt_label_equiv
    edgar_labels = edgar_raw["NUTS2_label"].astype(str).str.strip()
    try:
        edgar_labels = maybe_apply_alt_label_equiv(edgar_labels)
    except Exception:
        pass  # falls Helper nicht verfügbar ist, einfach weiter

    edgar_map_norm = dict(zip(edgar_labels.map(_normkey), edgar_raw["value_num"]))

    # Master-Seite: "Corresponding NUTS2 level" ist bei dir ein Label → ebenfalls normalisieren
    master_n2 = out_df["Corresponding NUTS2 level"].astype(str).str.strip()
    try:
        master_n2 = maybe_apply_alt_label_equiv(master_n2)
    except Exception:
        pass

    out_df[target_col_edgar] = master_n2.map(_normkey).map(edgar_map_norm)

    # (optional) kurzer Check in der Konsole
    matched = out_df[target_col_edgar].notna().sum()
    total   = len(out_df)
    print(f"[EDGAR] Gematcht: {matched}/{total} Zeilen")


    # 3b. Share High Carbon Employment NUTS 2 (LFS, 2019) – via NUTS2-Code mappen
    LFS_FILE  = Path("/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/02_Indicators/01_Raw Data/05_High Carbon Employment/LFS Data/Output/LFS High Carbon Occupation.xlsx")
    LFS_SHEET = "LFS High Carbon Share (region)"
    target_col_lfs = "Share High Carbon Employment NUTS 2 2019"  # neue Spalte im Master

    if not LFS_FILE.exists():
        raise FileNotFoundError(f"LFS-Datei nicht gefunden: {LFS_FILE}")

    # Erwartet: Spalte A = 'region_2dw' (NUTS2-Code), Spalte 'high_carbon_share'
    lfs_df = pd.read_excel(
        LFS_FILE,
        sheet_name=LFS_SHEET,
        dtype=str
    )

    # Spaltennamen säubern/vereinheitlichen
    lfs_df.columns = [str(c).strip() for c in lfs_df.columns]
    if "region_2dw" not in lfs_df.columns:
        raise KeyError("Im LFS-Sheet fehlt die Spalte 'region_2dw'.")
    if "high_carbon_share" not in lfs_df.columns:
        # kleiner Fallback auf exakt gleichen Namen in anderer Groß-/Kleinschreibung
        candidates = [c for c in lfs_df.columns if c.strip().lower() == "high_carbon_share"]
        if not candidates:
            raise KeyError("Im LFS-Sheet fehlt die Spalte 'high_carbon_share'.")
        lfs_df.rename(columns={candidates[0]: "high_carbon_share"}, inplace=True)

    # Werte robust nach Float parsen (Kommas/Zusätze abfangen)
    lfs_df["__share_num__"] = (
        lfs_df["high_carbon_share"]
            .astype(str)
            .str.replace(",", ".", regex=False)
            .str.extract(r"([-+]?\d+(?:\.\d+)?)", expand=False)
            .astype(float)
    )

    # Wenn derselbe NUTS2-Code mehrfach vorkommt: mitteln
    lfs_agg = (
        lfs_df.assign(NUTS2_code = lfs_df["region_2dw"].astype(str).str.strip().str.upper())
            .groupby("NUTS2_code", as_index=False)["__share_num__"].mean()
    )
    nuts2_to_lfs_share = dict(zip(lfs_agg["NUTS2_code"], lfs_agg["__share_num__"]))

    # Auf Master (out_df) mappen: Spalte "NUTS 2 Code"
    nuts2_code_col = next((c for c in out_df.columns if str(c).strip().lower() == "nuts 2 code"), None)
    if nuts2_code_col is None:
        raise KeyError("Spalte 'NUTS 2 Code' in der Master-Tabelle nicht gefunden.")

    # Mapping durchführen, aber mit Ausnahme für bestimmte Regionen
    def map_lfs_share(region_code):
        region_code = region_code.strip().upper()
        
        # 1. AUSNAHME: Wenn der Code mit NL beginnt, nimm IMMER den Wert für NL00.
        #    (Diese Bedingung MUSS vor der exakten Übereinstimmung stehen.)
        if region_code.startswith("NL"):
            return nuts2_to_lfs_share.get("NL00", None)  # Fallback auf NL00
            
        # 2. REGELFALL: Exaktes Mapping für alle anderen NUTS2-Codes.
        elif region_code in nuts2_to_lfs_share:
            return nuts2_to_lfs_share[region_code]
        
        # 3. AUSNAHME/FALLBACK: Portugal (PT) - Nur mappen, WENN kein exakter Code gefunden wurde (Schritt 2).
        elif region_code.startswith("PT"):
            return nuts2_to_lfs_share.get("PT00", None)
            
        # 4. KEIN MATCH:
        else:
            return None  # Kein Match und kein Fallback

    # Spalte in out_df mit den gemappten Werten füllen
    out_df[target_col_lfs] = out_df[nuts2_code_col].astype(str).str.strip().str.upper().map(map_lfs_share)


        # Schreiben
        
            # --------- NEU: "Index Data" mit expliziter Spaltenreihenfolge ---------
    INDEX_COLS = [
        # Basis-8 (in genau der Reihenfolge)
        "Country Code",
        "Country Name",
        "NUTS 3 label",
        "NUTS 3 code",
        "Corresponding NUTS2 level",
        "NUTS 2 Code",
        "Corresponding NUTS1 level",
        "NUTS 1 Code",
        # Zusätzliche Spalten (beliebig sortierbar, Lücken erlaubt)
        "Share Carbon Intense Gross value added at basic prices by NUTS 3 region 2019",
        "Share Carbon Intense Gross value added without Manufacturing at basic prices by NUTS 3 region 2019",
        "Emission Intensity / GDP for selected sectors",
        "National Exports 2019 € Share High Carbon products",
        "National Energy Mix 2019 Share High Carbon",
        "National Share High Carbon Employment 2019",
        "Share High Carbon Employment NUTS 2 2019",   # <— HIER NEU
        "Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019",
        "Share low educational attainment, level 0-2, 2019, NUTS 2",
        "Share of the Population aged 50 to 64, 2019, NUTS 2",
        "Cost of Capital Average Rank 2019",
        "Investment Capacity, 2019, NUTS 2",
        "Share Investment Capacity / GVA, 2019, NUTS 2",
        "Subnational HDI 2019",
        "Regional Development Gap 2019",
    ]

    def make_index_df(df, columns, strict=True):
        missing = [c for c in columns if c not in df.columns]
        if strict and missing:
            raise KeyError(
                "Folgende Spalten fehlen in 'Basic Data' (prüfe Schreibweise): "
                + ", ".join(missing)
            )
        # Nur vorhandene Spalten übernehmen (falls strict=False)
        cols_present = [c for c in columns if c in df.columns]
        return df.loc[:, cols_present].copy()

    index_df = make_index_df(out_df, INDEX_COLS, strict=True)
        # --------- 1. Ranking für Carbon Intense GVA hinzufügen ---------
    col_name = "Share Carbon Intense Gross value added at basic prices by NUTS 3 region 2019"
    rank_name = "Ranking Carbon Intense Gross Value Added"

    # Sicherstellen, dass die Spalte numerisch ist
    index_df[col_name] = pd.to_numeric(index_df[col_name], errors="coerce")

    # Min-Max-Normalisierung
    col_min = index_df[col_name].min()
    col_max = index_df[col_name].max()

    if col_min == col_max:
        # Spezialfall: Alle Werte gleich → Ranking überall = 0.5
        index_df[rank_name] = 0.5
    else:
        index_df[rank_name] = (index_df[col_name] - col_min) / (col_max - col_min)

        # 1.1. 12 Ranking für Alternative Carbon Intense GVA
    col12 = "Share Carbon Intense Gross value added without Manufacturing at basic prices by NUTS 3 region 2019"
    rank12 = "Alternative Ranking Carbon Intense Gross Value Added"

    index_df[col12] = pd.to_numeric(index_df[col12], errors="coerce")
    col12_min, col12_max = index_df[col12].min(), index_df[col12].max()

    if col12_min == col12_max:
        index_df[rank12] = 0.5
    else:
        index_df[rank12] = (index_df[col12] - col12_min) / (col12_max - col12_min)

        # 1.2. 13 Ranking für Emission Intensity/GDP
    col13 = "Emission Intensity / GDP for selected sectors"
    rank13 = "Ranking Emissions/GDP"

    index_df[col13] = pd.to_numeric(index_df[col13], errors="coerce")
    col13_min, col13_max = index_df[col13].min(), index_df[col13].max()

    if col13_min == col13_max:
        index_df[rank13] = 0.5
    else:
        index_df[rank13] = (index_df[col13] - col13_min) / (col13_max - col13_min)

        # 2. Ranking für National Exports High Carbon Products
    col2 = "National Exports 2019 € Share High Carbon products"
    rank2 = "Ranking National Exports High Carbon Products"

    index_df[col2] = pd.to_numeric(index_df[col2], errors="coerce")
    col2_min, col2_max = index_df[col2].min(), index_df[col2].max()

    if col2_min == col2_max:
        index_df[rank2] = 0.5
    else:
        index_df[rank2] = (index_df[col2] - col2_min) / (col2_max - col2_min)

            # 3. Ranking für National Energy Mix High Carbon
    col3 = "National Energy Mix 2019 Share High Carbon"
    rank3 = "Ranking Energy Mix"

    index_df[col3] = pd.to_numeric(index_df[col3], errors="coerce")
    col3_min, col3_max = index_df[col3].min(), index_df[col3].max()

    if col3_min == col3_max:
        index_df[rank3] = 0.5
    else:
        index_df[rank3] = (index_df[col3] - col3_min) / (col3_max - col3_min)

        # 4. Ranking für Regional Share High Carbon Employment 2019
    col4 = "Share High Carbon Employment NUTS 2 2019"
    rank4 = "Ranking High Carbon Employment NUTS2"

    index_df[col4] = pd.to_numeric(index_df[col4], errors="coerce")
    col4_min, col4_max = index_df[col4].min(), index_df[col4].max()

    if col4_min == col4_max:
        index_df[rank4] = 0.5
    else:
        index_df[rank4] = (index_df[col4] - col4_min) / (col4_max - col4_min)

        # 5. Ranking für Unemployment rate
    col5 = "Unemployment rates by sex, age, educational attainment level and NUTS 2 region (%) 2019"
    rank5 = "Ranking Unemployment"

    index_df[col5] = pd.to_numeric(index_df[col5], errors="coerce")
    col5_min, col5_max = index_df[col5].min(), index_df[col5].max()

    if col5_min == col5_max:
        index_df[rank5] = 0.5
    else:
        index_df[rank5] = (index_df[col5] - col5_min) / (col5_max - col5_min)

        # 6. Ranking für Education
    col6 = "Share low educational attainment, level 0-2, 2019, NUTS 2"
    rank6 = "Ranking Education"

    index_df[col6] = pd.to_numeric(index_df[col6], errors="coerce")
    col6_min, col6_max = index_df[col6].min(), index_df[col6].max()

    if col6_min == col6_max:
        index_df[rank6] = 0.5
    else:
        index_df[rank6] = (index_df[col6] - col6_min) / (col6_max - col6_min)

     # 7. Ranking für Age Workforce
    col7 = "Share of the Population aged 50 to 64, 2019, NUTS 2"
    rank7 = "Ranking Age Workforce"

    index_df[col7] = pd.to_numeric(index_df[col7], errors="coerce")
    col7_min, col7_max = index_df[col7].min(), index_df[col7].max()

    if col7_min == col7_max:
        index_df[rank7] = 0.5
    else:
        index_df[rank7] = (index_df[col7] - col7_min) / (col7_max - col7_min)

        # 8. Ranking für Cost of Capital
    col8 = "Cost of Capital Average Rank 2019"
    rank8 = "Ranking Cost of Capital"

    index_df[col8] = pd.to_numeric(index_df[col8], errors="coerce")
    col8_min, col8_max = index_df[col8].min(), index_df[col8].max()

    if col8_min == col8_max:
        index_df[rank8] = 0.5
    else:
        index_df[rank8] = (index_df[col8] - col8_min) / (col8_max - col8_min)

            # 9. Ranking für Investment Capacity
    col9 = "Share Investment Capacity / GVA, 2019, NUTS 2"
    rank9 = "Ranking Investment Capacity (inverted)"

    index_df[col9] = pd.to_numeric(index_df[col9], errors="coerce")
    col9_min, col9_max = index_df[col9].min(), index_df[col9].max()

    if col9_min == col9_max:
        index_df[rank9] = 0.5
    else:
        index_df[rank9] = (col9_max - index_df[col9]) / (col9_max - col9_min)

        # 10. Ranking für Subnational HDI
    col10 = "Subnational HDI 2019"
    rank10 = "Ranking Subnational HDI (inverted)"

    index_df[col10] = pd.to_numeric(index_df[col10], errors="coerce")
    col10_min, col10_max = index_df[col10].min(), index_df[col10].max()

    if col10_min == col10_max:
        index_df[rank10] = 0.5
    else:
        index_df[rank10] = (col10_max - index_df[col10]) / (col10_max - col10_min)

        # 11. Ranking für Development Gap
    col11 = "Regional Development Gap 2019"
    rank11 = "Ranking Development Gap (inverted)"

    index_df[col11] = pd.to_numeric(index_df[col11], errors="coerce")
    col11_min, col11_max = index_df[col11].min(), index_df[col11].max()

    if col11_min == col11_max:
        index_df[rank11] = 0.5
    else:
        index_df[rank11] = (col11_max - index_df[col11]) / (col11_max - col11_min)

            # --------- Economic Exposure als Summe der drei Rankings ---------
    rank_cols_econ = [
        "Ranking Carbon Intense Gross Value Added",
        "Ranking National Exports High Carbon Products",
        "Ranking Energy Mix",  
    ]

    # Sicherstellen, dass die Spalten numerisch sind
    for col in rank_cols_econ:
        index_df[col] = pd.to_numeric(index_df[col], errors="coerce")

    # Neue Spalte mit der Summe
    index_df["Economic Exposure"] = index_df[rank_cols_econ].sum(axis=1)


     # --------- Economic Exposure 2 als Summe der drei Rankings ---------
    rank_cols_econ = [
        "Ranking Emissions/GDP",
        "Ranking National Exports High Carbon Products",
        "Ranking Energy Mix",  
    ]

    # Sicherstellen, dass die Spalten numerisch sind
    for col in rank_cols_econ:
        index_df[col] = pd.to_numeric(index_df[col], errors="coerce")

    # Neue Spalte mit der Summe
    index_df["Economic Exposure 2"] = index_df[rank_cols_econ].sum(axis=1)


     # --------- Labour Market Exposure als Summe der drei Rankings ---------
    rank_cols_econ = [
        "Ranking High Carbon Employment NUTS2",
        "Ranking Unemployment",
        "Ranking Education",
        "Ranking Age Workforce",
    ]

    # Sicherstellen, dass die Spalten numerisch sind
    for col in rank_cols_econ:
        index_df[col] = pd.to_numeric(index_df[col], errors="coerce")

    # Neue Spalte mit der Summe
    index_df["Labour Market Exposure"] = index_df[rank_cols_econ].sum(axis=1)


    # --------- Transition Capacity als Summe der drei Rankings ---------
    rank_cols_econ = [
        "Ranking Cost of Capital",
        "Ranking Investment Capacity (inverted)",
    ]

    # Sicherstellen, dass die Spalten numerisch sind
    for col in rank_cols_econ:
        index_df[col] = pd.to_numeric(index_df[col], errors="coerce")

    # Neue Spalte mit der Summe
    index_df["Transition Capacity"] = index_df[rank_cols_econ].sum(axis=1)

    # --------- Socio Economic Preconditions als Summe der drei Rankings ---------
    rank_cols_econ = [
        "Ranking Subnational HDI (inverted)",
        "Ranking Development Gap (inverted)",
    ]

    # Sicherstellen, dass die Spalten numerisch sind
    for col in rank_cols_econ:
        index_df[col] = pd.to_numeric(index_df[col], errors="coerce")

    # Neue Spalte mit der Summe
    index_df["Socio Economic Preconditions"] = index_df[rank_cols_econ].sum(axis=1)

        # --------- Total Vulnerability als Summe aller Rankings ---------
    rank_cols_total = [
        "Ranking Carbon Intense Gross Value Added",
        "Ranking National Exports High Carbon Products",
        "Ranking Energy Mix",
        "Ranking High Carbon Employment NUTS2",
        "Ranking Unemployment",
        "Ranking Education",
        "Ranking Age Workforce",
        "Ranking Cost of Capital",
        "Ranking Investment Capacity (inverted)",
        "Ranking Subnational HDI (inverted)",
        "Ranking Development Gap (inverted)",
    ]

    # Sicherstellen, dass alles numerisch ist
    for col in rank_cols_total:
        index_df[col] = pd.to_numeric(index_df[col], errors="coerce")

    # Summe bilden
    index_df["Total Vulnerability"] = index_df[rank_cols_total].sum(axis=1)

        # --------- Vulnerability Ranking (1 = niedrigster Total Vulnerability) ---------
    rank_source = "Total Vulnerability"
    rank_col    = "Vulnerability Ranking"

    # sicherstellen, dass numerisch gerechnet wird
    index_df[rank_source] = pd.to_numeric(index_df[rank_source], errors="coerce")

    # Dense-Ranking: gleiche Werte = gleicher Rang, keine Lücken (1,2,3,3,4,...)
    # NaNs wandern ans Ende und bekommen die höchste Rangzahl + 1
    ranks = index_df[rank_source].rank(method="dense", ascending=True, na_option="bottom")

    # Als ganze Zahlen ablegen
    index_df[rank_col] = ranks.astype("Int64")  # Nullable-Int, falls NaN vorkommt

    # --------- JTF-Eligible Regions einlesen und Flag setzen ---------

    eligible_path = Path(
        "/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/01_Eligible Regions/Eligible JTF Regions.xlsx"
    )

    eligible_df = pd.read_excel(eligible_path)

    # NUTS2-Codes aus Eligible-Datei säubern
    eligible_codes = set(
        eligible_df["NUTS 2 Code"].astype(str).str.strip()
    )

    # NUTS2-Codes im Index-Data-Frame säubern
    index_df["NUTS 2 Code"] = index_df["NUTS 2 Code"].astype(str).str.strip()

    # Neue Spalte: 1 = JTF-eligible, 0 = nicht eligible
    index_df["JTF Region"] = index_df["NUTS 2 Code"].apply(
        lambda x: 1 if x in eligible_codes else 0
    )

    # --------- Schreiben: beide Sheets ---------
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl", mode="w") as writer:
        out_df.to_excel(writer, index=False, sheet_name="Basic Data")
        index_df.to_excel(writer, index=False, sheet_name="Index Data")

if __name__ == "__main__":
    main()
