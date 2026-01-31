import pandas as pd
import plotly.graph_objects as go
import os

# ================================================================
# Pfade
# ================================================================
input_path = r"/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/04_JTF_Finances_Details/Data_used/2021-2027_JTF_Finances_Details_with_NUTS_20251115.csv"

output_dir = r"/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/01_MA Vulnerability Framework/07_Visualizations/02_JTF_Sankey/Intervention_PolicyCategory"
os.makedirs(output_dir, exist_ok=True)

output_html = os.path.join(output_dir, "Sankey_InterventionFieldsBlock_to_PolicyCategory.html")
output_pdf  = os.path.join(output_dir, "Sankey_InterventionFieldsBlock_to_PolicyCategory.pdf")
output_png  = os.path.join(output_dir, "Sankey_InterventionFieldsBlock_to_PolicyCategory.png")

# ================================================================
# Farb-Definitionen (pastellig)
# ================================================================
policy_color_map = {
    "Decarbonization": "#76c893",
    "Innovation and Economic Transformation": "#74a9cf",
    "Social Infrastructure": "#e5989b",
    "Technical Assistance": "#b5b5b5",
    "Labour and Reskilling": "#b39ddb",
    "Mobility and Infrastructure": "#ffb482",
    "Local communities/tourism/culture and natural heritage": "#CCC27E",
}
default_color = "#cccccc"

# ================================================================
# Parameter (Layout/Lesbarkeit)
# ================================================================
TITLE = "JTF-Finances: Intervention fields → Policy Category Title (links aggregiert)"
BASE_FONT_SIZE = 11

# Sankey Node-Layout
NODE_THICKNESS = 16
NODE_PAD = 18

# Positionierung
X_LEFT = 0.05
X_RIGHT = 0.78  # etwas weiter links, damit rechts Platz für große Labels ist

# Rechte Labels als Annotationen
RIGHT_LABEL_X = 0.83      # x-Position der Annotationen (paper coords)
RIGHT_LABEL_FONT_SIZE = 18
RIGHT_LABEL_FONT_FAMILY = "Arial Black"  # falls nicht vorhanden: z.B. "Arial"

# Vertikale Platzierung
Y_LEFT = 0.50
Y_RIGHT_TOP, Y_RIGHT_BOTTOM = 0.18, 0.82

# Größe/Margins
FIG_WIDTH = 2100
FIG_HEIGHT = 900
MARGIN = dict(l=120, r=520, t=80, b=140)

LEFT_BLOCK_LABEL = "Intervention fields"

# ================================================================
# Daten laden + filtern
# ================================================================
df = pd.read_csv(input_path, encoding="utf-8-sig")
df = df[df["dimension_type"] == "Intervention Field"].copy()

col_intervention = "Intervention Field"
col_policy = "Policy Category Title"

df = df.dropna(subset=[col_intervention, col_policy]).copy()

# ================================================================
# Aggregation: EIN linker Block -> mehrere Policies rechts
# value = Anzahl einzigartiger Intervention Fields, die in die Policy fließen
# ================================================================
df_unique = df[[col_intervention, col_policy]].drop_duplicates().copy()

df_flow = (
    df_unique.groupby(col_policy, as_index=False)
             .agg(value=(col_intervention, "nunique"))
)

df_flow["source_label"] = LEFT_BLOCK_LABEL
df_flow["target_label"] = df_flow[col_policy].astype(str)
df_flow["link_color"] = df_flow["target_label"].map(policy_color_map).fillna(default_color)

# ================================================================
# Knotenlisten
# ================================================================
# Rechte Policies: Policy-Reihenfolge gemäß Farbmap, Rest danach
policy_order = list(policy_color_map.keys())
targets_all = df_flow["target_label"].unique().tolist()
targets = [t for t in policy_order if t in targets_all] + [t for t in targets_all if t not in policy_order]

sources = [LEFT_BLOCK_LABEL]
labels = sources + targets
label_to_index = {lab: i for i, lab in enumerate(labels)}

# Wir blenden alle Node-Labels aus und zeichnen rechts per Annotation (größer/fett)
display_labels = [""] * len(labels)

# Hover soll echte Labels zeigen
node_customdata = labels

# ================================================================
# Link-Indizes
# ================================================================
source_idx = df_flow["source_label"].map(label_to_index)
target_idx = df_flow["target_label"].map(label_to_index)

link_dict = dict(
    source=source_idx,
    target=target_idx,
    value=df_flow["value"].astype(float),
    color=df_flow["link_color"].tolist(),
    hovertemplate="Policy: %{target.label}<br>Count: %{value}<extra></extra>"
)

# ================================================================
# Node-Farben: links grau, rechts nach policy_color_map
# ================================================================
node_colors = []
for lab in labels:
    if lab == LEFT_BLOCK_LABEL:
        node_colors.append("#bdbdbd")
    else:
        node_colors.append(policy_color_map.get(lab, "#dddddd"))

# ================================================================
# Positionierung
# ================================================================
n_sources = len(sources)   # 1
n_targets = len(targets)

node_x = [X_LEFT] * n_sources + [X_RIGHT] * n_targets

def spaced_y(n, top, bottom):
    if n <= 1:
        return [0.5]
    step = (bottom - top) / (n - 1)
    return [top + i * step for i in range(n)]

node_y = [Y_LEFT] + spaced_y(n_targets, Y_RIGHT_TOP, Y_RIGHT_BOTTOM)

# ================================================================
# Sankey bauen
# ================================================================
fig = go.Figure(
    data=[
        go.Sankey(
            arrangement="snap",
            node=dict(
                pad=NODE_PAD,
                thickness=NODE_THICKNESS,
                line=dict(color="black", width=0.5),
                label=display_labels,
                color=node_colors,
                x=node_x,
                y=node_y,
                customdata=node_customdata,
                hovertemplate="%{customdata}<extra></extra>"
            ),
            link=link_dict
        )
    ]
)

# ================================================================
# Titel + Annotationen
# ================================================================
# Titel-Annotation
annotations = [
    dict(
        text=TITLE,
        x=0.5,
        y=0.99,
        xref="paper",
        yref="paper",
        xanchor="center",
        yanchor="bottom",
        showarrow=False,
        font=dict(size=15)
    )
]

# Linker Block-Label (wie eine "Achsenbeschriftung")
annotations.append(
    dict(
        text=LEFT_BLOCK_LABEL,
        x=X_LEFT - 0.03,
        y=0.5,
        xref="paper",
        yref="paper",
        xanchor="right",
        yanchor="middle",
        showarrow=False,
        font=dict(size=14),
        textangle=-90
    )
)

# Rechte Policy-Labels groß/fett als Annotationen
for i, pol in enumerate(targets):
    y = node_y[n_sources + i]
    annotations.append(
        dict(
            text=pol,
            x=RIGHT_LABEL_X,
            y=y,
            xref="paper",
            yref="paper",
            xanchor="left",
            yanchor="middle",
            showarrow=False,
            font=dict(
                size=RIGHT_LABEL_FONT_SIZE,
                family=RIGHT_LABEL_FONT_FAMILY
            )
        )
    )

fig.update_layout(
    font=dict(size=BASE_FONT_SIZE),
    width=FIG_WIDTH,
    height=FIG_HEIGHT,
    margin=MARGIN,
    annotations=annotations
)

# ================================================================
# Export
# ================================================================
fig.write_html(output_html)
print("HTML gespeichert:", output_html)

try:
    fig.write_image(output_pdf, format="pdf", scale=3)
    print("PDF gespeichert:", output_pdf)

    fig.write_image(output_png, format="png", scale=3)
    print("PNG gespeichert:", output_png)

except Exception as e:
    print("Export Fehler (PDF/PNG):", e)
    print("Hinweis: Für PDF/PNG brauchst du kaleido installiert: pip install -U kaleido")
