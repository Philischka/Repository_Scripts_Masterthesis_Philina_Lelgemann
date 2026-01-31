from pathlib import Path
import matplotlib.pyplot as plt

# ---------------------------------------------------------
# Paths
# ---------------------------------------------------------
txt_path = Path(
    "/Users/philina/Desktop/TUM/4. Semester/Masterarbeit/"
    "01_MA Vulnerability Framework/07_Visualizations/06_Adaptive_Capacity/"
    "04_Cofinance&ownamount/"
    "bubble_adaptive_capacity_vs_avg_cofinancing_rate_jtfshare_top15labels_trendline_OLS_summary.txt"
)

pdf_path = txt_path.with_suffix(".pdf")

# ---------------------------------------------------------
# Read TXT exactly as-is
# ---------------------------------------------------------
with open(txt_path, "r") as f:
    text = f.read()

# ---------------------------------------------------------
# Create PDF using matplotlib (monospaced, paper-style)
# ---------------------------------------------------------
fig = plt.figure(figsize=(8.27, 11.69))  # A4 size in inches
plt.axis("off")

plt.text(
    0.01,
    0.99,
    text,
    ha="left",
    va="top",
    family="monospace",   # VERY IMPORTANT: preserves table layout
    fontsize=9,
    wrap=True
)

plt.savefig(pdf_path, format="pdf", bbox_inches="tight")
plt.close()

print(f"PDF successfully created:\n{pdf_path}")
