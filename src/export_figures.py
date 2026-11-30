"""Exporte les graphiques finaux en PNG (journal de bord + soutenance).

Usage : python src/export_figures.py
"""
from pathlib import Path
import sys

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "app"))
import charts  # noqa: E402

OUT = ROOT / "livrables" / "figures"
OUT.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(ROOT / "data" / "processed" / "titres.csv", parse_dates=["release_date"])

figs = {
    "q1_origine.png": charts.q1_origine(df),
    "q2_mondial.png": charts.q2_mondial(df),
    "q2_mondial_avec_licence.png": charts.q2_mondial(df, inclure_licence=True),
    "q3_saisons.png": charts.q3_saisons(df, top=15),
    "q4_top_s1_2025.png": charts.q4_top(df, "S1 2025"),
}
for nom, fig in figs.items():
    fig.update_layout(width=1100)
    fig.write_image(OUT / nom, scale=2)
    print("ok", nom)
