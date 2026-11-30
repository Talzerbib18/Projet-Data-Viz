"""Préparation des données Netflix Engagement Report (TidyTuesday 2025-07-29).

Entrée  : data/raw/movies.csv, data/raw/shows.csv
Sortie  : data/processed/titres.csv  (une ligne = un titre x un semestre)
          data/processed/qualite.json (journal des contrôles qualité)

Usage : python src/prep.py
"""
from __future__ import annotations

import json
import re
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
OUT = ROOT / "data" / "processed"

REPORTS = ["2023Jul-Dec", "2024Jan-Jun", "2024Jul-Dec", "2025Jan-Jun"]
LABELS = {"2023Jul-Dec": "S2 2023", "2024Jan-Jun": "S1 2024",
          "2024Jul-Dec": "S2 2024", "2025Jan-Jun": "S1 2025"}
STARTS = pd.to_datetime(["2023-07-01", "2024-01-01", "2024-07-01", "2025-01-01"])

ORIGINE_NOUV = "Lancement Netflix du semestre"
ORIGINE_ANT = "Lancement Netflix antérieur"
ORIGINE_LIC = "Catalogue sous licence (sans date)"


def runtime_hours(txt: str) -> float | None:
    """'1H 54M 0S' -> 1.9"""
    if not isinstance(txt, str):
        return None
    m = re.match(r"(\d+)H\s*(\d+)M", txt)
    return int(m[1]) + int(m[2]) / 60 if m else None


def semestre_index(d: pd.Timestamp) -> int:
    """Index du semestre de sortie (-1 = avant S2 2023)."""
    if pd.isna(d):
        return -99
    idx = [i for i, s in enumerate(STARTS) if d >= s]
    return max(idx) if idx else -1


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    qualite: dict = {}
    frames = []
    for fichier, typ in [("movies.csv", "Film"), ("shows.csv", "Série")]:
        d = pd.read_csv(RAW / fichier)
        qualite[f"{typ}_lignes_brutes"] = len(d)
        d["type"] = typ
        frames.append(d)
    df = pd.concat(frames, ignore_index=True)

    # 1. Lignes parasites : en-têtes Excel répétés et lignes vides
    parasites = ~df["report"].isin(REPORTS) | df["available_globally"].isin(["Available Globally?"])
    qualite["lignes_parasites_supprimees"] = int(parasites.sum())
    df = df[~parasites].copy()
    vides = df["title"].isna() | df["hours_viewed"].isna()
    qualite["lignes_sans_titre_ou_heures"] = int(vides.sum())
    df = df[~vides].copy()

    # 2. Doublons exacts titre x semestre x type (homonymes Netflix : on garde tout
    #    sauf les doublons stricts)
    dup = df.duplicated(["type", "report", "title", "hours_viewed"])
    qualite["doublons_stricts_supprimes"] = int(dup.sum())
    df = df[~dup].copy()

    # 3. Typage
    df["release_date"] = pd.to_datetime(df["release_date"], errors="coerce")
    df["hours_viewed"] = pd.to_numeric(df["hours_viewed"], errors="coerce")
    df["views"] = pd.to_numeric(df["views"], errors="coerce")
    df["runtime_h"] = df["runtime"].map(runtime_hours)
    qualite["vues_manquantes"] = int(df["views"].isna().sum())
    qualite["date_manquante_pct_lignes"] = round(df["release_date"].isna().mean() * 100, 1)

    # 4. Variables dérivées
    df["semestre"] = df["report"].map(LABELS)
    df["report_idx"] = df["report"].map({r: i for i, r in enumerate(REPORTS)})
    df["sortie_idx"] = df["release_date"].map(semestre_index)
    df["mondial"] = df["available_globally"].eq("Yes")

    # Constat d'exploration : release_date n'est renseignée que pour les titres
    # lancés par Netflix (originaux / exclusivités). Absente = catalogue sous licence
    # (Minions, Suits, Prison Break...). Ce n'est pas une donnée "perdue" mais
    # une information structurelle.
    df["origine"] = ORIGINE_LIC
    df.loc[df["release_date"].notna(), "origine"] = ORIGINE_ANT
    df.loc[df["sortie_idx"].eq(df["report_idx"]), "origine"] = ORIGINE_NOUV

    saison = df["title"].str.extract(r"^(.*?):\s*Season\s*(\d+)(?:\s*//.*)?$", flags=re.I)
    df["serie"] = saison[0].str.strip()
    df["saison"] = pd.to_numeric(saison[1], errors="coerce")
    df.loc[df["type"].ne("Série"), ["serie", "saison"]] = None
    df["titre_court"] = df["title"].str.split(" // ").str[0]

    cols = ["type", "report", "semestre", "report_idx", "title", "titre_court",
            "available_globally", "mondial", "release_date", "sortie_idx", "origine",
            "hours_viewed", "views", "runtime_h", "serie", "saison"]
    df = df[cols].sort_values(["report_idx", "hours_viewed"], ascending=[True, False])
    df.to_csv(OUT / "titres.csv", index=False)

    qualite["lignes_finales"] = len(df)
    qualite["heures_totales_md"] = round(df["hours_viewed"].sum() / 1e9, 1)
    (OUT / "qualite.json").write_text(json.dumps(qualite, indent=2, ensure_ascii=False))
    print(json.dumps(qualite, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
