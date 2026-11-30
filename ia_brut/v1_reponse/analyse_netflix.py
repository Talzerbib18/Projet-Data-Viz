"""Netflix Engagement Reports 2023 S2 – 2025 S1 : quatre visualisations.

Installation : pip install pandas numpy matplotlib
Exécution   : python analyse_netflix.py
Placer movies.csv et shows.csv dans le même dossier que ce script.
Les graphiques PNG et les données agrégées CSV sont créés dans netflix_resultats/.
"""
from pathlib import Path
import re

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")  # Fonctionne sans écran graphique
import matplotlib.pyplot as plt
from matplotlib.patches import Patch

BASE = Path(__file__).resolve().parent
OUT = BASE / "netflix_resultats"
OUT.mkdir(exist_ok=True)

REPORTS = ["2023Jul-Dec", "2024Jan-Jun", "2024Jul-Dec", "2025Jan-Jun"]
LABELS = {
    "2023Jul-Dec": "S2 2023",
    "2024Jan-Jun": "S1 2024",
    "2024Jul-Dec": "S2 2024",
    "2025Jan-Jun": "S1 2025",
}
DATES = {
    "2023Jul-Dec": ("2023-07-01", "2023-12-31"),
    "2024Jan-Jun": ("2024-01-01", "2024-06-30"),
    "2024Jul-Dec": ("2024-07-01", "2024-12-31"),
    "2025Jan-Jun": ("2025-01-01", "2025-06-30"),
}
CATEGORIES = ["Nouveautés datées", "Catalogue daté", "Date inconnue"]
PALETTE = plt.rcParams["axes.prop_cycle"].by_key()["color"]
plt.rcParams.update({
    "font.size": 11,
    "axes.titlesize": 15,
    "axes.titleweight": "bold",
    "figure.facecolor": "white",
    "axes.spines.top": False,
    "axes.spines.right": False,
    "savefig.facecolor": "white",
})


def enregistrer(fig, nom):
    chemin = OUT / nom
    fig.savefig(chemin, dpi=170, bbox_inches="tight")
    plt.close(fig)
    print("Graphique :", chemin)


def charger():
    jeux = []
    for nom, typ in [("movies.csv", "Film"), ("shows.csv", "Série")]:
        data = pd.read_csv(BASE / nom)
        data["type"] = typ
        jeux.append(data)
    df = pd.concat(jeux, ignore_index=True)
    # Supprimer les lignes de présentation et les valeurs critiques invalides.
    df = df.loc[
        df["report"].isin(REPORTS)
        & df["title"].notna()
        & df["hours_viewed"].notna()
        & df["views"].notna()
        & df["available_globally"].isin(["Yes", "No"])
    ].copy()
    df["release_date"] = pd.to_datetime(df["release_date"], errors="coerce")
    df["hours_viewed"] = pd.to_numeric(df["hours_viewed"], errors="coerce")
    df["views"] = pd.to_numeric(df["views"], errors="coerce")
    df = df.loc[df["hours_viewed"].ge(0) & df["views"].gt(0)].copy()
    df["report"] = pd.Categorical(df["report"], REPORTS, ordered=True)
    return df


def question_1(df):
    temp = df.copy()
    temp["groupe"] = "Date inconnue"
    for report, (debut, fin) in DATES.items():
        sem = temp["report"].eq(report)
        temp.loc[sem & temp["release_date"].between(debut, fin), "groupe"] = "Nouveautés datées"
        temp.loc[sem & temp["release_date"].lt(pd.Timestamp(debut)), "groupe"] = "Catalogue daté"

    heures = temp.groupby(["report", "groupe"], observed=True)["hours_viewed"].sum()
    heures = heures.unstack(fill_value=0).reindex(index=REPORTS, columns=CATEGORIES, fill_value=0)
    parts = heures.div(heures.sum(axis=1), axis=0).mul(100)
    parts.to_csv(OUT / "q1_parts_heures_pct.csv", float_format="%.3f")

    fig, ax = plt.subplots(figsize=(12, 5.5))
    y = np.arange(len(REPORTS))
    gauche = np.zeros(len(REPORTS))
    for idx, cat in enumerate(CATEGORIES):
        valeurs = parts[cat].to_numpy()
        ax.barh(y, valeurs, left=gauche, height=0.63, label=cat, color=PALETTE[idx])
        for j, (v, g) in enumerate(zip(valeurs, gauche)):
            if v >= 7:
                ax.text(g + v / 2, j, f"{v:.1f} %".replace(".", ","),
                        ha="center", va="center", color="white", fontweight="bold", fontsize=12)
        gauche += valeurs
    ax.set_yticks(y, [LABELS[r] for r in REPORTS])
    ax.invert_yaxis()
    ax.set_xlim(0, 100)
    ax.set_xlabel("Part des heures visionnées (%)")
    fig.suptitle("1. Nouveautés, catalogue et dates manquantes", y=0.99,
                 fontsize=17, fontweight="bold")
    fig.legend(loc="upper center", bbox_to_anchor=(0.5, 0.90), ncol=3, frameon=False)
    fig.text(0.03, 0.01,
             "Classification selon release_date. Une date absente ne signifie pas « ancien titre ». ",
             fontsize=9)
    fig.tight_layout(rect=(0, 0.06, 1, 0.80))
    enregistrer(fig, "01_nouveautes_catalogue.png")
    return parts


def question_2(df):
    medianes = (df.groupby(["report", "type", "available_globally"], observed=True)
                .agg(nombre_titres=("views", "size"), vues_medianes=("views", "median"),
                     vues_moyennes=("views", "mean"))
                .reset_index())
    medianes.to_csv(OUT / "q2_global_vs_regional.csv", index=False)

    fig, axs = plt.subplots(1, 2, figsize=(14, 6), sharey=True)
    indices = np.arange(len(REPORTS))
    largeur = 0.34
    for ax, typ in zip(axs, ["Film", "Série"]):
        g = medianes.loc[medianes["type"].eq(typ)]
        for i, (val, titre) in enumerate([("No", "Régional"), ("Yes", "Mondial")]):
            dd = (g.loc[g["available_globally"].eq(val)]
                  .set_index("report").reindex(REPORTS))
            ys = dd["vues_medianes"].to_numpy() / 1e6
            xs = indices + (i - 0.5) * largeur
            rects = ax.bar(xs, ys, width=largeur, label=titre, color=PALETTE[i])
            ax.bar_label(rects, fmt="%.1f", padding=3, fontsize=10)
        ax.set_xticks(indices, [LABELS[r] for r in REPORTS])
        ax.set_title(typ + "s")
        ax.set_ylim(0, 1.3)
        ax.grid(axis="y", alpha=0.17)
        ax.set_axisbelow(True)
    axs[0].set_ylabel("Vues médianes par titre (millions)")
    axs[0].legend(loc="upper left", frameon=False)
    fig.suptitle("2. Les titres mondiaux ont-ils davantage de vues ?", fontsize=17, fontweight="bold")
    fig.text(0.025, 0.015,
             "Médianes par titre et par semestre ; pas d'ajustement sur le budget, le marketing ou les territoires.", fontsize=9)
    fig.tight_layout(rect=(0, 0.04, 1, 0.96))
    enregistrer(fig, "02_mondial_regional.png")
    return medianes


def question_3(df):
    series = df.loc[df["type"].eq("Série")].copy()
    # Le format source est « Nom: Season N » avec parfois une traduction après « // ».
    morceaux = series["title"].str.extract(r"^(.*?):\s*Season\s*(\d+)(?:\s*//.*)?$", flags=re.I)
    series["serie"] = morceaux[0].str.strip()
    series["saison"] = pd.to_numeric(morceaux[1], errors="coerce")
    series = series.loc[series["serie"].notna() & series["saison"].between(1, 40)].copy()
    series["est_lancement"] = False
    for report, (debut, fin) in DATES.items():
        mask = series["report"].eq(report) & series["release_date"].between(debut, fin)
        series.loc[mask, "est_lancement"] = True

    # Retenir une seule ligne par série et saison : des éditions homonymes existent.
    lancements = (series.loc[series["est_lancement"]]
                  .sort_values("views", ascending=False)
                  .drop_duplicates(["serie", "saison"]))
    lancements = lancements[["serie", "saison", "views", "release_date", "report"]].copy()
    lancements["saison_precedente"] = lancements["saison"] - 1

    paires = lancements.merge(
        lancements,
        left_on=["serie", "saison_precedente"],
        right_on=["serie", "saison"],
        suffixes=("_suivante", "_precedente"),
    )
    paires = paires.loc[paires["release_date_suivante"] > paires["release_date_precedente"]].copy()
    paires["ratio"] = paires["views_suivante"] / paires["views_precedente"]
    paires.to_csv(OUT / "q3_saisons_consecutives.csv", index=False)

    mediane = paires["ratio"].median()
    stables = paires["ratio"].ge(1).mean()
    fig, ax = plt.subplots(figsize=(11.5, 8.5))
    for idx, (condition, legende) in enumerate([
        (paires["ratio"].lt(1), "Saison suivante : moins de vues"),
        (paires["ratio"].ge(1), "Saison suivante : autant ou plus"),
    ]):
        v = paires.loc[condition]
        ax.scatter(v["views_precedente"] / 1e6, v["views_suivante"] / 1e6,
                   s=55, alpha=0.78, label=legende, color=PALETTE[idx])
    limite_min = max(0.06, min(paires["views_precedente"].min(),
                                 paires["views_suivante"].min()) / 1e6 * 0.7)
    limite_max = max(paires["views_precedente"].max(), paires["views_suivante"].max()) / 1e6 * 1.35
    diagonale = np.geomspace(limite_min, limite_max, 300)
    ax.plot(diagonale, diagonale, "--", linewidth=1.3, color="black", label="100 % de conservation")
    ax.set_xscale("log")
    ax.set_yscale("log")
    ax.set_xlim(limite_min, limite_max)
    ax.set_ylim(limite_min, limite_max)
    ax.set_xlabel("Saison précédente : vues au semestre de lancement (millions)")
    ax.set_ylabel("Saison suivante : vues au semestre de lancement (millions)")
    ax.set_title(f"3. Saisons consécutives : {len(paires)} comparaisons\n"
                 f"Ratio médian = {mediane:.0%}  |  {stables:.0%} atteignent au moins la saison précédente")
    for nom in ["Squid Game", "The Lincoln Lawyer", "Virgin River", "Love Is Blind"]:
        g = paires[paires["serie"].eq(nom)].sort_values("views_precedente", ascending=False)
        if len(g):
            ligne = g.iloc[0]
            ax.annotate(nom, (ligne["views_precedente"] / 1e6, ligne["views_suivante"] / 1e6),
                        xytext=(6, 6), textcoords="offset points", fontsize=9)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.grid(alpha=0.15, which="major")
    fig.text(0.05, 0.012,
             "Attention : exposition inégale au sein des semestres, arrondis Netflix et échantillon de saisons datées.",
             fontsize=9)
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    enregistrer(fig, "03_retention_saisons.png")
    return paires


def question_4(df):
    # Top 8 TOUS genres confondus (pas 8 films + 8 séries).
    tops = (df.sort_values("views", ascending=False)
            .groupby("report", observed=True, group_keys=False)
            .head(8).copy())
    tops["rang"] = tops.groupby("report", observed=True)["views"].rank(method="first", ascending=False).astype(int)
    tops.sort_values(["report", "rang"]).to_csv(OUT / "q4_top8_vues.csv", index=False)

    fig, axes = plt.subplots(2, 2, figsize=(19, 12), constrained_layout=True)
    for ax, report in zip(axes.flatten(), REPORTS):
        g = tops.loc[tops["report"].eq(report)].sort_values("views", ascending=True)
        xs = g["views"].to_numpy() / 1e6
        titres_courts = [str(t).split(" // ")[0] for t in g["title"]]
        ns = [t if len(t) <= 35 else t[:32] + "…" for t in titres_courts]
        cols = [PALETTE[0] if t == "Film" else PALETTE[1] for t in g["type"]]
        barres = ax.barh(ns, xs, color=cols, height=0.74)
        ax.bar_label(barres, fmt="%.1f", padding=3, fontsize=9)
        ax.set_xlim(0, max(xs) * 1.20)
        ax.set_title(LABELS[report], fontsize=16)
        ax.set_xlabel("Vues (millions)")
        ax.tick_params(axis="y", labelsize=9)
        ax.grid(axis="x", alpha=0.15)
        ax.set_axisbelow(True)
    fig.suptitle("4. Top 8 des titres, par semestre (classement en vues)", fontsize=19, fontweight="bold")
    fig.legend(handles=[Patch(facecolor=PALETTE[0], label="Film"),
                        Patch(facecolor=PALETTE[1], label="Série")],
               loc="upper center", bbox_to_anchor=(0.5, 0.965), ncol=2, frameon=False)
    enregistrer(fig, "04_tops_semestres.png")
    return tops


def main():
    df = charger()
    print(f"{len(df):,} lignes exploitables, {len(REPORTS)} semestres")
    parts = question_1(df)
    medianes = question_2(df)
    paires = question_3(df)
    tops = question_4(df)
    print("\nParts de nouveautés (%):", parts["Nouveautés datées"].round(1).to_dict())
    print("Ratio médian saisons successives :", f"{paires['ratio'].median():.1%}",
          "sur", len(paires), "paires")
    print("\nLeaders en vues :")
    for report in REPORTS:
        ligne = tops.loc[tops["report"].eq(report)].nlargest(1, "views").iloc[0]
        print(f"  {LABELS[report]} : {ligne['title']} — {ligne['views']/1e6:.1f} M")
    print("\nRésultats enregistrés dans :", OUT)


if __name__ == "__main__":
    main()
