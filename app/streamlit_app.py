"""Application Streamlit — Netflix : où investir pour maximiser l'engagement ?

Lancer en local :  streamlit run app/streamlit_app.py
"""
from pathlib import Path
import json

import pandas as pd
import streamlit as st

import charts as C

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "processed" / "titres.csv"

st.set_page_config(page_title="Netflix — où investir ?", page_icon="📊", layout="wide")


@st.cache_data
def charger() -> pd.DataFrame:
    if not DATA.exists():  # déploiement : on reconstruit à partir des CSV bruts
        import subprocess, sys
        subprocess.run([sys.executable, str(ROOT / "src" / "prep.py")], check=True)
    return pd.read_csv(DATA, parse_dates=["release_date"])


df = charger()
CFG = {"displaylogo": False, "modeBarButtonsToRemove": ["lasso2d", "select2d", "autoScale2d"],
       "locale": "fr"}

st.markdown(
    """
    <style>
      .block-container {padding-top: 2rem; max-width: 1200px;}
      .kpi {border:1px solid #E5E7EB;border-radius:10px;padding:14px 16px;background:#fff}
      .kpi .v {font-size:1.7rem;font-weight:700;color:#1F2937;line-height:1.1}
      .kpi .l {font-size:.85rem;color:#6B7280;margin-top:4px}
      .reco {border-left:4px solid #1D3FA8;background:#F5F7FD;padding:10px 14px;border-radius:4px}
    </style>
    """,
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------- en-tête
st.title("Netflix : sur quoi miser pour maximiser l'engagement ?")
st.markdown(
    "**Destinataire :** direction des programmes (cas d'étude) · **Intention :** éclairer une "
    "décision d'investissement · **Données :** Netflix Engagement Reports, S2 2023 → S1 2025 "
    f"({C.fr(len(df), 0)} titres×semestres, {C.fr(df.hours_viewed.sum() / 1e9, 0)} milliards d'heures)"
)

nouv = df[df.origine.eq(C.ORIGINES[0])].hours_viewed.sum() / df.hours_viewed.sum()
lic = df[df.origine.eq(C.LICENCE)].hours_viewed.sum() / df.hours_viewed.sum()
paires = C.q3_paires(df)
st2 = C.q2_stats(df)
ratio_series = (st2[(st2.type == "Série") & st2.mondial].p50.iloc[0]
                / st2[(st2.type == "Série") & ~st2.mondial].p50.iloc[0])

k = st.columns(4)
kpis = [
    (f"{C.fr(nouv * 100, 0)} %", "des heures viennent des nouveautés du semestre"),
    (f"{C.fr(lic * 100, 0)} %", "viennent du catalogue sous licence"),
    (f"×{C.fr(ratio_series, 1)}", "vues médianes d'une série mondiale vs régionale"),
    (f"−{C.fr(abs(paires.pct.median()) * 100, 0)} %", "de vues en médiane pour une saison suivante"),
]
for col, (v, l) in zip(k, kpis):
    col.markdown(f"<div class='kpi'><div class='v'>{v}</div><div class='l'>{l}</div></div>",
                 unsafe_allow_html=True)

st.write("")
typ = st.segmented_control("Périmètre", ["Tous", "Film", "Série"], default="Tous",
                           help="S'applique aux questions 1, 2 et 4 (la question 3 ne concerne que les séries).")
typ = typ or "Tous"

t1, t2, t3, t4, t5 = st.tabs(["1 · Nouveautés vs catalogue", "2 · Mondial vs régional",
                              "3 · Saisons suivantes", "4 · Titres dominants", "Méthode & données"])

# ---------------------------------------------------------------------------- Q1
with t1:
    st.subheader("Quelle part des heures vues vient des nouveautés plutôt que du catalogue ?")
    mode = st.radio("Afficher", ["Parts (%)", "Volumes (milliards d'heures)"], horizontal=True,
                    label_visibility="collapsed")
    st.plotly_chart(C.q1_origine(df, typ, "part" if mode.startswith("Parts") else "abs"),
                    width="stretch", config=CFG)
    st.markdown(
        "<div class='reco'><b>À retenir.</b> La part des nouveautés est stable (~1/5) d'un semestre à "
        "l'autre : l'engagement repose aux 4/5 sur le <b>stock</b> — titres Netflix plus anciens et "
        "catalogue sous licence. Renouveler les licences des titres qui tournent est aussi "
        "stratégique que produire.</div>", unsafe_allow_html=True)
    with st.expander("Comment lire / limites"):
        st.markdown(
            "- *Nouveauté* = titre lancé par Netflix pendant le semestre observé.\n"
            "- La date de sortie n'est renseignée que pour les lancements Netflix : les titres **sans date** "
            "sont le catalogue **sous licence** (ex. *Minions*, *Suits*, *Prison Break*). La catégorie reste "
            "visible plutôt que d'être exclue (garde-fou « données manquantes »).\n"
            "- Barres empilées à 100 % : recommandées pour comparer des proportions sur des périodes "
            "précises (4 semestres). Le mode *Volumes* montre aussi le total.")

# ---------------------------------------------------------------------------- Q2
with t2:
    st.subheader("Les titres disponibles mondialement font-ils plus de vues que les titres régionaux ?")
    incl = st.toggle("Inclure le catalogue sous licence (comparaison biaisée, pour démonstration)", value=False)
    st.plotly_chart(C.q2_mondial(df, typ, incl), width="stretch", config=CFG)
    st.markdown(
        "<div class='reco'><b>À retenir.</b> À origine égale (lancements Netflix), la diffusion mondiale "
        "s'accompagne d'environ <b>1,5× (films) à 2× (séries)</b> plus de vues médianes — mais les "
        "distributions se chevauchent largement : un titre régional bien ciblé peut surpasser un titre "
        "mondial moyen. Corrélation ≠ causalité (budget, marketing, langue non observés).</div>",
        unsafe_allow_html=True)
    with st.expander("Comment lire / limites"):
        st.markdown(
            "- Point = médiane ; barre épaisse = 50 % central des titres ; pointillé jusqu'au 90ᵉ centile.\n"
            "- **Échelle logarithmique** : les vues vont de 100 k à plus de 100 M ; une échelle linéaire écraserait "
            "90 % des titres contre zéro. Pas de barres ici, donc pas d'obligation de partir de zéro.\n"
            "- Les vues Netflix sont arrondies à 100 k près : la médiane est préférée à la moyenne, "
            "tirée par quelques succès.")

# ---------------------------------------------------------------------------- Q3
with t3:
    st.subheader("Les saisons suivantes d'une série conservent-elles leur audience ?")
    n_max = len(paires)
    top = st.slider("Nombre de séries affichées (les plus regardées)", 5, n_max, min(15, n_max))
    st.plotly_chart(C.q3_saisons(df, top), width="stretch", config=CFG)
    st.markdown(
        f"<div class='reco'><b>À retenir.</b> La règle est l'érosion : en médiane −"
        f"{C.fr(abs(paires.pct.median()) * 100, 0)} % de vues d'une saison à l'autre, et seules "
        f"{(paires.pct >= 0).sum()} séries sur {len(paires)} progressent (surtout jeunesse : "
        "<i>Gabby's Dollhouse</i>, <i>CoComelon</i>). Un renouvellement doit être budgété sur une "
        "audience en baisse.</div>", unsafe_allow_html=True)
    with st.expander("Comment lire / limites"):
        st.markdown(
            "- Flèche : de la saison précédente (point gris) à la suivante ; panneau de droite = variation en %, "
            "pour ne pas confondre *plus grand écart* et *plus grand %* (diagramme à flèches du cours).\n"
            "- **Fenêtre homogène** : vues du semestre de lancement + du semestre suivant, pour chaque saison. "
            "La proposition initiale de l'IA comparait le seul semestre de lancement : une saison sortie le 27 juin "
            "n'avait que 3 jours d'exposition.\n"
            "- Seules les saisons lancées par Netflix entre S2 2023 et S2 2024, dont la saison précédente est "
            "aussi dans la fenêtre, sont comparables ({} paires).".format(n_max))
    with st.expander("Voir le tableau des paires"):
        t = paires[["label", "vues_prec", "vues", "pct"]].copy()
        t.columns = ["Série", "Vues saison précédente", "Vues saison suivante", "Évolution"]
        st.dataframe(t, hide_index=True, width="stretch",
                     column_config={"Vues saison précédente": st.column_config.NumberColumn(format="%d"),
                                    "Vues saison suivante": st.column_config.NumberColumn(format="%d"),
                                    "Évolution": st.column_config.NumberColumn(format="percent")})

# ---------------------------------------------------------------------------- Q4
with t4:
    st.subheader("Quels titres dominent chaque semestre ?")
    c1, c2 = st.columns([3, 2])
    sem = c1.segmented_control("Semestre", C.SEMESTRES, default="S1 2025") or "S1 2025"
    mes = c2.radio("Mesure", ["Vues", "Heures"], horizontal=True,
                   help="Vues = heures ÷ durée du titre : neutralise l'avantage des séries longues.")
    st.plotly_chart(C.q4_top(df, sem, typ, "views" if mes == "Vues" else "hours_viewed"),
                    width="stretch", config=CFG)
    st.markdown(
        "<div class='reco'><b>À retenir.</b> Les têtes d'affiche sont presque toutes des lancements Netflix "
        "du semestre, mais le top 10 ne représente qu'environ 5 % des heures : l'engagement est "
        "une affaire de <b>longue traîne</b>, ce qui rejoint la question 1.</div>", unsafe_allow_html=True)

# --------------------------------------------------------------------- méthode
with t5:
    st.subheader("Méthode, qualité des données et charte")
    q = json.loads((ROOT / "data" / "processed" / "qualite.json").read_text())
    st.markdown(f"""
**Source.** Netflix *What We Watched* Engagement Reports, 4 semestres (S2 2023 → S1 2025), via TidyTuesday 2025-07-29.
Chaque ligne = un titre × un semestre.

**Nettoyage** (`src/prep.py`) : {q['lignes_parasites_supprimees']} lignes d'en-tête Excel répétées supprimées,
{q['lignes_sans_titre_ou_heures']} lignes vides, {q['doublons_stricts_supprimes']} doublon strict ;
{q['lignes_finales']} lignes finales. Durées converties en heures, dates typées.

**Variable construite « origine ».** `release_date` est absente pour {C.fr(q['date_manquante_pct_lignes'], 0)} % des lignes.
L'exploration montre qu'elle n'est renseignée que pour les lancements Netflix ; les titres sans date sont le catalogue
sous licence. On en fait une catégorie explicite plutôt qu'un « manquant ».

**Charte.** Bleu foncé = nouveauté / focus ; bleu moyen = lancement Netflix antérieur ; gris = catalogue sous licence /
contexte ; orange = baisse uniquement. Palette vérifiée pour le daltonisme (bleu/orange, pas de rouge/vert).
Mêmes couleurs = même sens dans tous les onglets.

**Limites.** Pas de causalité ; « vues » = heures ÷ durée (pas des spectateurs uniques) ; valeurs arrondies par Netflix.
""")
    st.download_button("Télécharger les données préparées (CSV)", DATA.read_bytes(),
                       file_name="netflix_titres_prepares.csv", mime="text/csv")
