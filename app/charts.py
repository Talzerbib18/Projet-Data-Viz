"""Graphiques finaux (version corrigée après audit de la proposition IA).

Chaque fonction prend le DataFrame préparé (data/processed/titres.csv) et renvoie
une figure Plotly. Les mêmes fonctions servent à l'application Streamlit et à
l'export des images du journal de bord.

Charte (validée colorblind-safe, cf. journal) :
  NAVY   = lancement Netflix du semestre / focus
  MID    = lancement Netflix antérieur
  GREY   = catalogue sous licence / contexte
  ORANGE = baisse (réservé à l'alerte)
"""
from __future__ import annotations

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

NAVY, MID, GREY, ORANGE = "#1D3FA8", "#5F88E3", "#A9B0BB", "#E8710A"
INK, MUTED, GRID = "#1F2937", "#6B7280", "#E5E7EB"
FONT = "Inter, -apple-system, 'Segoe UI', Roboto, sans-serif"

ORIGINES = ["Lancement Netflix du semestre", "Lancement Netflix antérieur",
            "Catalogue sous licence (sans date)"]
COULEUR_ORIGINE = dict(zip(ORIGINES, [NAVY, MID, GREY]))
SEMESTRES = ["S2 2023", "S1 2024", "S2 2024", "S1 2025"]
LICENCE = ORIGINES[2]


# --------------------------------------------------------------------------- utils
def fr(x: float, dec: int = 1) -> str:
    """Format français : virgule décimale, espace fine pour les milliers."""
    s = f"{x:,.{dec}f}".replace(",", " ").replace(".", ",")
    return s


def millions(x: float) -> str:
    if x >= 1e6:
        return f"{fr(x / 1e6, 1)} M"
    return f"{fr(x / 1e3, 0)} k"


def _base(fig: go.Figure, titre: str, sous_titre: str, hauteur: int = 420,
          source: str = "Source : Netflix Engagement Reports (TidyTuesday 2025-07-29)") -> go.Figure:
    fig.update_layout(
        template="plotly_white",
        font=dict(family=FONT, size=13, color=INK),
        title=dict(text=f"<b>{titre}</b><br><span style='font-size:13px;color:{MUTED}'>{sous_titre}</span>",
                   x=0.012, xanchor="left", y=0.97, yanchor="top", font=dict(size=17)),
        height=hauteur, margin=dict(l=20, r=30, t=95, b=80),
        paper_bgcolor="white", plot_bgcolor="white",
        separators=", ",  # décimale virgule, milliers espace
        hoverlabel=dict(bgcolor="white", font=dict(family=FONT, size=12, color=INK), bordercolor=GRID),
        legend=dict(orientation="h", x=0, xanchor="left", y=1.0, yanchor="bottom",
                    font=dict(size=12), title_text="", traceorder="normal"),
    )
    fig.add_annotation(text=source, xref="paper", yref="paper", x=0, y=0, yshift=-58, yanchor="top",
                       xanchor="left", showarrow=False, font=dict(size=10, color=MUTED))
    fig.update_xaxes(gridcolor=GRID, zeroline=False, linecolor=GRID, tickfont=dict(color=MUTED),
                     title_font=dict(size=12, color=MUTED))
    fig.update_yaxes(gridcolor=GRID, zeroline=False, linecolor=GRID, tickfont=dict(color=INK))
    return fig


def filtrer_type(df: pd.DataFrame, typ: str) -> pd.DataFrame:
    return df if typ == "Tous" else df[df["type"].eq(typ)]


# ------------------------------------------------------------------- Q1 origine
def q1_origine(df: pd.DataFrame, typ: str = "Tous", mode: str = "part") -> go.Figure:
    """Décomposition d'un total dans le temps (cours S6, cat. 3.c) :
    proportions sur des périodes précises -> barres empilées 100 %."""
    d = filtrer_type(df, typ)
    h = (d.groupby(["semestre", "origine"])["hours_viewed"].sum()
         .unstack().reindex(index=SEMESTRES, columns=ORIGINES).fillna(0))
    tot = h.sum(axis=1)
    parts = h.div(tot, axis=0) * 100

    fig = go.Figure()
    for o in ORIGINES:
        if mode == "part":
            x, txt = parts[o], [f"{fr(v, 0)} %" for v in parts[o]]
        else:
            x, txt = h[o] / 1e9, [f"{fr(v / 1e9, 0)}" for v in h[o]]
        fig.add_bar(
            y=SEMESTRES, x=x, name=o, orientation="h", marker=dict(color=COULEUR_ORIGINE[o],
                                                                   line=dict(color="white", width=2)),
            text=txt, textposition="inside", insidetextanchor="middle",
            textfont=dict(color="white" if o != LICENCE else INK, size=13),
            customdata=np.c_[h[o] / 1e9, parts[o]],
            hovertemplate="<b>%{y}</b> · " + o + "<br>%{customdata[0]:.1f} Md d'heures"
                          "<br>%{customdata[1]:.1f} % du semestre<extra></extra>",
        )
    nouv = parts[ORIGINES[0]]
    lic = parts[LICENCE]
    titre = (f"Les nouveautés du semestre ne font qu'environ {fr(nouv.mean(), 0)} % des heures vues ; "
             f"le catalogue sous licence, près de {fr(lic.mean(), 0)} %")
    if mode == "part":
        sous = "Part des heures visionnées par origine du titre, par semestre (100 % = toutes les heures du semestre)"
        fig.update_xaxes(range=[0, 100], showticklabels=False, showgrid=False)
    else:
        sous = "Heures visionnées par origine du titre, en milliards d'heures"
        for s, t in tot.items():
            fig.add_annotation(x=t / 1e9, y=s, text=f"<b>{fr(t / 1e9, 0)} Md</b>", showarrow=False,
                               xanchor="left", xshift=6, font=dict(size=12, color=INK))
        fig.update_xaxes(range=[0, tot.max() / 1e9 * 1.12], title_text="Milliards d'heures")
    fig.update_layout(barmode="stack", bargap=0.35)
    fig.update_yaxes(autorange="reversed", showgrid=False)
    _base(fig, titre, sous, hauteur=400)
    fig.update_layout(title_font_size=16)
    return fig


# ------------------------------------------------------------ Q2 mondial/régional
def q2_stats(df: pd.DataFrame, typ: str = "Tous", inclure_licence: bool = False) -> pd.DataFrame:
    d = filtrer_type(df, typ)
    if not inclure_licence:
        d = d[d["origine"].ne(LICENCE)]
    g = d.groupby(["type", "mondial"])["views"]
    st = g.quantile([0.25, 0.5, 0.75, 0.9]).unstack()
    st.columns = ["p25", "p50", "p75", "p90"]
    st["n"] = g.size()
    return st.reset_index()


def q2_mondial(df: pd.DataFrame, typ: str = "Tous", inclure_licence: bool = False) -> go.Figure:
    """Distribution (cours S4) : médiane + intervalle interquartile + P90, une
    seule couleur (l'identité des groupes est portée par la position)."""
    st = q2_stats(df, typ, inclure_licence)
    st["label"] = st["type"] + "s · " + np.where(st["mondial"], "mondial", "régional")
    st = st.sort_values(["type", "mondial"], ascending=[True, False]).reset_index(drop=True)
    y = list(range(len(st)))[::-1]

    fig = go.Figure()
    for yi, r in zip(y, st.itertuples()):
        fig.add_shape(type="line", x0=r.p25, x1=r.p75, y0=yi, y1=yi,
                      line=dict(color=MID, width=10), layer="below")
        fig.add_shape(type="line", x0=r.p75, x1=r.p90, y0=yi, y1=yi,
                      line=dict(color=GREY, width=2, dash="dot"), layer="below")
    fig.add_scatter(x=st["p50"], y=y, mode="markers+text", marker=dict(color=NAVY, size=14,
                    line=dict(color="white", width=2)),
                    text=[f"<b>{millions(v)}</b>" for v in st["p50"]], textposition="top center",
                    textfont=dict(color=INK, size=12), name="Médiane",
                    customdata=np.c_[st["p25"] / 1e6, st["p75"] / 1e6, st["p90"] / 1e6, st["n"]],
                    hovertemplate="<b>%{text}</b> vues médianes<br>50 % des titres entre "
                                  "%{customdata[0]:.1f} M et %{customdata[1]:.1f} M"
                                  "<br>10 % des titres au-delà de %{customdata[2]:.1f} M"
                                  "<br>%{customdata[3]:,} titres·semestres<extra></extra>")
    fig.add_scatter(x=st["p90"], y=y, mode="markers", marker=dict(symbol="line-ns", color=MUTED, size=12,
                    line=dict(width=2, color=MUTED)), name="P90", hoverinfo="skip")
    # ratio mondial / régional par type
    for t in st["type"].unique():
        m = st[(st["type"] == t) & st["mondial"]]["p50"].iloc[0]
        r_ = st[(st["type"] == t) & ~st["mondial"]]["p50"].iloc[0]
        yi = y[st.index[(st["type"] == t) & ~st["mondial"]][0]]
        fig.add_annotation(x=np.log10(2.6e7), y=yi + 0.5, text=f"<b>×{fr(m / r_, 1)}</b><br>"
                           f"<span style='font-size:11px;color:{MUTED}'>médiane mondiale<br>vs régionale</span>",
                           showarrow=False, xanchor="center", font=dict(size=15, color=NAVY))
        if yi > 0:
            fig.add_hline(y=yi - 0.5, line=dict(color=GRID, width=1))

    ticks = [1e5, 3e5, 1e6, 3e6, 1e7]
    fig.update_xaxes(type="log", range=[np.log10(5e4), np.log10(4e7)], tickvals=ticks,
                     ticktext=["100 k", "300 k", "1 M", "3 M", "10 M"],
                     title_text="Vues par titre et par semestre — échelle logarithmique (×10 à chaque grand pas)")
    fig.update_yaxes(tickvals=y, ticktext=st["label"], showgrid=False, range=[-0.6, len(st) - 0.3])
    perim = "tous les titres (y compris catalogue sous licence)" if inclure_licence else "lancements Netflix uniquement"
    titre = ("Un titre mondial fait 1,5 à 2 fois plus de vues qu'un titre régional — l'écart est plus faible qu'il n'y paraît"
             if not inclure_licence else
             "Avec le catalogue sous licence, l'écart mondial/régional est gonflé : on compare surtout productions Netflix et licences")
    sous = (f"Point = médiane · barre = 50 % central des titres (P25–P75) · pointillé = jusqu'au P90 — {perim}, 4 semestres")
    fig.update_layout(showlegend=False)
    _base(fig, titre, sous, hauteur=430)
    fig.update_layout(title_font_size=16)
    return fig


# ------------------------------------------------------------------ Q3 saisons
def q3_paires(df: pd.DataFrame) -> pd.DataFrame:
    """Paires saison N-1 -> N comparées sur une fenêtre homogène :
    vues du semestre de lancement + semestre suivant (6 à 12 mois d'exposition).
    Seules les saisons lancées par Netflix entre S2 2023 et S2 2024 sont éligibles."""
    s = df[df["type"].eq("Série") & df["serie"].notna() & df["release_date"].notna()].copy()
    w = s[(s["report_idx"] == s["sortie_idx"]) | (s["report_idx"] == s["sortie_idx"] + 1)]
    a = (w.groupby(["serie", "saison", "sortie_idx"])
         .agg(vues=("views", "sum"), n=("report_idx", "nunique")).reset_index())
    a = a[a["sortie_idx"].between(0, 2) & a["n"].eq(2)]
    a = a.sort_values("vues").drop_duplicates(["serie", "saison"], keep="last")
    p = a.merge(a.assign(saison=a["saison"] + 1), on=["serie", "saison"], suffixes=("", "_prec"))
    p["delta"] = p["vues"] - p["vues_prec"]
    p["pct"] = p["vues"] / p["vues_prec"] - 1
    p["label"] = p["serie"] + " · S" + (p["saison"] - 1).astype(int).astype(str) + "→S" + p["saison"].astype(int).astype(str)
    return p.sort_values("vues_prec", ascending=False).reset_index(drop=True)


def q3_saisons(df: pd.DataFrame, top: int = 15) -> go.Figure:
    """Changement entre deux périodes (cours S4) : diagramme à flèches,
    absolu ET relatif côte à côte pour ne pas confondre écart et %."""
    p_all = q3_paires(df)
    p = p_all.head(top).iloc[::-1].reset_index(drop=True)
    y = list(range(len(p)))
    col = np.where(p["delta"] < 0, ORANGE, NAVY)

    fig = make_subplots(rows=1, cols=2, shared_yaxes=True, column_widths=[0.64, 0.36],
                        horizontal_spacing=0.03,
                        subplot_titles=("Vues (millions) : saison précédente → saison suivante",
                                        "Évolution en %"))
    for i, r in p.iterrows():
        fig.add_annotation(x=r.vues / 1e6, y=i, ax=r.vues_prec / 1e6, ay=i, xref="x", yref="y",
                           axref="x", ayref="y", showarrow=True, arrowhead=2, arrowsize=1.1,
                           arrowwidth=2.2, arrowcolor=col[i], text="")
    fig.add_scatter(x=p["vues_prec"] / 1e6, y=y, mode="markers", marker=dict(color=GREY, size=8),
                    name="Saison précédente", row=1, col=1,
                    customdata=np.c_[p["vues"] / 1e6, p["pct"] * 100], text=p["label"],
                    hovertemplate="<b>%{text}</b><br>Avant : %{x:.1f} M<br>Après : %{customdata[0]:.1f} M"
                                  "<br>%{customdata[1]:+.0f} %<extra></extra>")
    fig.add_bar(x=p["pct"] * 100, y=y, orientation="h", marker=dict(color=col), row=1, col=2,
                text=[f"{'+' if v > 0 else '−'}{fr(abs(v) * 100, 0)} %" for v in p["pct"]],
                textposition="outside", textfont=dict(size=11, color=INK), cliponaxis=False,
                hovertemplate="%{x:+.0f} %<extra></extra>", name="Évolution")
    fig.add_vline(x=0, line=dict(color=INK, width=1), row=1, col=2)

    med = p_all["pct"].median()
    hausse = (p_all["pct"] >= 0).sum()
    titre = (f"Une saison suivante perd en médiane {fr(abs(med) * 100, 0)} % de vues ; "
             f"seules {hausse} sur {len(p_all)} progressent")
    sous = (f"Vues cumulées sur le semestre de lancement + le suivant (fenêtre homogène) · "
            f"{len(p)} plus grosses séries affichées sur {len(p_all)} paires · "
            f"<span style='color:{ORANGE}'><b>orange = baisse</b></span>, "
            f"<span style='color:{NAVY}'><b>bleu = hausse</b></span>")
    xmax = max(p["vues"].max(), p["vues_prec"].max()) / 1e6 * 1.08
    fig.update_xaxes(range=[0, xmax], row=1, col=1)
    lim = max(abs(p["pct"].min()), p["pct"].max()) * 100 * 1.35
    fig.update_xaxes(range=[-lim, lim], showticklabels=False, showgrid=False, row=1, col=2)
    fig.update_yaxes(tickvals=y, ticktext=p["label"], showgrid=False, row=1, col=1)
    fig.update_layout(showlegend=False, bargap=0.35)
    _base(fig, titre, sous, hauteur=max(420, 110 + 28 * len(p)))
    fig.update_layout(title_font_size=16, margin=dict(t=120))
    for a in fig.layout.annotations:
        if a.text in ("Vues (millions) : saison précédente → saison suivante", "Évolution en %"):
            a.update(font=dict(size=12, color=MUTED), yshift=4)
    return fig


# --------------------------------------------------------------------- Q4 top
def q4_top(df: pd.DataFrame, semestre: str = "S1 2025", typ: str = "Tous",
           mesure: str = "views", n: int = 10) -> go.Figure:
    """Classement (cours S4) : barres horizontales triées, axe identique pour
    tous les semestres (garde-fou « axes synchronisés »)."""
    d = filtrer_type(df, typ)
    xmax = d.groupby("semestre")[mesure].apply(lambda s: s.nlargest(1).iloc[0]).max()
    x = d[d["semestre"].eq(semestre)]
    top = x.nlargest(n, mesure).iloc[::-1]
    part_top = x.nlargest(n, "hours_viewed")["hours_viewed"].sum() / x["hours_viewed"].sum() * 100
    unite = "vues" if mesure == "views" else "heures"

    fig = go.Figure()
    for o in ORIGINES:
        t = top[top["origine"].eq(o)]
        if t.empty:
            continue
        fig.add_bar(y=t["titre_court"] + np.where(t["type"].eq("Série"), "  ▪ série", ""),
                    x=t[mesure] / 1e6, orientation="h", name=o,
                    marker=dict(color=COULEUR_ORIGINE[o], line=dict(color="white", width=1)),
                    text=[millions(v) for v in t[mesure]], textposition="outside",
                    textfont=dict(color=INK, size=12), cliponaxis=False,
                    customdata=np.c_[t["hours_viewed"] / 1e6, t["views"] / 1e6, t["available_globally"]],
                    hovertemplate="<b>%{y}</b><br>%{customdata[1]:.1f} M de vues · "
                                  "%{customdata[0]:.0f} M d'heures<br>Mondial : %{customdata[2]}<extra></extra>")
    order = list(top["titre_court"] + np.where(top["type"].eq("Série"), "  ▪ série", ""))
    fig.update_yaxes(categoryorder="array", categoryarray=order, showgrid=False)
    fig.update_xaxes(range=[0, xmax / 1e6 * 1.15], showticklabels=False, showgrid=False)
    titre = f"{semestre} : les 10 premiers titres ne pèsent que {fr(part_top, 1)} % des heures vues"
    sous = (f"Top {n} par {unite} (en millions) · même échelle pour les 4 semestres, "
            f"pour comparer d'un semestre à l'autre")
    fig.update_layout(barmode="overlay", bargap=0.3)
    _base(fig, titre, sous, hauteur=460)
    fig.update_layout(title_font_size=16, margin=dict(t=120))
    return fig
