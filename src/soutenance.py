"""Génère le support de soutenance (livrables/Soutenance.pptx), 7 slides, ~7 min.

Usage : python src/soutenance.py  (après export_figures.py)
Les notes de l'orateur contiennent le texte à dire.
"""
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
IA = ROOT / "ia_brut" / "v1_reponse" / "netflix_resultats"
FIG = ROOT / "livrables" / "figures"
OUT = ROOT / "livrables" / "Soutenance.pptx"

NAVY = RGBColor(0x1D, 0x3F, 0xA8)
INK = RGBColor(0x1F, 0x29, 0x37)
MUTED = RGBColor(0x6B, 0x72, 0x80)
ORANGE = RGBColor(0xE8, 0x71, 0x0A)
LIGHT = RGBColor(0xF3, 0xF4, 0xF6)

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
W, H = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


def text(slide, x, y, w, h, txt, size=18, bold=False, color=INK, align=None):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    lines = txt if isinstance(txt, list) else [txt]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        r = p.add_run()
        r.text = line
        r.font.size, r.font.bold, r.font.color.rgb = Pt(size), bold, color
        r.font.name = "Calibri"
        p.space_after = Pt(6)
        if align:
            p.alignment = align
    return tb


def header(slide, kicker, titre):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, Inches(0.12))
    bar.fill.solid(); bar.fill.fore_color.rgb = NAVY; bar.line.fill.background()
    text(slide, Inches(0.6), Inches(0.35), Inches(12), Inches(0.4), kicker, 14, True, NAVY)
    text(slide, Inches(0.6), Inches(0.7), Inches(12.2), Inches(1.0), titre, 26, True, INK)


def image(slide, path, x, y, w=None, h=None):
    return slide.shapes.add_picture(str(path), x, y, width=w, height=h)


def label(slide, x, y, w, txt, color=MUTED):
    text(slide, x, y, w, Inches(0.35), txt, 12, True, color)


def notes(slide, txt):
    slide.notes_slide.notes_text_frame.text = txt


def callout(slide, x, y, w, h, txt, size=15):
    box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    box.fill.solid(); box.fill.fore_color.rgb = LIGHT; box.line.fill.background()
    edge = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(0.08), h)
    edge.fill.solid(); edge.fill.fore_color.rgb = NAVY; edge.line.fill.background()
    t = text(slide, x + Inches(0.2), y + Inches(0.1), w - Inches(0.3), h - Inches(0.2), txt, size)
    return t


# 1. Titre ------------------------------------------------------------------
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
bg.fill.solid(); bg.fill.fore_color.rgb = NAVY; bg.line.fill.background()
text(s, Inches(0.8), Inches(2.0), Inches(11.5), Inches(1.5),
     "Netflix : sur quoi miser pour maximiser l'engagement ?", 40, True, RGBColor(255, 255, 255))
text(s, Inches(0.8), Inches(3.6), Inches(11.5), Inches(1.4),
     ["Nouveautés ou catalogue · mondial ou régional · nouvelles séries ou suites",
      "Application interactive Streamlit + audit critique d'une proposition IA"], 20, False,
     RGBColor(0xDB, 0xE4, 0xFB))
text(s, Inches(0.8), Inches(6.3), Inches(11.5), Inches(0.5),
     "Projet Dataviz & IA · M2 MIAGE Paris-Dauphine · [Nom Prénom]", 14, False, RGBColor(0xDB, 0xE4, 0xFB))
notes(s, "Bonjour. Mon projet s'adresse à la direction des programmes d'une plateforme de streaming, avec une "
         "intention : éclairer une décision d'investissement. J'ai utilisé les Netflix Engagement Reports : "
         "4 semestres, 64 000 lignes, 373 milliards d'heures. Le livrable est une application Streamlit.")

# 2. Démarche ---------------------------------------------------------------
s = prs.slides.add_slide(BLANK)
header(s, "DÉMARCHE", "4 questions, une IA mise à l'épreuve, une app corrigée")
steps = [("1 · Cadrage", "Destinataire, intention,\n4 questions → 4 tâches\n(composition, distribution,\navant/après, classement)"),
         ("2 · Exploration IA", "Prompt simple, sans règle\nde dataviz : on audite\nles choix spontanés"),
         ("3 · Audit", "Grille du cours : tâche,\nattributs pré-attentifs,\ncharge cognitive, échelles,\nbiais, daltonisme"),
         ("4 · App finale", "Charte unique, titres-\nmessages, interactions\nutiles, données vérifiées")]
for i, (t_, d_) in enumerate(steps):
    x = Inches(0.6 + i * 3.1)
    box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(2.1), Inches(2.85), Inches(2.9))
    box.fill.solid(); box.fill.fore_color.rgb = LIGHT; box.line.fill.background()
    text(s, x + Inches(0.2), Inches(2.3), Inches(2.5), Inches(0.5), t_, 20, True, NAVY)
    text(s, x + Inches(0.2), Inches(2.95), Inches(2.5), Inches(2.0), d_, 15)
callout(s, Inches(0.6), Inches(5.5), Inches(12.1), Inches(1.1),
        "Découverte clé en exploration : release_date n'existe que pour les lancements Netflix. "
        "« Date manquante » = catalogue sous licence (Minions, Suits, Prison Break…), pas une donnée perdue.", 16)
notes(s, "Ma démarche suit le processus du cours : question, tâche, graphique, garde-fous. J'ai donné à l'IA le "
         "contexte et les 4 questions, sans règle de dataviz, pour auditer ses choix spontanés. "
         "En explorant, j'ai découvert que la date de sortie manque pour 68 % des lignes. Ce n'est pas un trou : "
         "seuls les titres lancés par Netflix ont une date. Les autres sont des licences. Cette découverte change "
         "deux des quatre analyses.")

# 3. Q1 -----------------------------------------------------------------------
s = prs.slides.add_slide(BLANK)
header(s, "Q1 · NOUVEAUTÉS VS CATALOGUE", "Les nouveautés ne font qu'1/5 des heures : l'engagement repose sur le stock")
label(s, Inches(0.6), Inches(1.75), Inches(4), "Proposition IA")
image(s, IA / "01_nouveautes_catalogue.png", Inches(0.6), Inches(2.1), w=Inches(4.6))
label(s, Inches(5.6), Inches(1.75), Inches(4), "Version finale", NAVY)
image(s, FIG / "q1_origine.png", Inches(5.6), Inches(2.1), w=Inches(7.2))
callout(s, Inches(0.6), Inches(5.2), Inches(12.1), Inches(1.6),
        ["Conservé : barres empilées 100 % (proportions sur périodes précises, cours S6).",
         "Corrigé : « date inconnue » requalifiée en licence ; vert saillant → gris (la couleur doit servir la tâche) ; "
         "rampe bleue ordonnée ; titre-message ; décimales et axe redondants retirés (data-ink)."], 14)
notes(s, "Question 1. L'IA a bien choisi le type : barres empilées à 100 %, ce que le cours recommande pour comparer "
         "des proportions sur quatre périodes. Je l'ai gardé. Mais sa couleur verte, la plus saillante, attirait l'œil "
         "sur la catégorie « date inconnue ». J'ai requalifié cette catégorie en catalogue sous licence et je l'ai mise "
         "en gris. Message : les nouveautés ne pèsent qu'environ 19 % ; près de la moitié des heures vient des licences.")

# 4. Q2 -----------------------------------------------------------------------
s = prs.slides.add_slide(BLANK)
header(s, "Q2 · MONDIAL VS RÉGIONAL", "L'IA voyait un écart ×3 à ×5 ; à origine égale, il est de ×1,5 à ×2")
label(s, Inches(0.6), Inches(1.75), Inches(4), "Proposition IA")
image(s, IA / "02_mondial_regional.png", Inches(0.6), Inches(2.1), w=Inches(5.4))
label(s, Inches(6.3), Inches(1.75), Inches(4), "Version finale", NAVY)
image(s, FIG / "q2_mondial.png", Inches(6.3), Inches(2.1), w=Inches(6.5))
callout(s, Inches(0.6), Inches(5.0), Inches(12.1), Inches(1.8),
        ["Biais de confusion : 79 % des films mondiaux sont des productions Netflix, contre 4 % des régionaux.",
         "Tâche = distribution → médiane + intervalle P25–P75 (une barre de médiane cache la dispersion, Anscombe).",
         "16 barres → 4 marques ; une seule couleur, l'identité portée par la position ; échelle log annoncée."], 14)
notes(s, "C'est mon principal désaccord avec l'IA. Son graphique compare tous les titres : mais un titre mondial est "
         "presque toujours une production Netflix, un titre régional presque toujours une licence. On compare donc "
         "Netflix contre licences, pas mondial contre régional. À origine égale, l'écart tombe à 1,5 pour les films et "
         "2 pour les séries. Côté design, la question porte sur une distribution : j'affiche la médiane et le 50 % "
         "central, en une seule couleur. Dans l'app, un bouton permet de réactiver le biais pour le montrer.")

# 5. Q3 -----------------------------------------------------------------------
s = prs.slides.add_slide(BLANK)
header(s, "Q3 · SAISONS SUIVANTES", "Une saison suivante perd en médiane 21 % de vues ; 10 séries sur 47 progressent")
label(s, Inches(0.6), Inches(1.75), Inches(4), "Proposition IA")
image(s, IA / "03_retention_saisons.png", Inches(0.6), Inches(2.1), h=Inches(3.3))
label(s, Inches(5.6), Inches(1.75), Inches(4), "Version finale", NAVY)
image(s, FIG / "q3_saisons.png", Inches(5.6), Inches(2.1), w=Inches(7.2))
callout(s, Inches(0.6), Inches(5.6), Inches(12.1), Inches(1.25),
        ["Méthode : Squid Game S3 (sortie le 27/06) n'avait que 3 jours d'exposition → fenêtre homogène de 2 semestres.",
         "Forme : nuage log-log → diagramme à flèches absolu + % (changement entre deux périodes, cours S4)."], 14)
notes(s, "Pour les suites, l'IA a produit un nuage de points en double échelle logarithmique : illisible pour un "
         "comité de direction. La question est un avant/après : le cours recommande le diagramme à flèches, avec "
         "l'écart absolu et le pourcentage. J'ai aussi corrigé la méthode : l'IA comptait les vues du seul semestre de "
         "lancement. Une saison sortie le 27 juin n'avait que trois jours. Avec une fenêtre homogène, la conclusion de "
         "l'IA tient : −21 % en médiane. J'ai donc vérifié plutôt que rejeté.")

# 6. Q4 + charte ----------------------------------------------------------------
s = prs.slides.add_slide(BLANK)
header(s, "Q4 · TITRES DOMINANTS & CHARTE", "Le top 10 ne pèse que ~5 % des heures : un marché de longue traîne")
label(s, Inches(0.6), Inches(1.75), Inches(4), "Proposition IA")
image(s, IA / "04_tops_semestres.png", Inches(0.6), Inches(2.1), w=Inches(5.0))
label(s, Inches(6.0), Inches(1.75), Inches(4), "Version finale", NAVY)
image(s, FIG / "q4_top_s1_2025.png", Inches(6.0), Inches(2.1), w=Inches(6.8))
callout(s, Inches(0.6), Inches(5.4), Inches(12.1), Inches(1.45),
        ["Axes non synchronisés : 137 M et 165 M avaient la même longueur → échelle commune aux 4 semestres.",
         "Charte unique : bleu foncé = nouveauté, bleu moyen = Netflix antérieur, gris = licence, orange = baisse. "
         "Chez l'IA, l'orange avait 3 sens différents."], 14)
notes(s, "Dernier graphique : l'IA affichait quatre panneaux avec des axes différents ; 137 millions et 165 millions "
         "avaient la même longueur, ce que le cours appelle des axes non synchronisés. J'utilise une échelle commune et "
         "un sélecteur de semestre. Plus largement, j'ai imposé une charte unique : chez l'IA, l'orange signifiait "
         "catalogue, puis mondial, puis série. Chez moi, l'orange signifie uniquement une baisse.")

# 7. Recommandations ----------------------------------------------------------
s = prs.slides.add_slide(BLANK)
header(s, "CONCLUSION", "Ce que la direction des programmes peut en tirer")
recos = [("Le stock fait l'engagement", "80 % des heures hors nouveautés : renouveler les licences qui tournent "
                                         "compte autant que produire."),
         ("Le mondial aide, sans miracle", "×1,5 à ×2 en médiane, avec un fort chevauchement : un titre régional ciblé "
                                           "peut battre un mondial moyen."),
         ("Budgéter l'érosion des suites", "−21 % en médiane d'une saison à l'autre ; seules 10 séries sur 47 progressent "
                                           "(surtout jeunesse).")]
for i, (t_, d_) in enumerate(recos):
    y = Inches(1.9 + i * 1.25)
    text(s, Inches(0.6), y, Inches(4.2), Inches(1.1), t_, 20, True, NAVY)
    text(s, Inches(4.9), y, Inches(7.8), Inches(1.1), d_, 17)
callout(s, Inches(0.6), Inches(5.75), Inches(12.1), Inches(1.1),
        "Sur l'IA : premier jet rapide et propre, mais elle n'a ni interrogé le sens des données manquantes, ni vu le "
        "biais de confusion, ni assuré la cohérence entre graphiques. L'esprit critique reste humain.", 15)
notes(s, "Trois messages pour la direction : le stock fait l'engagement ; la diffusion mondiale aide sans faire de "
         "miracle ; et il faut budgéter l'érosion des suites. Sur l'IA : elle donne un premier jet rapide et propre, avec "
         "des mises en garde utiles. Mais elle n'a pas compris ce que signifiaient les données manquantes, elle n'a pas "
         "vu le biais de la question 2, et elle n'a pas pensé la cohérence entre les graphiques. Merci, je vous montre "
         "l'application.")

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(OUT)
print("ok", OUT)
