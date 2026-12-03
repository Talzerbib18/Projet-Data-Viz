"""Génère le Journal de bord analytique (livrables/Journal_de_bord.docx).

Usage : python src/journal.py   (après src/prep.py et src/export_figures.py)
"""
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
IA = ROOT / "ia_brut" / "v1_reponse" / "netflix_resultats"
FIG = ROOT / "livrables" / "figures"
OUT = ROOT / "livrables" / "Journal_de_bord.docx"

NAVY = RGBColor(0x1D, 0x3F, 0xA8)
MUTED = RGBColor(0x6B, 0x72, 0x80)
FONT = "Arial"  # pas de ligatures : le texte copié depuis le PDF reste correct

PROMPT = """Je travaille sur un projet de visualisation de données. Je te joins deux fichiers CSV issus des "Netflix Engagement Reports" (fin 2023 à mi-2025) : movies.csv (films) et shows.csv (séries).
Colonnes : source, report (période semestrielle), title, available_globally ("Yes"/"No"), release_date, hours_viewed, runtime, views (= hours_viewed / runtime).
Mon public : la direction des programmes d'une plateforme de streaming, qui doit décider où investir.
Mes questions : 1. Quelle part des heures vues vient des nouveautés par rapport au catalogue, à chaque semestre ? 2. Les titres disponibles mondialement font-ils plus de vues que les titres régionaux ? 3. Les saisons suivantes d'une série conservent-elles l'audience de la saison précédente ? 4. Quels titres dominent chaque semestre ?
Explore les données, puis propose une visualisation pour chaque question et donne-moi le code Python complet (pandas + plotly ou matplotlib) pour les générer. Affiche les graphiques si tu peux."""

# (question, image IA, image finale, [(décision, constat IA, principe du cours, correction)])
AUDIT = [
    ("Q1 · Nouveautés vs catalogue", "01_nouveautes_catalogue.png", "q1_origine.png", [
        ("Conservé", "Barres empilées 100 % par semestre ; catégorie « date inconnue » laissée visible.",
         "Décomposition d'un total dans le temps : proportions sur périodes précises → barres empilées 100 % (S6). "
         "Garde-fou « valeurs manquantes visibles » (S3, S4).", "Type de graphique et échelle 0–100 % gardés."),
        ("Modifié", "« Date inconnue » (47 %) traitée comme un manquant ; l'IA prévient mais n'explique pas.",
         "Identifier la question et la métrique (S4, étape 1) : un manquant structurel doit être compris, pas subi.",
         "Vérification : seuls les lancements Netflix ont une date (sans date = Minions, Suits…). "
         "Catégorie renommée « Catalogue sous licence »."),
        ("Modifié", "Palette tab10 bleu/orange/vert ; le vert, plus large et plus saillant, attire l'œil sur le manquant.",
         "La couleur doit être alignée avec la tâche (S3 « guider l'utilisateur ») ; éviter vert/orange-rouge (daltonisme, S2).",
         "Rampe ordinale bleu foncé → bleu moyen (récent → ancien) + gris (contexte), validée pour le daltonisme."),
        ("Modifié", "Titre descriptif ; étiquettes « 18,9 % » + axe gradué ; légende séparée par un grand blanc.",
         "Titre qui guide (S3) ; data-ink redondant : décimales, axe doublé par les étiquettes (Tufte, S3).",
         "Titre-message, % entiers, axe X supprimé, légende collée aux barres."),
    ]),
    ("Q2 · Mondial vs régional", "02_mondial_regional.png", "q2_mondial.png", [
        ("Écarté", "Comparaison de tous les titres : 79 % des films mondiaux sont des lancements Netflix contre 4 % des "
                   "régionaux ; l'écart ×3 à ×5 mesure surtout « Netflix vs licence ».",
         "Informer sans induire en erreur (S3) : un biais de confusion est un biais graphique en amont.",
         "Comparaison à origine égale (lancements Netflix) : ×1,5 (films), ×2 (séries). Bascule « avec licence » gardée "
         "dans l'app pour montrer le biais."),
        ("Écarté", "Barres groupées de médianes, 2 panneaux × 4 semestres (16 barres).",
         "La tâche est une distribution (S4) : une médiane seule cache la dispersion (Anscombe, S1). Barres groupées : "
         "le lecteur « calcule » l'écart (S4). Découper la complexité (S3).",
         "Point = médiane, barre = P25–P75, pointillé jusqu'au P90 ; semestres regroupés (valeurs stables) : 16 → 4 marques."),
        ("Modifié", "Orange = « mondial » ici, « catalogue » en Q1 et « série » en Q4 ; décimales « 0.2 » à l'anglaise.",
         "Standardiser les codes visuels : même couleur = même sens (S3) ; éviter le double encodage.",
         "Une seule couleur : l'identité est portée par la position (attribut le plus précis, S2). Format français partout."),
        ("Ajouté", "Échelle linéaire 0–1,3 M : les extrêmes (jusqu'à 165 M) sont hors cadre.",
         "Axe zoomé/transformé admis hors barres si l'échelle est explicite (S3).",
         "Échelle logarithmique annoncée dans le titre d'axe."),
    ]),
    ("Q3 · Saisons suivantes", "03_retention_saisons.png", "q3_saisons.png", [
        ("Écarté", "Nuage de points log-log (notation 10⁻¹, 10¹) pour une question « avant/après ».",
         "Changement entre deux périodes → slope ou diagramme à flèches, absolu ET relatif (S4).",
         "Diagramme à flèches (valeurs) + barres divergentes (%) partageant le même axe Y."),
        ("Modifié", "Vues du seul semestre de lancement : Squid Game S3 (sortie le 27/06) n'a que 3 jours d'exposition.",
         "Préciser le périmètre et la métrique avant de choisir le graphique (S4, étape 1).",
         "Fenêtre homogène = semestre de lancement + suivant ; 92 → 47 paires, valeurs aberrantes à 0,1 M éliminées."),
        ("Conservé", "Conclusion : ratio médian ≈ 80 %, ~22 % de saisons en hausse.",
         "Esprit critique dans les deux sens : vérifier plutôt que rejeter.",
         "Recalcul robuste : médiane −21 %, 10/47 en hausse. Conclusion de l'IA confirmée et placée en titre-message."),
    ]),
    ("Q4 · Titres dominants", "04_tops_semestres.png", "q4_top_s1_2025.png", [
        ("Conservé", "Barres horizontales triées, top par semestre, valeurs étiquetées, base à zéro.",
         "Classement → barres triées (S4) ; longueur = attribut précis (S2).", "Principe gardé (top 10)."),
        ("Modifié", "4 panneaux à axes X non synchronisés (xlim = max × 1,2) : 137 M (S2 2024) a la même longueur que 165 M (S1 2025).",
         "Garde-fou « axes cohérents/synchronisés » (S4) ; 32 barres simultanées = surcharge (S3).",
         "Échelle commune aux 4 semestres ; un semestre à la fois via un sélecteur."),
        ("Modifié", "Couleur film/série (bleu/orange), sens différent des autres graphiques.",
         "Standardiser les codes (S3).", "Couleur par origine (charte Q1) ; type indiqué en texte (« ▪ série »)."),
    ]),
]


def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def lien(p, texte, url):
    """Ajoute un lien cliquable dans le paragraphe p."""
    r_id = p.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                            is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    for tag, val in [("w:rFonts", None), ("w:color", "1D3FA8"), ("w:u", "single"), ("w:sz", "18")]:
        el = OxmlElement(tag)
        if tag == "w:rFonts":
            for a in ("w:ascii", "w:hAnsi", "w:cs"):
                el.set(qn(a), FONT)
        else:
            el.set(qn("w:val"), val)
        rpr.append(el)
    run.append(rpr)
    t = OxmlElement("w:t")
    t.text = texte
    run.append(t)
    hl.append(run)
    p._p.append(hl)


def para(doc, text, size=9.5, bold=False, color=None, italic=False, space_after=3):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.bold, r.italic = bold, italic
    if color:
        r.font.color.rgb = color
    p.paragraph_format.space_after = Pt(space_after)
    return p


def h(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for r in p.runs:
        r.font.color.rgb = NAVY
        r.font.name = FONT
        r.font.size = Pt(13 if level == 1 else 11)
    p.paragraph_format.space_before = Pt(8 if level == 1 else 5)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_after = Pt(3)


def main():
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21)
    for m in ("left_margin", "right_margin"):
        setattr(sec, m, Cm(1.6))
    sec.top_margin = sec.bottom_margin = Cm(1.3)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = FONT, Pt(9.5)
    for nom in ("Heading 1", "Heading 2", "Table Grid"):
        doc.styles[nom].font.name = FONT
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    t = doc.add_paragraph()
    r = t.add_run("Journal de bord analytique — Netflix : sur quoi miser pour maximiser l'engagement ?")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(15), NAVY
    r.font.name = FONT
    for lab, txt, url in [
        ("Projet : ", "Dataviz & IA · M2 MIAGE, Université Paris-Dauphine", None),
        ("Auteur : ", "Tal ZERBIB", None),
        ("Format : ", "application interactive (Streamlit + Plotly)", None),
        ("Application : ", "https://netflix-tal-zerbib.streamlit.app", "https://netflix-tal-zerbib.streamlit.app"),
        ("Dépôt : ", "https://github.com/Talzerbib18/Projet-Data-Viz", "https://github.com/Talzerbib18/Projet-Data-Viz"),
    ]:
        p = para(doc, "", space_after=1)
        r = p.add_run(lab)
        r.bold, r.font.size, r.font.color.rgb = True, Pt(9), MUTED
        if url:
            lien(p, txt, url)
        else:
            r = p.add_run(txt)
            r.font.size, r.font.color.rgb = Pt(9), MUTED
    para(doc, "", size=4, space_after=2)
    for i, (lab, txt) in enumerate([
        ("Destinataire : ", "direction des programmes d'une plateforme de streaming (cas d'étude)."),
        ("Intention : ", "éclairer une décision d'investissement (produire, renouveler, acquérir des licences, "
                         "diffuser mondialement)."),
        ("Données : ", "Netflix Engagement Reports S2 2023 → S1 2025 (TidyTuesday 2025-07-29), "
                       "63 899 titres × semestres, 373 Md d'heures."),
    ]):
        p = para(doc, "", space_after=4 if i == 2 else 1)
        r = p.add_run(lab)
        r.bold, r.font.size = True, Pt(9.5)
        r = p.add_run(txt)
        r.font.size = Pt(9.5)

    h(doc, "1. Prompt initial et contexte")
    para(doc, "Outil : ChatGPT (GPT-6.2) · Itération 1 · Fichiers joints : movies.csv, shows.csv. "
              "Le prompt donne le contexte, le public et les 4 questions, mais volontairement aucune règle de dataviz, "
              "pour auditer les choix spontanés de l'IA. Texte exact :", space_after=2)
    p = para(doc, PROMPT, size=8, italic=True, color=MUTED, space_after=4)
    p.paragraph_format.left_indent = Cm(0.5)

    h(doc, "2. Proposition brute de l'IA")
    para(doc, "L'IA a produit un script matplotlib (analyse_netflix.py) et 4 graphiques, reproduits sans retouche "
              "ci-dessous (à gauche) en regard de la version finale (à droite). Points positifs à reconnaître : nettoyage "
              "des lignes parasites, médianes plutôt que moyennes, barres à base zéro, notes de prudence en pied de graphique.",
         space_after=4)

    h(doc, "3 & 4. Audit critique, arbitrage et version corrigée")
    para(doc, "Grille d'audit appliquée à chaque visuel : adéquation question → tâche → graphique (S4), attributs "
              "pré-attentifs et couleur (S2), charge cognitive et data-ink (S3), intégrité des échelles et biais (S3), "
              "lisibilité/accessibilité (daltonisme, S2). Registre des choix conservés / modifiés / écartés :",
         space_after=4)

    couleurs = {"Conservé": "E3EAFB", "Modifié": "FFF1E0", "Écarté": "FBE3E3", "Ajouté": "E9F7EC"}
    for titre, img_ia, img_fin, lignes in AUDIT:
        h(doc, titre, level=2)
        im = doc.add_table(rows=1, cols=2)
        im.alignment = WD_TABLE_ALIGNMENT.CENTER
        for c, (src, lab) in zip(im.rows[0].cells, [(IA / img_ia, "Proposition IA (brute)"),
                                                      (FIG / img_fin, "Version finale (app)")]):
            c.paragraphs[0].add_run().add_picture(str(src), height=Cm(3.9))
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            c.paragraphs[0].paragraph_format.space_after = Pt(0)
            cap = c.add_paragraph()
            cap.paragraph_format.space_after = Pt(2)
            rr = cap.add_run(lab)
            rr.font.size, rr.italic, rr.font.color.rgb = Pt(8), True, MUTED
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        tb = doc.add_table(rows=1, cols=4)
        tb.style = "Table Grid"
        tb.autofit = False
        widths = [Cm(1.7), Cm(5.2), Cm(5.4), Cm(5.5)]
        tblPr = tb._tbl.tblPr
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
        grid = tb._tbl.tblGrid
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w.twips)))
        for c, txt, w in zip(tb.rows[0].cells, ["Décision", "Constat sur la proposition IA",
                                                "Principe du cours mobilisé", "Correction retenue"], widths):
            c.width = w
            c.paragraphs[0].add_run(txt).bold = True
            shade(c, "F3F4F6")
        for dec, constat, principe, corr in lignes:
            row = tb.add_row().cells
            for c, txt, w in zip(row, [dec, constat, principe, corr], widths):
                c.width = w
                c.paragraphs[0].add_run(txt)
            shade(row[0], couleurs[dec])
            row[0].paragraphs[0].runs[0].bold = True
        for rw in tb.rows:
            for c in rw.cells:
                for pp in c.paragraphs:
                    pp.paragraph_format.space_after = Pt(0)
                    for rr in pp.runs:
                        rr.font.size = Pt(8)

    h(doc, "Arbitrages transversaux")
    for txt in [
        "Une charte unique pour toute l'app : bleu foncé = nouveauté/focus, bleu moyen = lancement Netflix antérieur, "
        "gris = catalogue sous licence/contexte, orange = baisse uniquement. Palette vérifiée par script "
        "(séparation des couleurs sous daltonisme, contraste), sans rouge/vert (S2).",
        "Chaque graphique porte un titre-message (la réponse), un sous-titre de lecture et la source ; les limites "
        "sont placées dans un encart « Comment lire » pour ne pas surcharger le graphique (S3, guider l'utilisateur).",
        "Interactivité utile uniquement : périmètre Films/Séries, parts ↔ volumes (Q1), bascule du biais (Q2), "
        "nombre de séries (Q3), semestre et mesure (Q4).",
        "Ce que l'IA a apporté : un premier jet rapide, un nettoyage correct et des mises en garde pertinentes. "
        "Ce qu'elle n'a pas fait : interroger la signification du manquant, détecter le biais de confusion de la Q2, "
        "homogénéiser la fenêtre de la Q3, synchroniser les axes de la Q4, ni penser une charte cohérente entre graphiques.",
    ]:
        p = para(doc, "• " + txt, space_after=2)
        p.paragraph_format.left_indent = Cm(0.3)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print("ok", OUT)


if __name__ == "__main__":
    main()
