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
ORANGE_T = RGBColor(0xC2, 0x5A, 0x00)
DEC_BG = {"Conservé": "E3EAFB", "Modifié": "FFF1E0", "Écarté": "FBE3E3", "Ajouté": "E6F4EA"}
DEC_TXT = {"Conservé": RGBColor(0x1D, 0x3F, 0xA8), "Modifié": RGBColor(0xA8, 0x4B, 0x00),
           "Écarté": RGBColor(0xB4, 0x23, 0x18), "Ajouté": RGBColor(0x1E, 0x7B, 0x3A)}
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


def borders(cell, **edges):
    """borders(cell, left=("single", 24, "1D3FA8"), bottom=...) ; ("nil",) pour supprimer."""
    tcPr = cell._tc.get_or_add_tcPr()
    tb = tcPr.find(qn("w:tcBorders"))
    if tb is None:
        tb = OxmlElement("w:tcBorders"); tcPr.append(tb)
    for edge in ("top", "left", "bottom", "right"):
        spec = edges.get(edge, ("nil",))
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), spec[0])
        if spec[0] != "nil":
            el.set(qn("w:sz"), str(spec[1])); el.set(qn("w:color"), spec[2]); el.set(qn("w:space"), "0")
        tb.append(el)


def padding(cell, top=60, bottom=60, left=110, right=110):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for k, v in (("top", top), ("bottom", bottom), ("start", left), ("end", right), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{k}"); el.set(qn("w:w"), str(v)); el.set(qn("w:type"), "dxa"); mar.append(el)
    tcPr.append(mar)


def fixed(table, widths):
    table.autofit = False
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); table._tbl.tblPr.append(lay)
    for gc, w in zip(table._tbl.tblGrid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(int(w.twips)))
    for row in table.rows:
        for c, w in zip(row.cells, widths):
            c.width = w


def run(p, txt, size=9.5, bold=False, color=None, italic=False):
    r = p.add_run(txt)
    r.font.size, r.bold, r.italic = Pt(size), bold, italic
    if color is not None:
        r.font.color.rgb = color
    return r


def cell_par(cell, first=True, after=0, align=None):
    p = cell.paragraphs[0] if first else cell.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.space_before = Pt(0)
    if align is not None:
        p.alignment = align
    return p


def section(doc, num, titre):
    """Titre de section : numéro en pastille + filet bleu."""
    t = doc.add_table(rows=1, cols=1)
    fixed(t, [Cm(17.8)])
    c = t.rows[0].cells[0]
    borders(c, bottom=("single", 8, "1D3FA8"))
    padding(c, top=20, bottom=30, left=0, right=0)
    p = cell_par(c)
    p.paragraph_format.keep_with_next = True
    if num:
        run(p, f"{num}  ", 12.5, True, ORANGE_T)
    run(p, titre, 12.5, True, NAVY)
    sp = doc.add_paragraph(); sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.keep_with_next = True
    run(sp, "", 3)


def footer(sec):
    p = sec.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run(p, "Tal ZERBIB · Journal de bord — Projet Dataviz & IA · page ", 7.5, color=MUTED)
    r = p.add_run()
    r.font.size, r.font.color.rgb = Pt(7.5), MUTED
    for kind, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if kind:
            el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText"); el.set(qn("xml:space"), "preserve"); el.text = txt
        r._r.append(el)


def main():
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21)
    sec.left_margin = sec.right_margin = Cm(1.6)
    sec.top_margin, sec.bottom_margin = Cm(1.2), Cm(1.3)
    sec.footer_distance = Cm(0.6)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = FONT, Pt(9.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.paragraph_format.space_after = Pt(2)
    footer(sec)
    W = Cm(17.8)

    # --- Bandeau titre
    t = doc.add_table(rows=1, cols=1); fixed(t, [W])
    c = t.rows[0].cells[0]; shade(c, "1D3FA8"); padding(c, 200, 200, 280, 280)
    run(cell_par(c, after=2), "JOURNAL DE BORD ANALYTIQUE", 8.5, True, RGBColor(0xB8, 0xC8, 0xF5))
    run(cell_par(c, first=False, after=2), "Netflix : sur quoi miser pour maximiser l'engagement ?", 17, True,
        RGBColor(0xFF, 0xFF, 0xFF))
    run(cell_par(c, first=False), "Nouveautés ou catalogue · mondial ou régional · nouvelles séries ou suites",
        9.5, False, RGBColor(0xDB, 0xE4, 0xFB))
    doc.add_paragraph().paragraph_format.space_after = Pt(0)

    # --- Fiche projet (2 colonnes)
    t = doc.add_table(rows=1, cols=2); fixed(t, [Cm(7.4), Cm(10.4)])
    gauche, droite = t.rows[0].cells
    for c in (gauche, droite):
        shade(c, "F5F7FB"); padding(c, 110, 110, 180, 140)
    borders(gauche, left=("single", 24, "1D3FA8"))
    items_g = [("Auteur", "Tal ZERBIB", None),
               ("Formation", "M2 MIAGE · Université Paris-Dauphine", None),
               ("Format", "Application interactive (Streamlit + Plotly)", None),
               ("Application", "netflix-tal-zerbib.streamlit.app", "https://netflix-tal-zerbib.streamlit.app"),
               ("Dépôt", "github.com/Talzerbib18/Projet-Data-Viz", "https://github.com/Talzerbib18/Projet-Data-Viz")]
    for i, (lab, txt, url) in enumerate(items_g):
        p = cell_par(gauche, first=(i == 0), after=2)
        run(p, lab.upper() + "   ", 6.5, True, MUTED)
        p.add_run().add_break()
        if url:
            lien(p, txt, url)
        else:
            run(p, txt, 9)
    items_d = [("Destinataire", "Direction des programmes d'une plateforme de streaming (cas d'étude)."),
               ("Intention", "Éclairer une décision d'investissement : produire, renouveler, acquérir des licences, "
                             "diffuser mondialement."),
               ("Données", "Netflix Engagement Reports, S2 2023 → S1 2025 (TidyTuesday 2025-07-29) : "
                           "63 899 titres × semestres, 373 milliards d'heures."),
]
    for i, (lab, txt) in enumerate(items_d):
        p = cell_par(droite, first=(i == 0), after=3)
        run(p, lab.upper(), 6.5, True, MUTED)
        p.add_run().add_break()
        run(p, txt, 9)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)

    # --- En bref (chiffres clés)
    kpis = [("19 %", "des heures viennent des nouveautés du semestre"),
            ("49 %", "viennent du catalogue sous licence"),
            ("×1,5 – 2", "vues médianes mondial vs régional, à origine égale"),
            ("−21 %", "de vues en médiane pour une saison suivante")]
    t = doc.add_table(rows=1, cols=4); fixed(t, [Cm(4.45)] * 4)
    for c, (v, l) in zip(t.rows[0].cells, kpis):
        padding(c, 70, 70, 140, 100)
        borders(c, left=("single", 12, "D6DEF5"))
        run(cell_par(c, after=1), v, 16, True, ORANGE_T if v.startswith("−") else NAVY)
        run(cell_par(c, first=False), l, 8, False, MUTED)

    # --- 1. Prompt
    section(doc, "1", "Prompt initial et contexte")
    p = para(doc, "", space_after=3)
    run(p, "Outil : ", bold=True); run(p, "ChatGPT (GPT-6.2) · itération 1 · fichiers joints : movies.csv, shows.csv. ")
    run(p, "Le prompt donne le contexte, le public et les 4 questions, mais volontairement aucune règle de dataviz, "
           "pour auditer les choix spontanés de l'IA.")
    t = doc.add_table(rows=1, cols=1); fixed(t, [W])
    c = t.rows[0].cells[0]; shade(c, "F5F7FB"); padding(c, 90, 90, 180, 140)
    borders(c, left=("single", 18, "A9B0BB"))
    run(cell_par(c, after=2), "TEXTE EXACT SOUMIS À L'IA", 6.5, True, MUTED)
    for i, line in enumerate(PROMPT.split("\n")):
        run(cell_par(c, first=False, after=1), line, 7.8, False, RGBColor(0x37, 0x41, 0x51), italic=True)

    # --- 2. Proposition brute
    section(doc, "2", "Proposition brute de l'IA")
    p = para(doc, "", space_after=2)
    run(p, "L'IA a produit un script matplotlib (analyse_netflix.py, conservé dans ia_brut/) et 4 graphiques, reproduits "
           "sans retouche ci-dessous, à gauche, face à la version finale. ")
    run(p, "Points positifs : ", bold=True)
    run(p, "nettoyage des lignes parasites, médianes plutôt que moyennes, barres à base zéro, "
           "mises en garde en pied de graphique.")

    # --- 3 & 4. Audit
    section(doc, "3 & 4", "Audit critique, arbitrage et version corrigée")
    p = para(doc, "", space_after=3)
    run(p, "Grille d'audit : ", bold=True)
    run(p, "adéquation question → tâche → graphique (S4) · attributs pré-attentifs et couleur (S2) · charge cognitive "
           "et data-ink (S3) · intégrité des échelles et biais (S3) · accessibilité / daltonisme (S2).  ")
    for dec in ("Conservé", "Modifié", "Écarté", "Ajouté"):
        r = run(p, f" {dec} ", 7.5, True, DEC_TXT[dec])
        hl = OxmlElement("w:shd"); hl.set(qn("w:val"), "clear"); hl.set(qn("w:fill"), DEC_BG[dec])
        r._r.get_or_add_rPr().append(hl)
        run(p, " ", 7.5)

    widths = [Cm(1.8), Cm(5.2), Cm(5.2), Cm(5.6)]
    for qi, (titre, img_ia, img_fin, lignes) in enumerate(AUDIT):
        code, nom = titre.split(" · ", 1)
        sp = para(doc, "", size=4, space_after=0)
        im = doc.add_table(rows=1, cols=2); fixed(im, [Cm(8.9), Cm(8.9)])
        im.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))  # titre + images insécables
        for k, (c, (src, lab, col)) in enumerate(zip(im.rows[0].cells,
                                                     [(IA / img_ia, "PROPOSITION IA (BRUTE)", MUTED),
                                                      (FIG / img_fin, "VERSION FINALE (APP)", NAVY)])):
            hp = cell_par(c, after=4)
            if k == 0:
                run(hp, code + "  ", 11, True, ORANGE_T)
                run(hp, nom, 11, True, NAVY)
            else:
                run(hp, " ", 11)
            box = c.add_table(rows=1, cols=1)
            bc = box.rows[0].cells[0]
            padding(bc, 40, 40, 60, 60)
            borders(bc, top=("single", 4, "E5E7EB"), bottom=("single", 4, "E5E7EB"),
                    left=("single", 4, "E5E7EB"), right=("single", 4, "E5E7EB"))
            run(cell_par(bc, after=2), lab, 6.5, True, col)
            pp = cell_par(bc, first=False, align=WD_ALIGN_PARAGRAPH.CENTER)
            pp.add_run().add_picture(str(src), height=Cm(3.6))
            padding(c, 0, 0, 0 if k == 0 else 60, 60 if k == 0 else 0)
            # paragraphe final obligatoire après une table imbriquée : le réduire
            fin = c.add_paragraph(); fin.paragraph_format.space_after = Pt(0)
            run(fin, "", 2)

        tb = doc.add_table(rows=1, cols=4); fixed(tb, widths)
        for c, txt in zip(tb.rows[0].cells, ["Décision", "Constat sur la proposition IA",
                                             "Principe du cours mobilisé", "Correction retenue"]):
            shade(c, "1D3FA8"); padding(c, 50, 50, 80, 80)
            run(cell_par(c), txt, 7.8, True, RGBColor(0xFF, 0xFF, 0xFF))
        for ri, (dec, constat, principe, corr) in enumerate(lignes):
            row = tb.add_row().cells
            for c, txt in zip(row, [dec, constat, principe, corr]):
                padding(c, 45, 45, 80, 80)
                borders(c, bottom=("single", 4, "E5E7EB"))
                if c is row[0]:
                    shade(c, DEC_BG[dec])
                    run(cell_par(c), txt, 7.8, True, DEC_TXT[dec])
                else:
                    if ri % 2:
                        shade(c, "FAFBFC")
                    run(cell_par(c), txt, 7.8)
        fixed(tb, widths)

    # --- Arbitrages transversaux
    section(doc, "", "Arbitrages transversaux et regard sur l'IA")
    for lab, txt in [
        ("Charte unique. ", "Bleu foncé = nouveauté / focus, bleu moyen = lancement Netflix antérieur, gris = catalogue "
                            "sous licence / contexte, orange = baisse uniquement. Palette vérifiée par script (séparation "
                            "des couleurs sous daltonisme, contraste), sans rouge/vert (S2)."),
        ("Guider la lecture. ", "Chaque graphique porte un titre-message (la réponse), un sous-titre de lecture et la "
                                "source ; les limites vont dans un encart « Comment lire » (S3)."),
        ("Interactivité utile. ", "Périmètre Films/Séries, parts ↔ volumes (Q1), bascule du biais (Q2), nombre de "
                                  "séries (Q3), semestre et mesure (Q4)."),
        ("Bilan sur l'IA. ", "Apports : premier jet rapide, nettoyage correct, mises en garde pertinentes. Limites : elle "
                             "n'a pas interrogé le sens du manquant, ni détecté le biais de confusion (Q2), ni homogénéisé "
                             "la fenêtre (Q3), ni synchronisé les axes (Q4), ni pensé une charte cohérente."),
    ]:
        p = para(doc, "", space_after=2)
        p.paragraph_format.left_indent = Cm(0.35)
        p.paragraph_format.first_line_indent = Cm(-0.35)
        run(p, "▸ ", 8.5, True, NAVY)
        run(p, lab, 8.8, True)
        run(p, txt, 8.8)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print("ok", OUT)


if __name__ == "__main__":
    main()
