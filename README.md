# Netflix : sur quoi miser pour maximiser l'engagement ?

Projet **Dataviz & IA** — M2 MIAGE, Université Paris-Dauphine.
Format : **application interactive** (Streamlit + Plotly) — **[voir l'app en ligne](https://netflix-tal-zerbib.streamlit.app/)**.

- **Destinataire** : direction des programmes d'une plateforme de streaming (cas d'étude)
- **Intention** : éclairer une décision d'investissement
- **Données** : [Netflix Engagement Reports](https://github.com/rfordatascience/tidytuesday/tree/main/data/2025/2025-07-29), TidyTuesday 2025-07-29 (S2 2023 → S1 2025)

| # | Question | Tâche | Graphique |
|---|----------|-------|-----------|
| 1 | Quelle part des heures vient des nouveautés plutôt que du catalogue ? | Décomposition d'un total dans le temps | Barres empilées 100 % |
| 2 | Les titres mondiaux font-ils plus de vues que les régionaux ? | Distribution | Médiane + intervalle interquartile (échelle log) |
| 3 | Les saisons suivantes conservent-elles leur audience ? | Changement entre deux périodes | Diagramme à flèches (absolu + %) |
| 4 | Quels titres dominent chaque semestre ? | Classement | Barres triées, axe synchronisé |

## Lancer l'application

```bash
python -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
python src/prep.py                 # nettoie data/raw → data/processed
streamlit run app/streamlit_app.py
```

## Structure

```
app/            application Streamlit (streamlit_app.py) + graphiques (charts.py)
src/            prep.py (nettoyage), export_figures.py, journal.py, soutenance.py
data/raw/       CSV TidyTuesday d'origine
ia_brut/        prompt soumis à l'IA + sa réponse brute (code et graphiques non retouchés)
livrables/      Journal de bord (docx/pdf), support de soutenance (pptx), figures finales
```

Régénérer les livrables : `pip install kaleido python-docx python-pptx` puis
`python src/export_figures.py && python src/journal.py && python src/soutenance.py`.
