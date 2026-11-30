# Prompt v1 — Exploration assistée par IA (Étape 2)

- **Outil utilisé :** _(à compléter : ChatGPT / Claude.ai + version du modèle)_
- **Date :** _(à compléter)_
- **Fichiers joints :** `movies.csv`, `shows.csv` (TidyTuesday 2025-07-29)

## Texte exact soumis

```
Je travaille sur un projet de visualisation de données. Je te joins deux fichiers CSV
issus des "Netflix Engagement Reports" (fin 2023 à mi-2025) : movies.csv (films) et
shows.csv (séries).

Colonnes (identiques dans les deux fichiers) :
- source : nom du fichier d'origine
- report : période semestrielle (2023Jul-Dec, 2024Jan-Jun, 2024Jul-Dec, 2025Jan-Jun)
- title : titre
- available_globally : "Yes" / "No" (disponible dans le monde entier ou non)
- release_date : date de sortie sur Netflix
- hours_viewed : heures de visionnage sur le semestre
- runtime : durée du titre (ex : "1H 54M 0S")
- views : hours_viewed / runtime

Mon public : la direction des programmes d'une plateforme de streaming, qui doit
décider où investir.

Mes questions :
1. Quelle part des heures vues vient des nouveautés par rapport au catalogue, à chaque semestre ?
2. Les titres disponibles mondialement font-ils plus de vues que les titres régionaux ?
3. Les saisons suivantes d'une série conservent-elles l'audience de la saison précédente ?
4. Quels titres dominent chaque semestre ?

Explore les données, puis propose une visualisation pour chaque question et donne-moi
le code Python complet (pandas + plotly ou matplotlib) pour les générer. Affiche les
graphiques si tu peux.
```

## Réponse brute de l'IA

_(coller ici la réponse intégrale, sans la retoucher, et placer les captures d'écran dans `ia_brut/captures/`)_
