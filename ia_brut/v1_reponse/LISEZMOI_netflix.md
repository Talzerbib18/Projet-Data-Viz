# Netflix Engagement Reports — analyse 2023 S2–2025 S1

Installer : `pip install pandas numpy matplotlib`

Placer `movies.csv`, `shows.csv` et `analyse_netflix.py` ensemble, puis lancer `python analyse_netflix.py`.
Les sorties sont enregistrées dans `netflix_resultats/`.

## Méthodologie
- Q1 : part de `hours_viewed` sur toutes les lignes valides, classées en nouveautés si la date de sortie est dans le semestre, catalogue si elle précède, et date inconnue sinon.
- Q2 : médianes de `views` par période, type de contenu et `available_globally`.
- Q3 : extraction des saisons `: Season N`, rapprochement N avec N-1 lorsqu'elles sont sorties dans la période étudiée et publiées dans les rapports correspondants. Comparaison des `views` sur leur propre semestre de lancement. Pas une vraie rétention de spectateurs, ni une fenêtre temporelle homogène.
- Q4 : top 8 de chaque semestre, films et séries confondus, selon `views`.

## Vigilance
L'absence d'une date de sortie touche près de la moitié des heures de visionnage. Les vues sont calculées à partir des heures et de la durée, pas un nombre de personnes uniques. Les titres disponibles mondialement ne sont pas comparables causalement à ceux distribués régionalement. Les lancements des saisons ont des durées d'exposition variables et les données Netflix sont arrondies.
