# Skill : Génération Excel (xlsx)

## Package de référence : `openpyxl`

```bash
pip install openpyxl matplotlib pillow
```

- **openpyxl** — lecture/écriture/modification de fichiers `.xlsx`. Charts natifs éditables, tables, styles, formules, conditional formatting.
- **matplotlib + pillow** — pour les visualisations impossibles en openpyxl natif (heatmaps, subplots complexes, annotations riches). Embedded en PNG dans la feuille.

---

## Arbre de décision : chart natif vs image matplotlib

```
Le graphique doit être éditable par l'utilisateur dans Excel ?
├── OUI → openpyxl natif (BarChart, LineChart, PieChart…)
│         L'utilisateur peut changer les données et le graphe se met à jour.
└── NON → matplotlib PNG embedded
          Utiliser si :
          • Type non supporté nativement (heatmap, radar complexe, violin…)
          • Rendu précis pixel-perfect requis (rapport PDF intermédiaire)
          • Annotations riches ou mise en page matplotlib avancée
```

---

## Ce que sait faire openpyxl (natif, éditable)

| Type | Classe | Notes |
|------|--------|-------|
| Barres verticales/horizontales | `BarChart` | groupé, empilé, 100% |
| Courbes | `LineChart` | avec/sans marqueurs |
| Aires | `AreaChart` | empilées |
| Secteurs | `PieChart` / `DoughnutChart` | labels %, explosion |
| Nuage de points | `ScatterChart` | XY avec ligne de tendance |
| Bulles | `BubbleChart` | 3e dimension taille |
| Barres-courbes combinées | `BarChart` + `LineChart` sur axe secondaire | |
| Sparklines | via `openpyxl.chart.bar_chart` | mini-charts en cellule |

---

## Ce que ne sait PAS faire openpyxl → utiliser matplotlib

- Heatmap / matrice de corrélation
- Box plot / violin
- Radar/spider chart (openpyxl le supporte mais le rendu est pauvre)
- Subplots multipanneaux
- Annotations textuelles fléchées précises
- Gradient de couleur continu sur courbe
- Tout graphique nécessitant pandas `plot()` avancé

---

## Principes de construction

1. **Toujours créer un `NamedStyle`** pour Header, Data, Total — ne jamais styler cellule par cellule.
2. **`dataframe_to_rows(df, index=False, header=True)`** pour injecter un DataFrame sans boucle.
3. **Référencer les données par `Reference(ws, min_col, min_row, max_col, max_row)`** — ne jamais hardcoder des valeurs dans le chart.
4. **Placer les charts par ancre cellule** (`ws.add_chart(chart, "F2")`). Calculer la position en comptant les colonnes de données + 1 de marge.
5. **`wb.save(path)`** en fin de script — toujours fermer proprement.
6. **Validation** : lancer `scripts/validate_xlsx.py` pour vérifier que le fichier s'ouvre sans erreur openpyxl (proxy de validité Excel).

---

## Structure des références

| Fichier | Contenu |
|---------|---------|
| `references/styling.md` | Palette Natixis, `NamedStyle`, formats nombre, bordures |
| `references/charts_native.md` | Recettes openpyxl pour chaque type de chart |
| `references/charts_image.md` | Pipeline matplotlib → BytesIO → `openpyxl.drawing.image.Image` |
| `references/tables.md` | `Table`, autofilter, conditional formatting, freeze panes |
| `references/formulas.md` | Formules Excel courantes en chaîne Python |

## Templates disponibles

| Fichier | Cas d'usage |
|---------|-------------|
| `templates/financial_report.py` | Rapport financier multi-feuilles : cover, P&L, charts, données |
| `templates/kpi_dashboard.py` | Dashboard KPIs : cartes métriques, traffic light, charts |
| `templates/data_export_with_chart.py` | Export rapide : DataFrame → table + chart natif + chart matplotlib |
| `templates/multi_sheet_workbook.py` | Boilerplate multi-onglets avec styles cohérents |
