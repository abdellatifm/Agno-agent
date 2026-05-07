# Charts natifs openpyxl (éditables dans Excel)

> Les charts natifs openpyxl sont des objets DrawingML intégrés au fichier.
> L'utilisateur peut les modifier directement dans Excel (données, couleurs, type).

## Import commun

```python
from openpyxl.chart import (
    BarChart, LineChart, PieChart, DoughnutChart,
    AreaChart, ScatterChart, BubbleChart, Reference, Series
)
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabel
from openpyxl.chart.data_source import NumDataSource, NumRef
```

---

## Règles de référencement des données

```python
# Données avec header en ligne 1, données en lignes 2..N+1
# Colonnes : A=catégories, B..D=séries

data = Reference(ws,
    min_col=2, max_col=4,   # colonnes des séries
    min_row=1,              # inclure la ligne header (titles_from_data=True)
    max_row=n_rows + 1
)
cats = Reference(ws,
    min_col=1,
    min_row=2,              # sans le header
    max_row=n_rows + 1
)

chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
```

---

## BarChart — Barres verticales / horizontales

```python
chart = BarChart()
chart.type      = "col"          # "col" = vertical, "bar" = horizontal
chart.grouping  = "clustered"    # "clustered" | "stacked" | "percentStacked"
chart.overlap   = 0              # -100..100, chevauchement en %
chart.title     = "Revenus par trimestre"
chart.style     = 10             # style Excel 1-48
chart.width     = 16             # cm
chart.height    = 10             # cm

chart.y_axis.title    = "Montant (k€)"
chart.x_axis.title    = "Trimestre"
chart.y_axis.numFmt   = '#,##0'
chart.y_axis.delete   = False
chart.x_axis.delete   = False

data = Reference(ws, min_col=2, max_col=4, min_row=1, max_row=6)
cats = Reference(ws, min_col=1, min_row=2, max_row=6)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)

# Couleurs des séries (hex sans #)
chart.series[0].graphicalProperties.solidFill = "00833E"
chart.series[1].graphicalProperties.solidFill = "1B2A4A"
chart.series[2].graphicalProperties.solidFill = "9B9B9B"

ws.add_chart(chart, "F2")


# ── Barres empilées 100% ──────────────────────────────────────────────────
chart.grouping = "percentStacked"
chart.overlap  = 100


# ── Axe secondaire (2 séries sur axes différents) ────────────────────────
chart2 = BarChart()
chart2.grouping = "clustered"
# … add_data pour série volume …
chart2.y_axis.axId = 200
chart2.y_axis.crosses = "max"

chart.y_axis.crosses = "autoZero"
chart += chart2   # fusion des deux charts
```

---

## LineChart — Courbes

```python
chart = LineChart()
chart.title   = "Évolution mensuelle"
chart.style   = 10
chart.width   = 16
chart.height  = 10
chart.y_axis.title = "Valeur"
chart.x_axis.title = "Mois"
chart.y_axis.numFmt = '#,##0.00'

data = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=13)
cats = Reference(ws, min_col=1, min_row=2, max_row=13)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)

# Style série 1 : ligne épaisse verte avec marqueurs
s1 = chart.series[0]
s1.graphicalProperties.line.solidFill   = "00833E"
s1.graphicalProperties.line.width       = 28575    # 2.25pt en EMUs (1pt = 12700)
s1.smooth = True                                   # courbe lissée

# Marqueurs
from openpyxl.chart.marker import Marker
s1.marker = Marker(symbol="circle", size=6)
s1.marker.graphicalProperties.solidFill   = "00833E"
s1.marker.graphicalProperties.line.solidFill = "FFFFFF"

# Style série 2 : pointillés navy
s2 = chart.series[1]
s2.graphicalProperties.line.solidFill   = "1B2A4A"
s2.graphicalProperties.line.width       = 19050    # 1.5pt
s2.graphicalProperties.line.dashDot     = "dash"   # "dash"|"dot"|"dashDot"|"sysDash"

ws.add_chart(chart, "F2")
```

---

## PieChart / DoughnutChart — Secteurs

```python
from openpyxl.chart import PieChart, DoughnutChart

# Pie
chart = PieChart()
chart.title  = "Répartition AUM"
chart.style  = 10
chart.width  = 12
chart.height = 12

data = Reference(ws, min_col=2, min_row=1, max_row=6)   # 1 seule série
cats = Reference(ws, min_col=1, min_row=2, max_row=6)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)

# Labels avec %
chart.dataLabels = DataLabelList()
chart.dataLabels.showPercent = True
chart.dataLabels.showCatName = False
chart.dataLabels.showVal     = False

# Explosion d'une tranche (index 0-based)
from openpyxl.chart.series import DataPoint
pt = DataPoint(idx=0)
pt.explosion = 10
chart.series[0].dPt.append(pt)

# Couleurs individuelles des tranches
from openpyxl.chart.series import DataPoint
from openpyxl.drawing.fill import PatternFillProperties
colors = ["00833E", "1B2A4A", "9B9B9B", "E8F5EE", "C0392B"]
for i, color in enumerate(colors):
    pt = DataPoint(idx=i)
    pt.graphicalProperties.solidFill = color
    chart.series[0].dPt.append(pt)

# Doughnut
chart = DoughnutChart()
chart.holeSize = 50    # % du trou central
# même API que PieChart

ws.add_chart(chart, "H2")
```

---

## AreaChart — Aires

```python
from openpyxl.chart import AreaChart

chart = AreaChart()
chart.title    = "Volume cumulé"
chart.style    = 10
chart.grouping = "stacked"    # "standard" | "stacked" | "percentStacked"

data = Reference(ws, min_col=2, max_col=4, min_row=1, max_row=13)
cats = Reference(ws, min_col=1, min_row=2, max_row=13)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)

chart.series[0].graphicalProperties.solidFill = "00833E"
chart.series[1].graphicalProperties.solidFill = "1B2A4A"

ws.add_chart(chart, "F2")
```

---

## ScatterChart — Nuage de points

```python
from openpyxl.chart import ScatterChart, Reference, Series

chart = ScatterChart()
chart.title        = "Risque / Rendement"
chart.style        = 10
chart.x_axis.title = "Volatilité (%)"
chart.y_axis.title = "Rendement (%)"
chart.x_axis.numFmt = "0.0%"
chart.y_axis.numFmt = "0.0%"

# Pour ScatterChart, chaque série a ses propres x et y
xvalues = Reference(ws, min_col=2, min_row=2, max_row=10)
yvalues = Reference(ws, min_col=3, min_row=2, max_row=10)

series = Series(yvalues, xvalues, title="Fonds")
series.marker.symbol = "circle"
series.marker.size   = 8
series.marker.graphicalProperties.solidFill = "00833E"
series.graphicalProperties.line.noFill = True   # pas de ligne, que des points
chart.series.append(series)

ws.add_chart(chart, "F2")
```

---

## Combo chart : Barres + Courbe sur axe secondaire

```python
from openpyxl.chart import BarChart, LineChart, Reference

# Barres pour les volumes
bar = BarChart()
bar.type    = "col"
bar.grouping = "clustered"
bar.y_axis.title = "Volume (k€)"
bar.y_axis.axId  = 100
bar.x_axis.axId  = 10

data_bar = Reference(ws, min_col=2, min_row=1, max_row=13)
bar.add_data(data_bar, titles_from_data=True)
cats = Reference(ws, min_col=1, min_row=2, max_row=13)
bar.set_categories(cats)
bar.series[0].graphicalProperties.solidFill = "00833E"

# Courbe pour le taux
line = LineChart()
line.y_axis.title    = "Taux (%)"
line.y_axis.axId     = 200
line.y_axis.crosses  = "max"    # axe secondaire à droite
line.y_axis.numFmt   = "0.0%"
line.x_axis.axId     = 10
line.x_axis.delete   = True     # partager l'axe X du bar chart

data_line = Reference(ws, min_col=3, min_row=1, max_row=13)
line.add_data(data_line, titles_from_data=True)
line.series[0].graphicalProperties.line.solidFill = "C0392B"
line.series[0].graphicalProperties.line.width     = 19050

# Fusion
bar += line
bar.title  = "Volume & Taux de conversion"
bar.width  = 18
bar.height = 12

ws.add_chart(bar, "F2")
```

---

## Positionnement et taille

```python
# Ancre cellule simple
ws.add_chart(chart, "F2")

# Ancre absolue (en EMUs : 1 cm = 360000 EMU)
from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from openpyxl.utils.units import cm_to_EMU

chart.anchor = AbsoluteAnchor(
    pos=XDRPoint2D(cm_to_EMU(1), cm_to_EMU(5)),
    ext=XDRPositiveSize2D(cm_to_EMU(16), cm_to_EMU(10))
)
ws.add_chart(chart)

# Dimensions standards
chart.width  = 16    # cm (défaut openpyxl : 15)
chart.height = 10    # cm (défaut openpyxl : 7)
```

---

## Styles prédéfinis Excel (chart.style)

```
1-8   : couleurs primaires basiques
9-16  : variante avec fond sombre
17-26 : variante avec effets
27-34 : variante monochrome
35-48 : palettes alternatives
```

Valeur recommandée : **10** (neutre professionnel, compatibilité maximale).
