# Charts image — matplotlib → PNG → openpyxl

## Quand utiliser cette approche

- Heatmap, matrice de corrélation, boxplot, violin plot
- Subplots multipanneaux (plusieurs graphes côte à côte)
- Rendu précis avec couleurs Natixis exactes pixel-perfect
- Annotations fléchées complexes
- Tout graphique `seaborn` / `plotly` exporté en PNG

> **L'image est statique** : si les données changent, il faut régénérer le script.
> L'utilisateur ne peut pas éditer le graphique dans Excel.

---

## Pipeline de base

```python
import io
import matplotlib
matplotlib.use("Agg")          # backend non-interactif, obligatoire en script
import matplotlib.pyplot as plt
from openpyxl.drawing.image import Image as XLImage

def fig_to_xl_image(
    fig: plt.Figure,
    width_px: int = 480,
    height_px: int = 300,
) -> XLImage:
    """Convertit une figure matplotlib en objet Image openpyxl."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=150,
                bbox_inches="tight", facecolor="white", edgecolor="none")
    plt.close(fig)
    buf.seek(0)

    img = XLImage(buf)
    img.width  = width_px
    img.height = height_px
    return img


# Utilisation
fig, ax = plt.subplots(figsize=(8, 5))
ax.plot([1, 2, 3], [10, 20, 15], color="#00833E", linewidth=2)
ax.set_title("Évolution")

img = fig_to_xl_image(fig, width_px=500, height_px=320)
img.anchor = "F2"          # cellule d'ancrage top-left de l'image
ws.add_image(img)
```

---

## Dimensionnement : pixels ↔ cellules

```
1 cellule de largeur standard (8.43 chars) ≈ 64 pixels
1 ligne de hauteur standard (15pt)         ≈ 20 pixels

Pour couvrir 8 colonnes × 20 lignes :
  width_px  ≈ 8  × 64 = 512
  height_px ≈ 20 × 20 = 400
```

```python
# Calcul précis à partir des dimensions de la feuille
def cell_range_px(ws, col_start, row_start, n_cols, n_rows):
    """Retourne (width_px, height_px) pour une plage de cellules."""
    from openpyxl.utils import get_column_letter
    w = sum(
        ws.column_dimensions[get_column_letter(col_start + i)].width * 7
        for i in range(n_cols)
    )
    h = sum(
        ws.row_dimensions[row_start + i].height * 1.33
        for i in range(n_rows)
    )
    return int(w), int(h)
```

---

## Matplotlib avec palette Natixis

```python
import matplotlib.pyplot as plt
import matplotlib as mpl

NATIXIS_COLORS = [
    "#00833E",   # vert principal
    "#1B2A4A",   # navy
    "#9B9B9B",   # gris
    "#E67E22",   # orange
    "#2980B9",   # bleu
    "#C0392B",   # rouge
]

mpl.rcParams.update({
    "font.family":       "sans-serif",
    "font.sans-serif":   ["Calibri", "Arial", "DejaVu Sans"],
    "font.size":         10,
    "axes.spines.top":   False,
    "axes.spines.right": False,
    "axes.grid":         True,
    "grid.color":        "#E5E5E5",
    "grid.linewidth":    0.8,
    "figure.facecolor":  "white",
})
```

---

## Exemples de graphiques courants

### Barres groupées

```python
import numpy as np

labels = ["Q1", "Q2", "Q3", "Q4"]
series1 = [120, 145, 132, 178]
series2 = [95,  110, 108, 140]

x = np.arange(len(labels))
width = 0.35

fig, ax = plt.subplots(figsize=(8, 5))
ax.bar(x - width/2, series1, width, label="2023", color="#00833E")
ax.bar(x + width/2, series2, width, label="2024", color="#1B2A4A")

ax.set_xticks(x)
ax.set_xticklabels(labels)
ax.set_ylabel("k€")
ax.legend()
ax.set_title("Revenus trimestriels")

# Valeurs au-dessus des barres
for rect in ax.patches:
    ax.text(
        rect.get_x() + rect.get_width() / 2,
        rect.get_height() + 2,
        f"{rect.get_height():.0f}",
        ha="center", va="bottom", fontsize=8, color="#4A4A4A"
    )

fig.tight_layout()
```

### Heatmap (correlation ou matrice)

```python
import numpy as np

data = np.random.rand(6, 6)
labels = ["Oblig", "Actions", "Immo", "Matières", "FX", "Taux"]

fig, ax = plt.subplots(figsize=(7, 6))
im = ax.imshow(data, cmap="RdYlGn", vmin=-1, vmax=1)

ax.set_xticks(range(len(labels)))
ax.set_yticks(range(len(labels)))
ax.set_xticklabels(labels, rotation=45, ha="right")
ax.set_yticklabels(labels)

# Valeurs dans les cellules
for i in range(len(labels)):
    for j in range(len(labels)):
        ax.text(j, i, f"{data[i,j]:.2f}",
                ha="center", va="center", fontsize=8,
                color="black" if 0.3 < data[i,j] < 0.7 else "white")

fig.colorbar(im, ax=ax, shrink=0.8)
ax.set_title("Matrice de corrélation")
fig.tight_layout()
```

### Courbe avec zone d'intervalle de confiance

```python
x = list(range(12))
y = [100, 105, 98, 112, 120, 115, 130, 128, 135, 140, 138, 150]
y_lo = [v - 8 for v in y]
y_hi = [v + 8 for v in y]

fig, ax = plt.subplots(figsize=(10, 5))
ax.plot(x, y, color="#00833E", linewidth=2.5, label="Valeur centrale")
ax.fill_between(x, y_lo, y_hi, color="#00833E", alpha=0.15, label="Intervalle 95%")
ax.set_title("Performance avec intervalle de confiance")
ax.legend()
fig.tight_layout()
```

### Donut avec pourcentages au centre

```python
labels   = ["Oblig.", "Actions", "Immo", "Cash"]
sizes    = [45, 30, 15, 10]
colors   = ["#00833E", "#1B2A4A", "#9B9B9B", "#E8F5EE"]
explode  = (0.03, 0.03, 0.03, 0.03)

fig, ax = plt.subplots(figsize=(6, 6))
wedges, texts, autotexts = ax.pie(
    sizes, labels=labels, colors=colors, explode=explode,
    autopct="%1.0f%%", startangle=90,
    wedgeprops=dict(width=0.5, edgecolor="white", linewidth=2),
    pctdistance=0.75,
)
for at in autotexts:
    at.set_fontsize(10)
    at.set_color("white")
    at.set_fontweight("bold")

ax.set_title("Allocation stratégique", pad=20)
fig.tight_layout()
```

---

## Plusieurs images sur la même feuille

```python
def add_chart_image(ws, fig, anchor: str, width_px=480, height_px=300):
    img = fig_to_xl_image(fig, width_px, height_px)
    img.anchor = anchor
    ws.add_image(img)

# Disposition 2×2
add_chart_image(ws, fig_bar,    "A1",  480, 300)
add_chart_image(ws, fig_line,   "I1",  480, 300)
add_chart_image(ws, fig_pie,    "A17", 480, 300)
add_chart_image(ws, fig_heatmap,"I17", 480, 300)
```

---

## Pitfalls

| Problème | Cause | Fix |
|----------|-------|-----|
| Image corrompue | `buf.seek(0)` oublié | Toujours `buf.seek(0)` avant `XLImage(buf)` |
| Figure non fermée | `plt.close(fig)` absent | Memory leak sur gros volumes |
| Image flou | DPI trop bas | Utiliser `dpi=150` minimum |
| `Cannot identify image file` | pillow non installé | `pip install pillow` |
| Ancre décalée | Largeurs colonnes non standard | Calculer avec `cell_range_px()` |
