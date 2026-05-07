# Tables, Filtres, Conditional Formatting, Freeze

## Table openpyxl (éditable, filtrable dans Excel)

```python
from openpyxl.worksheet.table import Table, TableStyleInfo

# La plage doit contenir la ligne header
tab = Table(displayName="DataTable", ref="A1:E11")

style = TableStyleInfo(
    name="TableStyleMedium9",   # voir liste ci-dessous
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False,
)
tab.tableStyleInfo = style
ws.add_table(tab)

# ⚠ Une seule table par nom de workbook.
# ⚠ La ref doit correspondre exactement aux données écrites.
```

### Styles de table disponibles

```
Light  : TableStyleLight1  .. TableStyleLight21
Medium : TableStyleMedium1 .. TableStyleMedium28
Dark   : TableStyleDark1   .. TableStyleDark11
```

Recommandé pour Natixis : **TableStyleMedium9** (vert) ou **TableStyleMedium2** (bleu/gris).

---

## AutoFilter (sans Table)

```python
# Plage exacte incluant le header
ws.auto_filter.ref = "A1:E1"
# ou toute la plage de données
ws.auto_filter.ref = f"A1:E{last_row}"
```

---

## Freeze panes

```python
ws.freeze_panes = "B2"   # fige la ligne 1 ET la colonne A
ws.freeze_panes = "A2"   # fige uniquement la ligne 1 (headers)
ws.freeze_panes = "B1"   # fige uniquement la colonne A (libellés)
ws.freeze_panes = None   # déverrouille tout
```

---

## Conditional Formatting

### Import complet

```python
from openpyxl.formatting.rule import (
    ColorScaleRule,
    DataBarRule,
    IconSetRule,
    CellIsRule,
    FormulaRule,
)
from openpyxl.styles import PatternFill, Font, Border
```

---

### ColorScale — dégradé 2 ou 3 couleurs

```python
# Vert → Rouge (min → max) — pour des valeurs où haut = mauvais
rule = ColorScaleRule(
    start_type="min",  end_color="00833E",
    end_type="max",    start_color="C0392B",
)
ws.conditional_formatting.add("B2:B20", rule)

# Dégradé 3 couleurs : Rouge → Jaune → Vert
rule = ColorScaleRule(
    start_type="min",        start_color="C0392B",
    mid_type="percentile",   mid_value=50,  mid_color="F39C12",
    end_type="max",          end_color="00833E",
)
ws.conditional_formatting.add("C2:C20", rule)
```

---

### DataBar — barre de progression

```python
rule = DataBarRule(
    start_type="min",
    end_type="max",
    color="00833E",
    showValue=True,   # afficher la valeur en plus de la barre
)
ws.conditional_formatting.add("D2:D20", rule)
```

---

### IconSet — feux tricolores / flèches

```python
# Feux tricolores (cercles colorés)
rule = IconSetRule(
    icon_style="3TrafficLights1",
    type="percent",
    values=[0, 33, 67],
    showValue=True,
    reverse=False,
)
ws.conditional_formatting.add("E2:E20", rule)

# Styles disponibles :
# "3Arrows" | "3ArrowsGray" | "3Flags" | "3TrafficLights1"
# "3TrafficLights2" | "3Signs" | "3Symbols" | "3Symbols2"
# "4Arrows" | "4ArrowsGray" | "4Rating" | "4RedToBlack"
# "4TrafficLights" | "5Arrows" | "5ArrowsGray" | "5Rating" | "5Quarters"
```

---

### CellIsRule — valeur respectant une condition

```python
from openpyxl.styles import PatternFill, Font

# Négatifs en rouge
red_fill = PatternFill(start_color="FFE0E0", end_color="FFE0E0", fill_type="solid")
red_font = Font(color="C0392B", bold=True)
rule_neg = CellIsRule(
    operator="lessThan",
    formula=["0"],
    fill=red_fill,
    font=red_font,
)
ws.conditional_formatting.add("B2:D20", rule_neg)

# Valeurs supérieures à un seuil
green_fill = PatternFill(start_color="E8F5EE", end_color="E8F5EE", fill_type="solid")
rule_high = CellIsRule(operator="greaterThan", formula=["100000"], fill=green_fill)
ws.conditional_formatting.add("B2:B20", rule_high)

# Opérateurs disponibles :
# "between" | "notBetween" | "equal" | "notEqual"
# "greaterThan" | "lessThan" | "greaterThanOrEqual" | "lessThanOrEqual"
```

---

### FormulaRule — condition basée sur une formule

```python
# Colorier une ligne entière si colonne A = "Critique"
orange_fill = PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid")
rule = FormulaRule(
    formula=['$A2="Critique"'],   # $ sur la colonne, pas sur la ligne
    fill=orange_fill,
)
ws.conditional_formatting.add("A2:E20", rule)

# Colorier si valeur > moyenne de la colonne
rule = FormulaRule(
    formula=["B2>AVERAGE($B$2:$B$20)"],
    fill=green_fill,
)
ws.conditional_formatting.add("B2:B20", rule)
```

---

## Validation des données (listes déroulantes)

```python
from openpyxl.worksheet.datavalidation import DataValidation

# Liste déroulante depuis une plage
dv = DataValidation(
    type="list",
    formula1='"Actif,Inactif,En attente"',    # valeurs inline
    allow_blank=True,
    showDropDown=False,   # False = afficher le menu déroulant
)
dv.error      = "Valeur non autorisée"
dv.errorTitle = "Erreur de saisie"
dv.prompt     = "Choisir un statut"
ws.add_data_validation(dv)
dv.sqref = "F2:F100"   # plage cible

# Liste depuis une autre plage de cellules
dv2 = DataValidation(type="list", formula1="=$H$1:$H$5")
ws.add_data_validation(dv2)
dv2.sqref = "G2:G100"
```

---

## Pivot-like avec openpyxl (sans VBA)

openpyxl ne génère pas de TCD natifs. Pour une sortie pivot :

**Option 1 — Pandas `pivot_table` → écrire le résultat**
```python
import pandas as pd
from openpyxl.utils.dataframe import dataframe_to_rows

pivot = df.pivot_table(
    values="Revenue",
    index="Product",
    columns="Quarter",
    aggfunc="sum",
    margins=True,
    margins_name="Total",
)
pivot = pivot.round(0).astype(int)

ws = wb.create_sheet("Pivot")
for r in dataframe_to_rows(pivot, index=True, header=True):
    ws.append(r)

# Styliser header et index column manuellement
```

**Option 2 — xlsxwriter** (write-only, meilleur support TCD statique)
```python
# xlsxwriter ne peut pas lire/modifier des fichiers existants
# mais produit des TCD et charts plus riches
import xlsxwriter
```

---

## Écriture d'un DataFrame complet

```python
import pandas as pd
from openpyxl.utils.dataframe import dataframe_to_rows

df: pd.DataFrame = ...   # votre données

ws = wb.active
for r_idx, row in enumerate(
    dataframe_to_rows(df, index=False, header=True), start=1
):
    for c_idx, value in enumerate(row, start=1):
        cell = ws.cell(row=r_idx, column=c_idx, value=value)
        if r_idx == 1:
            cell.style = "Header1"
        else:
            # Appliquer style selon type colonne
            if isinstance(value, float):
                cell.style = "DataNum"
            else:
                cell.style = "DataText"
```
