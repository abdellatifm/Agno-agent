# Styling openpyxl — Palette & NamedStyles

## Palette Natixis

```python
# Ajuster selon le brand guide en vigueur
PRIMARY       = "00833E"   # Vert Natixis principal     (#00833E)
DARK_GREEN    = "005C2E"   # Vert foncé                 (#005C2E)
LIGHT_GREEN   = "E8F5EE"   # Vert très clair (fond)     (#E8F5EE)
NAVY          = "1B2A4A"   # Bleu marine (titres)       (#1B2A4A)
GRAY_DARK     = "4A4A4A"   # Texte secondaire           (#4A4A4A)
GRAY_MID      = "9B9B9B"   # Bordures légères           (#9B9B9B)
GRAY_LIGHT    = "F5F5F5"   # Fond alternance lignes     (#F5F5F5)
WHITE         = "FFFFFF"
RED_NEG       = "C0392B"   # Valeurs négatives          (#C0392B)
ORANGE_WARN   = "E67E22"   # Avertissement              (#E67E22)
BLUE_INFO     = "2980B9"   # Accent info                (#2980B9)
```

> **Note** : openpyxl attend les couleurs **sans `#`**, en hex 6 caractères majuscules ou minuscules.

---

## NamedStyle — à enregistrer une fois par workbook

```python
from openpyxl import Workbook
from openpyxl.styles import (
    NamedStyle, Font, PatternFill, Border, Side, Alignment, numbers
)

def register_styles(wb: Workbook) -> None:
    """Enregistrer tous les styles nommés. Appeler juste après wb = Workbook()."""

    thin  = Side(style="thin",   color="9B9B9B")
    thick = Side(style="medium", color="00833E")
    no    = Side(style=None)

    def border(left=no, right=no, top=no, bottom=no):
        return Border(left=left, right=right, top=top, bottom=bottom)

    # ── Header principal (fond vert, texte blanc) ─────────────────────────
    h1 = NamedStyle(name="Header1")
    h1.font      = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    h1.fill      = PatternFill("solid", fgColor="00833E")
    h1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    h1.border    = border(bottom=thick)
    h1.number_format = "@"          # texte pur
    wb.add_named_style(h1)

    # ── Header secondaire (fond navy) ─────────────────────────────────────
    h2 = NamedStyle(name="Header2")
    h2.font      = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    h2.fill      = PatternFill("solid", fgColor="1B2A4A")
    h2.alignment = Alignment(horizontal="center", vertical="center")
    h2.border    = border(bottom=thin)
    wb.add_named_style(h2)

    # ── Sous-header (fond vert clair) ─────────────────────────────────────
    h3 = NamedStyle(name="SubHeader")
    h3.font      = Font(name="Calibri", size=10, bold=True, color="005C2E")
    h3.fill      = PatternFill("solid", fgColor="E8F5EE")
    h3.alignment = Alignment(horizontal="left", vertical="center")
    h3.border    = border(top=thin, bottom=thin)
    wb.add_named_style(h3)

    # ── Donnée numérique standard ─────────────────────────────────────────
    dn = NamedStyle(name="DataNum")
    dn.font         = Font(name="Calibri", size=10, color="4A4A4A")
    dn.alignment    = Alignment(horizontal="right", vertical="center")
    dn.border       = border(bottom=thin)
    dn.number_format = '#,##0.00'
    wb.add_named_style(dn)

    # ── Données monétaires (€) ────────────────────────────────────────────
    dm = NamedStyle(name="DataMoney")
    dm.font         = Font(name="Calibri", size=10, color="4A4A4A")
    dm.alignment    = Alignment(horizontal="right", vertical="center")
    dm.border       = border(bottom=thin)
    dm.number_format = '#,##0\\ "€";[Red]-#,##0\\ "€"'
    wb.add_named_style(dm)

    # ── Données pourcentage ───────────────────────────────────────────────
    dp = NamedStyle(name="DataPct")
    dp.font         = Font(name="Calibri", size=10, color="4A4A4A")
    dp.alignment    = Alignment(horizontal="right", vertical="center")
    dp.border       = border(bottom=thin)
    dp.number_format = '0.0%'
    wb.add_named_style(dp)

    # ── Ligne Total (gras, bordure épaisse haut) ──────────────────────────
    tot = NamedStyle(name="Total")
    tot.font         = Font(name="Calibri", size=10, bold=True, color="1B2A4A")
    tot.fill         = PatternFill("solid", fgColor="E8F5EE")
    tot.alignment    = Alignment(horizontal="right", vertical="center")
    tot.border       = border(top=thick, bottom=thick)
    tot.number_format = '#,##0\\ "€"'
    wb.add_named_style(tot)

    # ── Texte simple ──────────────────────────────────────────────────────
    txt = NamedStyle(name="DataText")
    txt.font      = Font(name="Calibri", size=10, color="4A4A4A")
    txt.alignment = Alignment(horizontal="left", vertical="center")
    txt.border    = border(bottom=thin)
    wb.add_named_style(txt)

    # ── KPI card : grande valeur ──────────────────────────────────────────
    kpi = NamedStyle(name="KpiValue")
    kpi.font      = Font(name="Calibri", size=20, bold=True, color="00833E")
    kpi.alignment = Alignment(horizontal="center", vertical="center")
    wb.add_named_style(kpi)

    # ── KPI card : label ──────────────────────────────────────────────────
    kpil = NamedStyle(name="KpiLabel")
    kpil.font      = Font(name="Calibri", size=9, color="9B9B9B")
    kpil.alignment = Alignment(horizontal="center", vertical="center")
    wb.add_named_style(kpil)
```

---

## Formats nombre courants (number_format)

```python
# Entiers
'#,##0'                          # 1 234 567
'#,##0;[Red]-#,##0'             # négatifs en rouge

# Décimaux
'#,##0.00'                       # 1 234 567.89
'#,##0.0'                        # 1 234 567.9

# Monétaire
'#,##0\\ "€"'                   # 1 234 € (espace insécable)
'#,##0\\ "€";[Red]-#,##0\\ "€"' # négatifs rouge
'_($* #,##0.00_)'               # format US dollar

# Pourcentage
'0%'                             # 42%
'0.0%'                           # 42.3%
'0.00%'                          # 42.31%

# Dates
'DD/MM/YYYY'                     # 31/12/2024
'MMM-YY'                         # Déc-24
'YYYY-MM-DD'                     # 2024-12-31

# Texte pur
'@'

# Milliers (k€)
'#,##0\\ "k€"'

# Millions
'0.0\\ "M€"'
```

---

## Dimensions colonnes et lignes

```python
# Largeur colonne (en caractères, ~7px par unité)
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 14

# Hauteur ligne (en points)
ws.row_dimensions[1].height = 30   # header
ws.row_dimensions[2].height = 20

# Masquer une colonne
ws.column_dimensions["F"].hidden = True

# Largeur auto approximative (pas de méthode native → estimer)
def auto_width(ws, col_letter: str, padding: int = 2) -> None:
    max_len = 0
    for cell in ws[col_letter]:
        try:
            max_len = max(max_len, len(str(cell.value or "")))
        except Exception:
            pass
    ws.column_dimensions[col_letter].width = min(max_len + padding, 60)
```

---

## Fusion de cellules

```python
ws.merge_cells("A1:F1")
ws["A1"].value     = "Rapport Financier Q4 2024"
ws["A1"].style     = "Header1"
ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
# Après merge, styler uniquement la cellule top-left
```

---

## Fond alternance lignes (zébré sans Table)

```python
from openpyxl.styles import PatternFill

fill_even = PatternFill("solid", fgColor="F5F5F5")
fill_odd  = PatternFill("solid", fgColor="FFFFFF")

for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=last_row), start=2):
    fill = fill_even if row_idx % 2 == 0 else fill_odd
    for cell in row:
        cell.fill = fill
```

---

## Page setup (impression)

```python
from openpyxl.worksheet.page import PageMargins

ws.page_setup.orientation     = "landscape"   # ou "portrait"
ws.page_setup.paperSize        = 9            # A4
ws.page_setup.fitToPage        = True
ws.page_setup.fitToWidth       = 1
ws.page_setup.fitToHeight      = 0
ws.print_title_rows            = "1:2"        # répéter les 2 premières lignes
ws.page_margins                = PageMargins(left=0.5, right=0.5, top=0.75, bottom=0.75)
ws.oddHeader.center.text       = "Natixis — Confidentiel"
ws.oddFooter.right.text        = "Page &P / &N"
```
