# Formules Excel dans openpyxl

> Les formules sont des **chaînes Python** assignées à `cell.value`.
> openpyxl les écrit telles quelles dans le fichier — Excel les calcule à l'ouverture.
> Toujours utiliser la syntaxe **anglaise** (SUM, NOT SOMME).

```python
ws["B12"].value = "=SUM(B2:B11)"
ws["C12"].value = f"=SUM(C2:C{last_row})"
```

---

## Construction dynamique de références

```python
from openpyxl.utils import get_column_letter

def col(n: int) -> str:
    """Numéro de colonne → lettre (1→A, 26→Z, 27→AA)."""
    return get_column_letter(n)

def ref(col_n: int, row: int, fixed_col=False, fixed_row=False) -> str:
    """Construit une référence cellule. $ si fixed."""
    c = ("$" if fixed_col else "") + col(col_n)
    r = ("$" if fixed_row else "") + str(row)
    return c + r

# Exemples
ref(2, 5)                    # "B5"
ref(2, 5, fixed_col=True)    # "$B5"
ref(2, 5, fixed_row=True)    # "B$5"
ref(2, 5, True, True)        # "$B$5"
```

---

## Formules courantes

### Agrégation

```python
"=SUM(B2:B11)"
"=AVERAGE(B2:B11)"
"=MIN(B2:B11)"
"=MAX(B2:B11)"
"=COUNT(B2:B11)"          # compte les cellules numériques
"=COUNTA(A2:A11)"         # compte les cellules non vides
"=MEDIAN(B2:B11)"
"=STDEV(B2:B11)"          # écart-type échantillon

# Somme conditionnelle
"=SUMIF(A2:A11,\"Produit A\",B2:B11)"
"=SUMIFS(C2:C11,A2:A11,\"A\",B2:B11,\">0\")"
"=COUNTIF(A2:A11,\"Actif\")"
"=AVERAGEIF(A2:A11,\"A\",B2:B11)"
```

### Logique

```python
"=IF(B2>0,\"Positif\",\"Négatif\")"
"=IF(B2>100000,\"Élevé\",IF(B2>50000,\"Moyen\",\"Faible\"))"
"=IFERROR(B2/C2,0)"                         # division par zéro safe
"=IFNA(VLOOKUP(A2,Sheet2!A:B,2,0),\"N/A\")" # VLOOKUP avec fallback
"=AND(B2>0,C2>0)"
"=OR(B2<0,C2<0)"
"=NOT(ISBLANK(A2))"
```

### Recherche

```python
# VLOOKUP : exact match (0 = exact, 1 = approximatif)
"=VLOOKUP(A2,Sheet2!$A:$D,3,0)"

# INDEX/MATCH — plus robuste que VLOOKUP (colonne variable)
"=INDEX(Sheet2!$C:$C,MATCH(A2,Sheet2!$A:$A,0))"

# INDEX/MATCH bidirectionnel
"=INDEX(Sheet2!$B$2:$E$10,MATCH(A2,Sheet2!$A$2:$A$10,0),MATCH(B1,Sheet2!$B$1:$E$1,0))"

# XLOOKUP (Excel 365 uniquement)
"=XLOOKUP(A2,Sheet2!A:A,Sheet2!C:C,\"Non trouvé\")"
```

### Texte

```python
"=CONCATENATE(A2,\" \",B2)"         # ou =A2&\" \"&B2
f'=TEXT(A2,"DD/MM/YYYY")'           # formatage date
"=LEFT(A2,3)"
"=RIGHT(A2,4)"
"=MID(A2,2,5)"
"=LEN(A2)"
"=UPPER(A2)"
"=LOWER(A2)"
"=PROPER(A2)"
"=TRIM(A2)"
"=SUBSTITUTE(A2,\"old\",\"new\")"
"=FIND(\":\",A2)"
```

### Date & Heure

```python
"=TODAY()"
"=NOW()"
"=YEAR(A2)"
"=MONTH(A2)"
"=DAY(A2)"
"=DATE(2024,12,31)"
"=DATEDIF(A2,TODAY(),\"M\")"    # nombre de mois entre deux dates
"=EOMONTH(TODAY(),0)"           # dernier jour du mois courant
"=WORKDAY(TODAY(),30)"          # 30 jours ouvrés dans le futur
"=NETWORKDAYS(A2,B2)"          # jours ouvrés entre deux dates
```

### Financier

```python
# Variation %
f"=(B{r}-C{r})/ABS(C{r})"          # variation vs période précédente

# Contribution à la variation totale
f"=(B{r}-C{r})/$C${total_row}"

# Part de marché
f"=B{r}/SUM($B$2:$B${last_row})"

# CAGR (Taux de croissance annuel composé)
"=(B11/B2)^(1/9)-1"               # sur 9 ans (B2=début, B11=fin)

# VAN / NPV
"=NPV(0.1,B2:B11)"               # 10% de taux, flux B2:B11
"=IRR(B2:B11)"

# PMT (mensualité prêt)
"=PMT(5%/12,120,-100000)"        # 5%/an, 10 ans, 100k€
```

### Statistiques / Classement

```python
"=RANK(B2,$B$2:$B$11,0)"         # rang décroissant (0) ou croissant (1)
"=PERCENTILE($B$2:$B$11,0.75)"   # 75e percentile
"=LARGE($B$2:$B$11,3)"           # 3e plus grande valeur
"=SMALL($B$2:$B$11,1)"           # plus petite valeur
```

---

## Écriture d'une ligne Total avec formules

```python
from openpyxl.utils import get_column_letter

def write_total_row(ws, data_start_row: int, data_end_row: int,
                    col_start: int, col_end: int, label_col: int = 1) -> int:
    """Écrit une ligne Total avec SUM() pour chaque colonne numérique."""
    total_row = data_end_row + 1
    ws.cell(total_row, label_col).value = "Total"
    ws.cell(total_row, label_col).style = "Total"

    for col_n in range(col_start, col_end + 1):
        col_l = get_column_letter(col_n)
        formula = f"=SUM({col_l}{data_start_row}:{col_l}{data_end_row})"
        cell = ws.cell(total_row, col_n, value=formula)
        cell.style = "Total"

    return total_row
```

---

## Pitfalls formules

| Problème | Cause | Fix |
|----------|-------|-----|
| `#VALUE!` à l'ouverture | Syntaxe anglaise mal écrite | Vérifier l'orthographe (SUM pas SOMME) |
| Formule affichée comme texte | Cellule en format `@` (texte) | `cell.number_format = "General"` avant d'assigner |
| `#REF!` après insertion lignes | Plage hardcodée décalée | Utiliser des plages nommées ou des références absolues |
| Calcul non déclenché | openpyxl n'exécute pas les formules | Normal — Excel calcule à l'ouverture. Pour forcer : `wb.calculation.calcMode = "auto"` |
| Résultats `None` en lecture | Le cache de valeur est vide | Ouvrir avec `data_only=True` pour lire les valeurs calculées (fichier déjà ouvert dans Excel) |
