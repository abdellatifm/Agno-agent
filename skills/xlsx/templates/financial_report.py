"""
Rapport financier multi-feuilles — template Natixis
====================================================
Feuilles :
  1. Couverture    — titre, métadonnées
  2. Synthèse      — KPIs + chart barres trimestrel
  3. P&L détaillé  — tableau formaté, négatifs en rouge, total
  4. Données       — table brute avec autofilter

Usage :
    python financial_report.py              # → rapport_financier.xlsx
    python financial_report.py --out /tmp/  # → /tmp/rapport_financier.xlsx
"""
from __future__ import annotations

import argparse
import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import (
    Alignment, Border, Font, NamedStyle, PatternFill, Side,
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ── Palette ───────────────────────────────────────────────────────────────────
PRIMARY    = "00833E"
DARK_GREEN = "005C2E"
LIGHT_GREEN= "E8F5EE"
NAVY       = "1B2A4A"
GRAY_DARK  = "4A4A4A"
GRAY_MID   = "9B9B9B"
GRAY_LIGHT = "F5F5F5"
WHITE      = "FFFFFF"
RED_NEG    = "C0392B"
RED_FILL   = "FFE8E8"

# ── Données fictives ──────────────────────────────────────────────────────────
QUARTERS = ["Q1 2024", "Q2 2024", "Q3 2024", "Q4 2024"]

PNL_DATA = [
    # (Libellé,          Q1,      Q2,      Q3,      Q4)
    ("Revenus de gestion",   4_200,   4_800,   4_650,   5_100),
    ("Revenus de conseil",   1_100,   1_250,   1_180,   1_420),
    ("Autres revenus",         320,     290,     310,     380),
    ("Frais de personnel",  -2_800,  -2_900,  -2_850,  -3_000),
    ("Frais généraux",        -680,    -720,    -710,    -750),
    ("Amortissements",        -210,    -210,    -210,    -210),
    ("Charges exceptionnelles",  0,      -80,       0,    -120),
]

KPIS = [
    ("AUM total (Md€)",       "42.3",  "+8.2%"),
    ("Revenus nets (M€)",     "22.1",  "+12.4%"),
    ("Ratio coûts/revenus",   "63.4%", "-2.1pp"),
    ("Nb clients actifs",     "1 847", "+134"),
]


# ── Helpers styles ────────────────────────────────────────────────────────────

def _thin(color=GRAY_MID):
    s = Side(style="thin", color=color)
    return s

def _thick(color=PRIMARY):
    return Side(style="medium", color=color)

def _no():
    return Side(style=None)

def _border(**kwargs):
    defaults = dict(left=_no(), right=_no(), top=_no(), bottom=_no())
    defaults.update(kwargs)
    return Border(**defaults)


def register_styles(wb: Workbook) -> None:
    """Enregistrer tous les NamedStyles une seule fois."""
    # Header 1 — fond vert
    h1 = NamedStyle("H1")
    h1.font = Font("Calibri", size=11, bold=True, color=WHITE)
    h1.fill = PatternFill("solid", fgColor=PRIMARY)
    h1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    h1.border = _border(bottom=_thick())
    wb.add_named_style(h1)

    # Header 2 — fond navy
    h2 = NamedStyle("H2")
    h2.font = Font("Calibri", size=10, bold=True, color=WHITE)
    h2.fill = PatternFill("solid", fgColor=NAVY)
    h2.alignment = Alignment(horizontal="center", vertical="center")
    h2.border = _border(bottom=_thin())
    wb.add_named_style(h2)

    # SubHeader — libellés lignes
    sh = NamedStyle("SH")
    sh.font = Font("Calibri", size=10, bold=False, color=GRAY_DARK)
    sh.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    sh.border = _border(bottom=_thin())
    wb.add_named_style(sh)

    # Données monétaires
    dm = NamedStyle("DM")
    dm.font = Font("Calibri", size=10, color=GRAY_DARK)
    dm.alignment = Alignment(horizontal="right", vertical="center")
    dm.border = _border(bottom=_thin())
    dm.number_format = '#,##0\\ "k€"'
    wb.add_named_style(dm)

    # Total
    tot = NamedStyle("TOT")
    tot.font = Font("Calibri", size=10, bold=True, color=NAVY)
    tot.fill = PatternFill("solid", fgColor=LIGHT_GREEN)
    tot.alignment = Alignment(horizontal="right", vertical="center")
    tot.border = _border(top=_thick(), bottom=_thick())
    tot.number_format = '#,##0\\ "k€"'
    wb.add_named_style(tot)

    tot_lbl = NamedStyle("TOT_LBL")
    tot_lbl.font = Font("Calibri", size=10, bold=True, color=NAVY)
    tot_lbl.fill = PatternFill("solid", fgColor=LIGHT_GREEN)
    tot_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    tot_lbl.border = _border(top=_thick(), bottom=_thick())
    wb.add_named_style(tot_lbl)

    # Texte simple
    txt = NamedStyle("TXT")
    txt.font = Font("Calibri", size=10, color=GRAY_DARK)
    txt.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    txt.border = _border(bottom=_thin())
    wb.add_named_style(txt)


# ── Feuille 1 : Couverture ────────────────────────────────────────────────────

def build_cover(wb: Workbook) -> None:
    ws = wb.active
    ws.title = "Couverture"
    ws.sheet_view.showGridLines = False

    for col in ["A", "B", "C", "D", "E", "F"]:
        ws.column_dimensions[col].width = 20
    for row in range(1, 30):
        ws.row_dimensions[row].height = 22

    # Fond vert pour le bloc titre
    green_fill = PatternFill("solid", fgColor=PRIMARY)
    for r in range(3, 10):
        for c in range(1, 7):
            ws.cell(r, c).fill = green_fill

    ws.merge_cells("A3:F3")
    ws.merge_cells("A4:F7")
    ws.merge_cells("A8:F9")

    ws["A3"].value = "NATIXIS INVESTMENT MANAGERS"
    ws["A3"].font = Font("Calibri", size=12, bold=True, color=LIGHT_GREEN)
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")

    ws["A4"].value = "Rapport de Performance\nFinancière 2024"
    ws["A4"].font = Font("Calibri", size=28, bold=True, color=WHITE)
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["A8"].value = f"Généré le {datetime.date.today().strftime('%d/%m/%Y')} — Confidentiel"
    ws["A8"].font = Font("Calibri", size=10, color=LIGHT_GREEN)
    ws["A8"].alignment = Alignment(horizontal="center", vertical="center")

    # Métadonnées
    meta = [
        ("Période",     "Q1 — Q4 2024"),
        ("Entité",      "NIM France"),
        ("Auteur",      "Direction Financière"),
        ("Statut",      "Draft"),
    ]
    ws.merge_cells("B12:C12")
    ws.merge_cells("D12:E12")
    ws["B12"].value = "Champ"
    ws["D12"].value = "Valeur"
    for cell in [ws["B12"], ws["D12"]]:
        cell.font = Font("Calibri", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for i, (k, v) in enumerate(meta, start=13):
        ws.merge_cells(f"B{i}:C{i}")
        ws.merge_cells(f"D{i}:E{i}")
        ws[f"B{i}"].value = k
        ws[f"D{i}"].value = v
        ws[f"B{i}"].font = Font("Calibri", size=10, bold=True, color=GRAY_DARK)
        ws[f"D{i}"].font = Font("Calibri", size=10, color=GRAY_DARK)
        for col in ["B", "D"]:
            ws[f"{col}{i}"].border = _border(bottom=_thin())
            ws[f"{col}{i}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[i].height = 20


# ── Feuille 2 : Synthèse ──────────────────────────────────────────────────────

def build_synthese(wb: Workbook) -> None:
    ws = wb.create_sheet("Synthèse")
    ws.sheet_view.showGridLines = False

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 22
    for col in ["C", "D", "E", "F"]:
        ws.column_dimensions[col].width = 16
    ws.column_dimensions["G"].width = 3
    ws.column_dimensions["H"].width = 3
    ws.column_dimensions["I"].width = 22

    # Titre
    ws.merge_cells("B1:F1")
    ws["B1"].value = "SYNTHÈSE — Indicateurs clés 2024"
    ws["B1"].font = Font("Calibri", size=14, bold=True, color=NAVY)
    ws["B1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 32

    # KPI cards
    ws.merge_cells("B3:C3")
    ws["B3"].value = "Indicateurs clés"
    ws["B3"].style = "H1"
    ws.merge_cells("D3:D3")
    ws["D3"].value = "Valeur"
    ws["D3"].style = "H2"
    ws.merge_cells("E3:E3")
    ws["E3"].value = "Variation"
    ws["E3"].style = "H2"
    ws.row_dimensions[3].height = 24

    for i, (label, value, delta) in enumerate(KPIS, start=4):
        ws.merge_cells(f"B{i}:C{i}")
        ws[f"B{i}"].value = label
        ws[f"B{i}"].style = "TXT"
        ws[f"D{i}"].value = value
        ws[f"D{i}"].style = "TXT"
        ws[f"D{i}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"E{i}"].value = delta
        color = RED_NEG if delta.startswith("-") else DARK_GREEN
        ws[f"E{i}"].font = Font("Calibri", size=10, bold=True, color=color)
        ws[f"E{i}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"E{i}"].border = _border(bottom=_thin())
        ws.row_dimensions[i].height = 20

    # Données pour le chart
    chart_start_row = 10
    ws[f"B{chart_start_row}"].value = "Trimestre"
    ws[f"B{chart_start_row}"].style = "H1"

    for j, q in enumerate(QUARTERS, start=1):
        col_l = get_column_letter(2 + j)
        ws.cell(chart_start_row, 2 + j).value = q
        ws.cell(chart_start_row, 2 + j).style = "H2"

    # Revenus et résultat net
    revenues = [sum(row[1:]) for row in PNL_DATA if row[1] > 0][:4]
    rev_row = [sum(r[i + 1] for r in PNL_DATA if r[i + 1] > 0) for i in range(4)]
    net_row = [sum(r[i + 1] for r in PNL_DATA) for i in range(4)]

    for i, label_vals in enumerate([("Revenus totaux", rev_row), ("Résultat net", net_row)], start=1):
        label, vals = label_vals
        r = chart_start_row + i
        ws.cell(r, 2).value = label
        ws.cell(r, 2).style = "SH"
        for j, v in enumerate(vals, start=1):
            c = ws.cell(r, 2 + j, value=v)
            c.style = "DM"
        ws.row_dimensions[r].height = 20

    # Chart barres + courbe
    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.title = "Revenus vs Résultat net (k€)"
    bar.style = 10
    bar.width = 18
    bar.height = 11
    bar.y_axis.numFmt = "#,##0"
    bar.y_axis.title = "k€"

    data = Reference(ws, min_col=3, max_col=6, min_row=chart_start_row, max_row=chart_start_row + 1)
    cats = Reference(ws, min_col=3, max_col=6, min_row=chart_start_row)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.series[0].graphicalProperties.solidFill = PRIMARY

    line = LineChart()
    line_data = Reference(ws, min_col=3, max_col=6, min_row=chart_start_row, max_row=chart_start_row + 2)
    line.add_data(line_data, titles_from_data=True)
    # Garder uniquement la série résultat net
    line.series = [line.series[-1]]
    line.series[0].graphicalProperties.line.solidFill = RED_NEG
    line.series[0].graphicalProperties.line.width = 25400
    line.y_axis.axId = 200
    line.y_axis.crosses = "max"
    line.y_axis.title = "Résultat (k€)"
    line.x_axis.axId = 10
    line.x_axis.delete = True

    bar += line
    ws.add_chart(bar, "B14")


# ── Feuille 3 : P&L ──────────────────────────────────────────────────────────

def build_pnl(wb: Workbook) -> None:
    ws = wb.create_sheet("P&L")
    ws.sheet_view.showGridLines = False

    ws.column_dimensions["A"].width = 32
    for col in ["B", "C", "D", "E"]:
        ws.column_dimensions[col].width = 14
    ws.column_dimensions["F"].width = 14

    ws.freeze_panes = "B2"

    # Header
    ws.row_dimensions[1].height = 28
    ws["A1"].value = "Compte de résultat (k€)"
    ws["A1"].style = "H1"
    for j, q in enumerate(QUARTERS, start=2):
        col_l = get_column_letter(j)
        ws[f"{col_l}1"].value = q
        ws[f"{col_l}1"].style = "H2"
    ws["F1"].value = "Total 2024"
    ws["F1"].style = "H2"

    # Lignes P&L
    for i, (label, *values) in enumerate(PNL_DATA, start=2):
        ws.row_dimensions[i].height = 20
        ws[f"A{i}"].value = label
        ws[f"A{i}"].style = "SH"
        for j, v in enumerate(values, start=2):
            c = ws.cell(i, j, value=v)
            c.style = "DM"
        # Total ligne (formule)
        total_cell = ws.cell(i, 6)
        total_cell.value = f"=SUM(B{i}:E{i})"
        total_cell.style = "DM"

    # Ligne Total
    total_row = len(PNL_DATA) + 2
    ws.row_dimensions[total_row].height = 22
    ws[f"A{total_row}"].value = "Résultat net"
    ws[f"A{total_row}"].style = "TOT_LBL"
    for col_n in range(2, 7):
        col_l = get_column_letter(col_n)
        cell = ws.cell(total_row, col_n)
        cell.value = f"=SUM({col_l}2:{col_l}{total_row - 1})"
        cell.style = "TOT"

    # Conditional formatting : négatifs en rouge
    red_fill = PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid")
    red_font = Font("Calibri", size=10, color=RED_NEG, bold=True)
    from openpyxl.formatting.rule import CellIsRule
    ws.conditional_formatting.add(
        f"B2:F{total_row - 1}",
        CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=red_font),
    )

    # Ligne de séparation entre revenus et charges
    sep_row = 4  # après les 3 lignes de revenus
    for col_n in range(1, 7):
        ws.cell(sep_row, col_n).border = _border(bottom=_thick())

    # Page setup
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.print_title_rows = "1:1"


# ── Feuille 4 : Données brutes ────────────────────────────────────────────────

def build_data(wb: Workbook) -> None:
    ws = wb.create_sheet("Données")

    ws.column_dimensions["A"].width = 32
    for col in ["B", "C", "D", "E", "F"]:
        ws.column_dimensions[col].width = 14

    headers = ["Ligne P&L", "Q1 2024", "Q2 2024", "Q3 2024", "Q4 2024", "Total 2024"]
    for j, h in enumerate(headers, start=1):
        cell = ws.cell(1, j, value=h)
        cell.style = "H1" if j == 1 else "H2"
    ws.row_dimensions[1].height = 24

    for i, (label, *values) in enumerate(PNL_DATA, start=2):
        ws.row_dimensions[i].height = 20
        ws.cell(i, 1, value=label).style = "TXT"
        for j, v in enumerate(values, start=2):
            c = ws.cell(i, j, value=v)
            c.style = "DM"
        ws.cell(i, 6, value=sum(values)).style = "DM"

    last_row = len(PNL_DATA) + 1
    tab = Table(displayName="DataBrutes", ref=f"A1:F{last_row}")
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9",
        showRowStripes=True,
    )
    ws.add_table(tab)
    ws.freeze_panes = "A2"


# ── Entry point ───────────────────────────────────────────────────────────────

def build(output_path: Path) -> Path:
    wb = Workbook()
    register_styles(wb)

    build_cover(wb)
    build_synthese(wb)
    build_pnl(wb)
    build_data(wb)

    # Activer la feuille Synthèse à l'ouverture
    wb.active = wb["Synthèse"]

    wb.save(output_path)
    print(f"✓ Fichier généré : {output_path}")
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=".", help="Répertoire de sortie")
    args = parser.parse_args()

    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)
    build(out_dir / "rapport_financier.xlsx")
