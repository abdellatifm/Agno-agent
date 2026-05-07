"""
Dashboard KPIs — template Natixis
==================================
Une seule feuille avec :
  • Cartes KPI (grande valeur + label + variation)
  • Traffic light (feux tricolores) sur objectifs
  • Chart barres mensuel
  • Chart courbe tendance avec axe secondaire

Usage :
    python kpi_dashboard.py              # → kpi_dashboard.xlsx
    python kpi_dashboard.py --out /tmp/
"""
from __future__ import annotations

import argparse
import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, IconSetRule
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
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
ORANGE     = "E67E22"

# ── Données fictives ──────────────────────────────────────────────────────────
MONTHS = ["Jan", "Fév", "Mar", "Avr", "Mai", "Jun",
          "Jul", "Aoû", "Sep", "Oct", "Nov", "Déc"]

MONTHLY_AUM   = [40.1, 40.8, 41.2, 40.5, 41.8, 42.0,
                  41.5, 42.1, 42.8, 43.0, 42.5, 43.2]
MONTHLY_FLOWS = [+0.8, +0.6, +0.5, -0.3, +1.1, +0.4,
                 -0.5, +0.7, +0.9, +0.4, -0.3, +0.8]
MONTHLY_REV   = [1.6, 1.7, 1.8, 1.7, 1.9, 1.9,
                 1.8, 1.9, 2.0, 2.1, 2.0, 2.1]

# KPIs : (label, valeur, unité, objectif, réalisation_pct)
KPIS = [
    ("AUM",              "43.2 Md€", "+8.2%",  "42.0 Md€",  103),
    ("Collecte nette",   "+5.1 Md€", "YTD",    "+4.0 Md€",   128),
    ("Revenus nets",     "22.1 M€",  "+12.4%", "20.0 M€",    110),
    ("NPS",              "62",        "+4 pts", "55",          113),
]

OBJECTIVES = [
    # (Libellé, Réalisé, Objectif, Unité)
    ("Collecte nette",      5.1, 4.0, "Md€"),
    ("Taux de rétention",  96.2, 95.0, "%"),
    ("Nouveaux clients",    312, 280, "clients"),
    ("Revenus conseil",     4.8, 5.0, "M€"),
    ("Ratio C/R",          63.4, 65.0, "%"),
]


# ── Styles ────────────────────────────────────────────────────────────────────

def _side(style="thin", color=GRAY_MID):
    return Side(style=style, color=color)

def _border(left=None, right=None, top=None, bottom=None):
    def s(v): return v or Side(style=None)
    return Border(left=s(left), right=s(right), top=s(top), bottom=s(bottom))


def register_styles(wb: Workbook) -> None:
    # Header principal
    h = NamedStyle("HDR")
    h.font = Font("Calibri", size=11, bold=True, color=WHITE)
    h.fill = PatternFill("solid", fgColor=PRIMARY)
    h.alignment = Alignment(horizontal="center", vertical="center")
    h.border = _border(bottom=_side("medium", PRIMARY))
    wb.add_named_style(h)

    # Header navy
    h2 = NamedStyle("HDR2")
    h2.font = Font("Calibri", size=10, bold=True, color=WHITE)
    h2.fill = PatternFill("solid", fgColor=NAVY)
    h2.alignment = Alignment(horizontal="center", vertical="center")
    wb.add_named_style(h2)

    # KPI valeur (gros chiffre vert)
    kv = NamedStyle("KV")
    kv.font = Font("Calibri", size=22, bold=True, color=PRIMARY)
    kv.alignment = Alignment(horizontal="center", vertical="center")
    wb.add_named_style(kv)

    # KPI variation
    kd = NamedStyle("KD")
    kd.font = Font("Calibri", size=10, bold=True, color=DARK_GREEN)
    kd.alignment = Alignment(horizontal="center", vertical="center")
    wb.add_named_style(kd)

    # KPI label
    kl = NamedStyle("KL")
    kl.font = Font("Calibri", size=9, color=GRAY_MID)
    kl.alignment = Alignment(horizontal="center", vertical="center")
    wb.add_named_style(kl)

    # Données texte
    dt = NamedStyle("DT")
    dt.font = Font("Calibri", size=10, color=GRAY_DARK)
    dt.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    dt.border = _border(bottom=_side())
    wb.add_named_style(dt)

    # Données nombre
    dn = NamedStyle("DN")
    dn.font = Font("Calibri", size=10, color=GRAY_DARK)
    dn.alignment = Alignment(horizontal="right", vertical="center")
    dn.border = _border(bottom=_side())
    dn.number_format = "#,##0.0"
    wb.add_named_style(dn)

    # Données pourcentage
    dp = NamedStyle("DP")
    dp.font = Font("Calibri", size=10, color=GRAY_DARK)
    dp.alignment = Alignment(horizontal="right", vertical="center")
    dp.border = _border(bottom=_side())
    dp.number_format = "0.0%"
    wb.add_named_style(dp)


# ── KPI cards ─────────────────────────────────────────────────────────────────

def _kpi_card(ws, col: int, row_val: int, label: str, value: str, delta: str) -> None:
    """Dessine une carte KPI sur 3 lignes : valeur / delta / label."""
    col_l = get_column_letter(col)

    # Fond de la carte
    card_fill = PatternFill("solid", fgColor=LIGHT_GREEN)
    for r in range(row_val, row_val + 3):
        for c_offset in range(3):
            cell = ws.cell(r, col + c_offset)
            cell.fill = card_fill

    # Bordure externe de la carte
    thick_border = _side("medium", PRIMARY)
    no = Side(style=None)
    # Haut
    for c_offset in range(3):
        ws.cell(row_val, col + c_offset).border = _border(top=thick_border)
    # Bas
    for c_offset in range(3):
        ws.cell(row_val + 2, col + c_offset).border = _border(bottom=thick_border)
    # Gauche
    for r in range(row_val, row_val + 3):
        ws.cell(r, col).border = _border(left=thick_border)
    # Droite
    for r in range(row_val, row_val + 3):
        ws.cell(r, col + 2).border = _border(right=thick_border)

    # Valeur (grande)
    ws.merge_cells(f"{get_column_letter(col)}{row_val}:{get_column_letter(col+2)}{row_val}")
    ws.cell(row_val, col).value = value
    ws.cell(row_val, col).style = "KV"
    ws.row_dimensions[row_val].height = 36

    # Delta
    ws.merge_cells(f"{get_column_letter(col)}{row_val+1}:{get_column_letter(col+2)}{row_val+1}")
    ws.cell(row_val + 1, col).value = delta
    ws.cell(row_val + 1, col).style = "KD"
    ws.row_dimensions[row_val + 1].height = 18

    # Label
    ws.merge_cells(f"{get_column_letter(col)}{row_val+2}:{get_column_letter(col+2)}{row_val+2}")
    ws.cell(row_val + 2, col).value = label
    ws.cell(row_val + 2, col).style = "KL"
    ws.row_dimensions[row_val + 2].height = 18


# ── Build dashboard ───────────────────────────────────────────────────────────

def build_dashboard(wb: Workbook) -> None:
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines = False

    # Dimensions colonnes
    col_widths = {
        "A": 2,   "B": 14, "C": 2, "D": 14, "E": 2,
        "F": 14,  "G": 2,  "H": 14, "I": 2,
        "J": 20,  "K": 12, "L": 12, "M": 12, "N": 3,
    }
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    # Titre global
    ws.merge_cells("B1:H1")
    ws["B1"].value = f"Dashboard KPIs — {datetime.date.today().strftime('%B %Y')}"
    ws["B1"].font = Font("Calibri", size=16, bold=True, color=NAVY)
    ws["B1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 36

    # Section titre KPIs
    ws.merge_cells("B2:H2")
    ws["B2"].value = "▌ Indicateurs clés"
    ws["B2"].font = Font("Calibri", size=11, bold=True, color=PRIMARY)
    ws["B2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 22

    # 4 cartes KPI (col B, D, F, H — décalées de 3 colonnes via séparateur)
    card_start_row = 3
    card_cols = [2, 4, 6, 8]  # B, D, F, H
    for col, (label, value, delta, _obj, _pct) in zip(card_cols, KPIS):
        _kpi_card(ws, col, card_start_row, label, value, delta)

    current_row = card_start_row + 4

    # Section titre objectifs
    ws.merge_cells(f"B{current_row}:H{current_row}")
    ws[f"B{current_row}"].value = "▌ Suivi des objectifs 2024"
    ws[f"B{current_row}"].font = Font("Calibri", size=11, bold=True, color=PRIMARY)
    ws[f"B{current_row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[current_row].height = 22
    current_row += 1

    # Header tableau objectifs
    obj_headers = ["Objectif", "Réalisé", "Cible", "Statut"]
    obj_cols = [2, 4, 6, 8]  # B, D, F, H
    for col, hdr in zip(obj_cols, obj_headers):
        ws.cell(current_row, col).value = hdr
        ws.cell(current_row, col).style = "HDR2" if col > 2 else "HDR"
        ws.column_dimensions[get_column_letter(col)].width = 16
    ws.row_dimensions[current_row].height = 22
    current_row += 1

    obj_data_start = current_row

    # Lignes objectifs
    for label, realise, cible, unite in OBJECTIVES:
        ws.cell(current_row, 2).value = label
        ws.cell(current_row, 2).style = "DT"
        ws.cell(current_row, 4).value = realise
        ws.cell(current_row, 4).style = "DN"
        ws.cell(current_row, 4).number_format = f'#,##0.0\\ "{unite}"'
        ws.cell(current_row, 6).value = cible
        ws.cell(current_row, 6).style = "DN"
        ws.cell(current_row, 6).number_format = f'#,##0.0\\ "{unite}"'

        # Colonne Statut : valeur numérique pour IconSet
        # 100+ = atteint, 80-100 = partiel, <80 = non atteint
        pct = realise / cible if cible != 0 else 1
        ws.cell(current_row, 8).value = round(pct * 100, 1)
        ws.cell(current_row, 8).number_format = "0.0"
        ws.row_dimensions[current_row].height = 20
        current_row += 1

    obj_data_end = current_row - 1

    # Traffic light sur colonne Statut (H)
    ws.conditional_formatting.add(
        f"H{obj_data_start}:H{obj_data_end}",
        IconSetRule(
            icon_style="3TrafficLights1",
            type="num",
            values=[0, 80, 100],
            showValue=True,
            reverse=False,
        ),
    )

    current_row += 1

    # Section données mensuelles pour charts
    ws.merge_cells(f"B{current_row}:H{current_row}")
    ws[f"B{current_row}"].value = "▌ Évolution mensuelle"
    ws[f"B{current_row}"].font = Font("Calibri", size=11, bold=True, color=PRIMARY)
    ws[f"B{current_row}"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[current_row].height = 22
    current_row += 1

    data_header_row = current_row
    month_headers = ["Mois", "AUM (Md€)", "Collecte nette (Md€)", "Revenus (M€)"]
    for j, hdr in enumerate(month_headers, start=2):
        cell = ws.cell(data_header_row, j)
        cell.value = hdr
        cell.style = "H1" if j == 2 else "H2"
        ws.row_dimensions[data_header_row].height = 22

    current_row += 1
    data_start = current_row
    for i, month in enumerate(MONTHS):
        ws.cell(current_row, 2).value = month
        ws.cell(current_row, 2).style = "DT"
        ws.cell(current_row, 3).value = MONTHLY_AUM[i]
        ws.cell(current_row, 3).style = "DN"
        ws.cell(current_row, 4).value = MONTHLY_FLOWS[i]
        ws.cell(current_row, 4).style = "DN"
        ws.cell(current_row, 5).value = MONTHLY_REV[i]
        ws.cell(current_row, 5).style = "DN"
        ws.row_dimensions[current_row].height = 18
        current_row += 1
    data_end = current_row - 1

    # Color scale sur collecte nette (rouge négatif, vert positif)
    ws.conditional_formatting.add(
        f"D{data_start}:D{data_end}",
        CellIsRule(
            operator="lessThan",
            formula=["0"],
            fill=PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid"),
            font=Font("Calibri", size=10, color=RED_NEG),
        ),
    )

    # Chart 1 : AUM mensuel (barres)
    bar = BarChart()
    bar.type = "col"
    bar.title = "AUM mensuel (Md€)"
    bar.style = 10
    bar.width = 16
    bar.height = 10
    bar.y_axis.numFmt = "0.0"
    bar.y_axis.title = "Md€"

    data_ref = Reference(ws, min_col=3, max_col=3, min_row=data_header_row, max_row=data_end)
    cats_ref = Reference(ws, min_col=2, min_row=data_start, max_row=data_end)
    bar.add_data(data_ref, titles_from_data=True)
    bar.set_categories(cats_ref)
    bar.series[0].graphicalProperties.solidFill = PRIMARY

    ws.add_chart(bar, "J2")

    # Chart 2 : Revenus + Collecte (combo)
    combo = BarChart()
    combo.type = "col"
    combo.title = "Revenus & Collecte mensuelle"
    combo.style = 10
    combo.width = 16
    combo.height = 10
    combo.y_axis.numFmt = "0.00"
    combo.y_axis.title = "M€ / Md€"

    rev_ref = Reference(ws, min_col=5, max_col=5, min_row=data_header_row, max_row=data_end)
    combo.add_data(rev_ref, titles_from_data=True)
    combo.set_categories(cats_ref)
    combo.series[0].graphicalProperties.solidFill = NAVY

    flow_line = LineChart()
    flow_ref = Reference(ws, min_col=4, max_col=4, min_row=data_header_row, max_row=data_end)
    flow_line.add_data(flow_ref, titles_from_data=True)
    flow_line.y_axis.axId = 200
    flow_line.y_axis.crosses = "max"
    flow_line.y_axis.title = "Collecte (Md€)"
    flow_line.x_axis.axId = 10
    flow_line.x_axis.delete = True
    flow_line.series[0].graphicalProperties.line.solidFill = PRIMARY
    flow_line.series[0].graphicalProperties.line.width = 25400

    combo += flow_line
    ws.add_chart(combo, "J18")


# ── Entry point ───────────────────────────────────────────────────────────────

def build(output_path: Path) -> Path:
    wb = Workbook()
    register_styles(wb)
    build_dashboard(wb)
    wb.save(output_path)
    print(f"✓ Fichier généré : {output_path}")
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=".", help="Répertoire de sortie")
    args = parser.parse_args()
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)
    build(out_dir / "kpi_dashboard.xlsx")
