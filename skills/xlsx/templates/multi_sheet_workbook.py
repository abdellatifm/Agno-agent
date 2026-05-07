"""
Boilerplate multi-onglets avec styles cohérents
================================================
Pattern pour tout rapport multi-feuilles :
  • Fabrique de feuilles avec styles appliqués uniformément
  • Table des matières auto-générée (avec hyperliens)
  • Helpers réutilisables : write_section_header, write_data_block, auto_width

Usage :
    python multi_sheet_workbook.py              # → workbook_multi.xlsx
    python multi_sheet_workbook.py --out /tmp/
"""
from __future__ import annotations

import argparse
import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import (
    Alignment, Border, Font, NamedStyle, PatternFill, Side,
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

# ── Palette ───────────────────────────────────────────────────────────────────
PRIMARY    = "00833E"
DARK_GREEN = "005C2E"
LIGHT_GREEN= "E8F5EE"
NAVY       = "1B2A4A"
GRAY_DARK  = "4A4A4A"
GRAY_MID   = "9B9B9B"
GRAY_LIGHT = "F5F5F5"
WHITE      = "FFFFFF"


# ── Style helpers ─────────────────────────────────────────────────────────────

def _s(style="thin", color=GRAY_MID) -> Side:
    return Side(style=style, color=color)

def _no() -> Side:
    return Side(style=None)

def _b(left=None, right=None, top=None, bottom=None) -> Border:
    return Border(
        left=left or _no(), right=right or _no(),
        top=top or _no(),   bottom=bottom or _no(),
    )


def register_styles(wb: Workbook) -> None:
    """Styles partagés entre toutes les feuilles — appeler une seule fois."""

    def add(ns: NamedStyle) -> None:
        wb.add_named_style(ns)

    # Titre principal de feuille
    t = NamedStyle("SheetTitle")
    t.font = Font("Calibri", size=16, bold=True, color=NAVY)
    t.alignment = Alignment(horizontal="left", vertical="center")
    add(t)

    # En-tête de section (sous-titre)
    sh = NamedStyle("SectionHeader")
    sh.font = Font("Calibri", size=11, bold=True, color=WHITE)
    sh.fill = PatternFill("solid", fgColor=PRIMARY)
    sh.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    sh.border = _b(bottom=_s("medium", PRIMARY))
    add(sh)

    # En-tête de colonne tableau
    ch = NamedStyle("ColHeader")
    ch.font = Font("Calibri", size=10, bold=True, color=WHITE)
    ch.fill = PatternFill("solid", fgColor=NAVY)
    ch.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ch.border = _b(bottom=_s())
    add(ch)

    # Texte
    tx = NamedStyle("Txt")
    tx.font = Font("Calibri", size=10, color=GRAY_DARK)
    tx.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    tx.border = _b(bottom=_s())
    add(tx)

    # Nombre
    nm = NamedStyle("Num")
    nm.font = Font("Calibri", size=10, color=GRAY_DARK)
    nm.alignment = Alignment(horizontal="right", vertical="center")
    nm.border = _b(bottom=_s())
    nm.number_format = "#,##0.00"
    add(nm)

    # Monétaire
    mn = NamedStyle("Mon")
    mn.font = Font("Calibri", size=10, color=GRAY_DARK)
    mn.alignment = Alignment(horizontal="right", vertical="center")
    mn.border = _b(bottom=_s())
    mn.number_format = '#,##0\\ "k€"'
    add(mn)

    # Pourcentage
    pc = NamedStyle("Pct")
    pc.font = Font("Calibri", size=10, color=GRAY_DARK)
    pc.alignment = Alignment(horizontal="right", vertical="center")
    pc.border = _b(bottom=_s())
    pc.number_format = "0.0%"
    add(pc)

    # Total
    to = NamedStyle("Tot")
    to.font = Font("Calibri", size=10, bold=True, color=NAVY)
    to.fill = PatternFill("solid", fgColor=LIGHT_GREEN)
    to.alignment = Alignment(horizontal="right", vertical="center")
    to.border = _b(top=_s("medium", PRIMARY), bottom=_s("medium", PRIMARY))
    to.number_format = '#,##0\\ "k€"'
    add(to)

    # TOC lien
    tl = NamedStyle("TocLink")
    tl.font = Font("Calibri", size=10, color=PRIMARY, underline="single")
    tl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    add(tl)


# ── Utilitaires feuille ───────────────────────────────────────────────────────

def sheet_setup(ws: Worksheet, title: str, col_widths: dict[str, float] | None = None) -> None:
    """Configuration initiale commune à toutes les feuilles."""
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    if col_widths:
        for col, w in col_widths.items():
            ws.column_dimensions[col].width = w

    # Titre feuille en ligne 1
    ws.merge_cells(f"A1:{get_column_letter(max(len(col_widths or {}), 6))}1")
    ws["A1"].value = title
    ws["A1"].style = "SheetTitle"
    ws.row_dimensions[1].height = 36


def write_section_header(ws: Worksheet, row: int, label: str,
                          col_start: int = 1, col_end: int = 6) -> int:
    """Ligne de section en vert, retourne la prochaine ligne disponible."""
    ws.merge_cells(
        f"{get_column_letter(col_start)}{row}:{get_column_letter(col_end)}{row}"
    )
    ws.cell(row, col_start).value = label
    ws.cell(row, col_start).style = "SectionHeader"
    ws.row_dimensions[row].height = 22
    return row + 1


def write_col_headers(ws: Worksheet, row: int, headers: list[str],
                       col_start: int = 1) -> int:
    """Ligne d'en-têtes de colonnes, retourne la prochaine ligne."""
    ws.row_dimensions[row].height = 22
    for j, h in enumerate(headers, start=col_start):
        ws.cell(row, j).value = h
        ws.cell(row, j).style = "ColHeader"
    return row + 1


def write_data_block(
    ws: Worksheet,
    data: list[list[Any]],
    col_styles: list[str],   # "Txt" | "Num" | "Mon" | "Pct" par colonne
    start_row: int,
    start_col: int = 1,
    row_height: int = 18,
) -> int:
    """Écrit un bloc de données, retourne la prochaine ligne disponible."""
    for row_data in data:
        ws.row_dimensions[start_row].height = row_height
        for j, (value, style) in enumerate(zip(row_data, col_styles), start=start_col):
            ws.cell(start_row, j, value=value).style = style
        start_row += 1
    return start_row


def write_total_row(ws: Worksheet, row: int, label: str,
                     sum_range_rows: tuple[int, int],
                     col_start: int, col_end: int) -> None:
    """Ligne Total avec formule SUM."""
    ws.row_dimensions[row].height = 22
    ws.cell(row, col_start, value=label).style = "Tot"
    ws.cell(row, col_start).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col_n in range(col_start + 1, col_end + 1):
        col_l = get_column_letter(col_n)
        ws.cell(row, col_n).value = f"=SUM({col_l}{sum_range_rows[0]}:{col_l}{sum_range_rows[1]})"
        ws.cell(row, col_n).style = "Tot"


def auto_width(ws: Worksheet, col_letter: str, max_width: int = 50) -> None:
    max_len = 0
    for cell in ws[col_letter]:
        try:
            max_len = max(max_len, len(str(cell.value or "")))
        except Exception:
            pass
    ws.column_dimensions[col_letter].width = min(max_len + 3, max_width)


def add_table(ws: Worksheet, ref: str, name: str,
               style_name: str = "TableStyleMedium9") -> None:
    tab = Table(displayName=name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(name=style_name, showRowStripes=True)
    ws.add_table(tab)


# ── Table des matières ────────────────────────────────────────────────────────

def build_toc(wb: Workbook, sheet_meta: list[dict]) -> None:
    """
    Génère une feuille Table des matières avec hyperliens.

    sheet_meta : liste de dicts {"title": str, "description": str, "sheet": Worksheet}
    """
    ws = wb.create_sheet("Table des matières", 0)
    sheet_setup(ws, "Table des matières", {"A": 5, "B": 30, "C": 50, "D": 15})

    next_row = write_section_header(ws, 2, "Navigation", col_end=4)
    next_row = write_col_headers(ws, next_row, ["#", "Feuille", "Description", "Mise à jour"])
    start_row = next_row

    for i, meta in enumerate(sheet_meta, start=1):
        ws.row_dimensions[next_row].height = 20
        ws.cell(next_row, 1, value=i).style = "Txt"
        ws.cell(next_row, 1).alignment = Alignment(horizontal="center", vertical="center")

        # Hyperlien vers la feuille
        link_cell = ws.cell(next_row, 2)
        link_cell.value = meta["title"]
        link_cell.style = "TocLink"
        link_cell.hyperlink = f"#{meta['sheet'].title}!A1"

        ws.cell(next_row, 3, value=meta["description"]).style = "Txt"
        ws.cell(next_row, 4, value=datetime.date.today().strftime("%d/%m/%Y")).style = "Txt"
        next_row += 1

    add_table(ws, f"A{start_row - 1}:D{next_row - 1}", "TOC")


# ── Feuilles de contenu (exemples) ───────────────────────────────────────────

def build_sheet_europe(wb: Workbook) -> Worksheet:
    """Exemple : données par pays européens."""
    ws = wb.create_sheet("Europe")
    sheet_setup(ws, "Répartition Europe — AUM par pays", {
        "A": 22, "B": 16, "C": 16, "D": 16, "E": 16
    })

    next_row = write_section_header(ws, 2, "AUM par pays (M€)", col_end=5)
    next_row = write_col_headers(ws, next_row, ["Pays", "Q1", "Q2", "Q3", "Q4"], col_start=1)
    data_start = next_row

    country_data = [
        ["France",      1_840, 1_920, 1_870, 2_050],
        ["Allemagne",   1_120, 1_180, 1_145, 1_230],
        ["Italie",        680,   720,   705,   780],
        ["Espagne",       540,   565,   548,   610],
        ["Benelux",       320,   340,   328,   365],
        ["Autres",        210,   225,   218,   240],
    ]
    next_row = write_data_block(ws, country_data,
                                 ["Txt", "Mon", "Mon", "Mon", "Mon"], next_row)

    write_total_row(ws, next_row, "Total Europe",
                    (data_start, next_row - 1), col_start=1, col_end=5)

    # Color scale sur Q4
    ws.conditional_formatting.add(
        f"E{data_start}:E{next_row - 1}",
        ColorScaleRule(
            start_type="min", start_color="FFFFFF",
            end_type="max",   end_color=PRIMARY,
        ),
    )

    # Chart
    bar = BarChart()
    bar.type = "col"
    bar.title = "AUM par pays — Q4"
    bar.style = 10
    bar.width = 15
    bar.height = 9
    bar.y_axis.numFmt = "#,##0"

    data = Reference(ws, min_col=5, max_col=5,
                     min_row=data_start - 1, max_row=next_row - 1)
    cats = Reference(ws, min_col=1,
                     min_row=data_start, max_row=next_row - 1)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.series[0].graphicalProperties.solidFill = PRIMARY
    ws.add_chart(bar, "G3")

    return ws


def build_sheet_asia(wb: Workbook) -> Worksheet:
    """Exemple : feuille Asie avec une table."""
    ws = wb.create_sheet("Asie")
    sheet_setup(ws, "Répartition Asie-Pacifique — AUM par pays", {
        "A": 20, "B": 14, "C": 14, "D": 14, "E": 16
    })

    next_row = write_section_header(ws, 2, "AUM par pays (M€)", col_end=5)
    next_row = write_col_headers(ws, next_row, ["Pays", "Q1", "Q2", "Q3", "Q4"])
    data_start = next_row

    asia_data = [
        ["Japon",        620,  645,  638,  710],
        ["Singapour",    380,  410,  395,  445],
        ["Hong Kong",    290,  305,  298,  330],
        ["Australie",    175,  188,  182,  205],
        ["Corée",        140,  152,  148,  168],
        ["Autres",        95,  102,   98,  115],
    ]
    next_row = write_data_block(ws, asia_data,
                                 ["Txt", "Mon", "Mon", "Mon", "Mon"], next_row)
    write_total_row(ws, next_row, "Total Asie-Pacifique",
                    (data_start, next_row - 1), 1, 5)

    add_table(ws,
              f"A{data_start - 1}:E{next_row - 1}",
              "AsieTable",
              "TableStyleMedium2")
    return ws


def build_sheet_summary(wb: Workbook) -> Worksheet:
    """Exemple : feuille synthèse globale."""
    ws = wb.create_sheet("Synthèse globale")
    sheet_setup(ws, "Synthèse mondiale — AUM consolidé", {
        "A": 24, "B": 16, "C": 16, "D": 16
    })

    next_row = write_section_header(ws, 2, "Répartition géographique Q4 (M€)", col_end=4)
    next_row = write_col_headers(ws, next_row, ["Région", "AUM Q4", "Part %", "Var. T/T"])
    data_start = next_row

    summary = [
        ["Europe",       5_275, 0.624, 0.048],
        ["Amériques",    1_920, 0.227, 0.023],
        ["Asie-Pacifique", 1_973, 0.138, 0.031],
        ["Moyen-Orient",   126, 0.011, -0.008],
    ]
    styles = ["Txt", "Mon", "Pct", "Pct"]
    next_row = write_data_block(ws, summary, styles, next_row)
    write_total_row(ws, next_row, "Total Monde",
                    (data_start, next_row - 1), 1, 2)
    ws.cell(next_row, 3, value=1.0).style = "Tot"
    ws.cell(next_row, 3).number_format = "0%"

    # Page setup
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToPage = True

    return ws


# ── Entry point ───────────────────────────────────────────────────────────────

def build(output_path: Path) -> Path:
    wb = Workbook()
    register_styles(wb)

    # Supprimer la feuille vide par défaut
    del wb[wb.sheetnames[0]]

    # Créer les feuilles de contenu
    ws_summary = build_sheet_summary(wb)
    ws_europe  = build_sheet_europe(wb)
    ws_asia    = build_sheet_asia(wb)

    # Table des matières (insérée en position 0)
    sheet_meta = [
        {"title": "Synthèse globale",    "description": "AUM consolidé par région",       "sheet": ws_summary},
        {"title": "Europe",              "description": "Détail par pays européens",       "sheet": ws_europe},
        {"title": "Asie-Pacifique",      "description": "Détail par pays Asie-Pacifique", "sheet": ws_asia},
    ]
    build_toc(wb, sheet_meta)

    # Ouvrir sur la table des matières
    wb.active = wb["Table des matières"]

    wb.save(output_path)
    print(f"✓ Fichier généré : {output_path}")
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=".", help="Répertoire de sortie")
    args = parser.parse_args()
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)
    build(out_dir / "workbook_multi.xlsx")
