"""
Export DataFrame → table + chart natif + chart matplotlib
==========================================================
Template le plus simple : on a un DataFrame, on veut
  1. L'écrire en table formatée
  2. Ajouter un chart openpyxl natif (éditable)
  3. Ajouter un chart matplotlib (PNG embedded) pour un graphe plus riche

Usage :
    python data_export_with_chart.py
    python data_export_with_chart.py --out /tmp/ --title "Export Risques"
"""
from __future__ import annotations

import argparse
import io
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.table import Table, TableStyleInfo

# ── Palette ───────────────────────────────────────────────────────────────────
PRIMARY    = "00833E"
NAVY       = "1B2A4A"
GRAY_DARK  = "4A4A4A"
GRAY_MID   = "9B9B9B"
LIGHT_GREEN= "E8F5EE"
WHITE      = "FFFFFF"
RED_NEG    = "C0392B"


def _side(style="thin", color=GRAY_MID):
    return Side(style=style, color=color)

def _border(**kwargs):
    defaults = {k: Side(style=None) for k in ("left", "right", "top", "bottom")}
    defaults.update(kwargs)
    return Border(**defaults)


# ── Styles ────────────────────────────────────────────────────────────────────

def register_styles(wb: Workbook) -> None:
    h = NamedStyle("H")
    h.font = Font("Calibri", size=10, bold=True, color=WHITE)
    h.fill = PatternFill("solid", fgColor=PRIMARY)
    h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    h.border = _border(bottom=_side("medium", PRIMARY))
    wb.add_named_style(h)

    dn = NamedStyle("N")
    dn.font = Font("Calibri", size=10, color=GRAY_DARK)
    dn.alignment = Alignment(horizontal="right", vertical="center")
    dn.border = _border(bottom=_side())
    dn.number_format = "#,##0.00"
    wb.add_named_style(dn)

    dt = NamedStyle("T")
    dt.font = Font("Calibri", size=10, color=GRAY_DARK)
    dt.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    dt.border = _border(bottom=_side())
    wb.add_named_style(dt)

    dp = NamedStyle("P")
    dp.font = Font("Calibri", size=10, color=GRAY_DARK)
    dp.alignment = Alignment(horizontal="right", vertical="center")
    dp.border = _border(bottom=_side())
    dp.number_format = "0.0%"
    wb.add_named_style(dp)


# ── Données d'exemple (remplacer par votre DataFrame) ─────────────────────────

def sample_dataframe():
    """Données fictives — remplacer par df réel."""
    import pandas as pd

    data = {
        "Fonds":          ["Alpha Fund", "Beta Fund", "Gamma Fund", "Delta Fund", "Epsilon Fund",
                           "Zeta Fund", "Eta Fund", "Theta Fund"],
        "Stratégie":      ["Long/Short", "Market Neutral", "Global Macro", "Long/Short",
                           "Market Neutral", "Global Macro", "Long/Short", "Market Neutral"],
        "AUM (M€)":       [245.3, 182.7, 310.0, 98.4, 421.0, 156.2, 287.5, 203.1],
        "Performance YTD":[ 0.087, 0.042, 0.125, -0.031, 0.098, 0.073, -0.018, 0.056],
        "Volatilité":     [ 0.124, 0.068, 0.187, 0.142, 0.091, 0.163, 0.198, 0.075],
        "Sharpe":         [ 0.71, 0.62, 0.67, -0.22, 1.08, 0.45, -0.09, 0.75],
        "Drawdown max":   [-0.043, -0.019, -0.062, -0.097, -0.034, -0.058, -0.121, -0.023],
    }
    return pd.DataFrame(data)


# ── Écriture de la table ──────────────────────────────────────────────────────

def write_dataframe(ws, df, start_row: int = 1, start_col: int = 1) -> tuple[int, int]:
    """
    Écrit un DataFrame dans la feuille avec styles adaptés au type de colonne.
    Retourne (last_row, last_col).
    """
    n_rows, n_cols = df.shape
    last_row  = start_row + n_rows
    last_col  = start_col + n_cols - 1

    # Header
    ws.row_dimensions[start_row].height = 28
    for j, col_name in enumerate(df.columns, start=start_col):
        cell = ws.cell(start_row, j, value=col_name)
        cell.style = "H"

    # Données
    for i, (_, row) in enumerate(df.iterrows(), start=start_row + 1):
        ws.row_dimensions[i].height = 18
        for j, (col_name, value) in enumerate(zip(df.columns, row), start=start_col):
            cell = ws.cell(i, j, value=value)
            # Style selon type de colonne
            if col_name in ("Performance YTD", "Volatilité", "Drawdown max"):
                cell.style = "P"
            elif isinstance(value, float):
                cell.style = "N"
            else:
                cell.style = "T"

    # Largeurs colonnes
    for j, col_name in enumerate(df.columns, start=start_col):
        col_l = get_column_letter(j)
        max_w = max(len(str(col_name)), 10)
        ws.column_dimensions[col_l].width = max_w + 3

    return last_row, last_col


def add_table(ws, start_row, start_col, last_row, last_col, name="DataTable") -> None:
    """Enveloppe les données dans une Table Excel formatée."""
    ref = (
        f"{get_column_letter(start_col)}{start_row}:"
        f"{get_column_letter(last_col)}{last_row}"
    )
    tab = Table(displayName=name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9",
        showRowStripes=True,
        showFirstColumn=False,
    )
    ws.add_table(tab)


# ── Chart natif openpyxl ──────────────────────────────────────────────────────

def add_native_bar_chart(ws, df, data_start_row, chart_anchor: str) -> None:
    """Bar chart natif : AUM par fonds."""
    chart = BarChart()
    chart.type     = "col"
    chart.title    = "AUM par fonds (M€)"
    chart.style    = 10
    chart.width    = 16
    chart.height   = 10
    chart.y_axis.numFmt  = "#,##0"
    chart.y_axis.title   = "M€"
    chart.x_axis.numFmt  = "General"

    # Colonne AUM = col 3 (index 2, 1-based = 3)
    n_rows = len(df)
    data = Reference(ws, min_col=3, max_col=3,
                     min_row=data_start_row, max_row=data_start_row + n_rows)
    cats = Reference(ws, min_col=1,
                     min_row=data_start_row + 1, max_row=data_start_row + n_rows)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = PRIMARY

    ws.add_chart(chart, chart_anchor)


# ── Chart matplotlib embedded ─────────────────────────────────────────────────

def make_scatter_matplotlib(df) -> plt.Figure:
    """Nuage Volatilité vs Performance — impossible à faire proprement en natif."""
    fig, ax = plt.subplots(figsize=(8, 6), dpi=130)

    colors = {"Long/Short": "#00833E", "Market Neutral": "#1B2A4A", "Global Macro": "#E67E22"}

    for strategie, group in df.groupby("Stratégie"):
        ax.scatter(
            group["Volatilité"] * 100,
            group["Performance YTD"] * 100,
            label=strategie,
            color=colors.get(strategie, "#9B9B9B"),
            s=group["AUM (M€)"] / 5,   # taille proportionnelle à l'AUM
            alpha=0.85,
            edgecolors="white",
            linewidths=0.8,
        )
        # Annotations fonds
        for _, row in group.iterrows():
            ax.annotate(
                row["Fonds"].split(" ")[0],
                (row["Volatilité"] * 100, row["Performance YTD"] * 100),
                textcoords="offset points",
                xytext=(6, 4),
                fontsize=7,
                color="#4A4A4A",
            )

    # Ligne zéro
    ax.axhline(0, color="#9B9B9B", linewidth=0.8, linestyle="--")

    ax.set_xlabel("Volatilité annualisée (%)", fontsize=10)
    ax.set_ylabel("Performance YTD (%)", fontsize=10)
    ax.set_title("Risque / Rendement — Carte des fonds", fontsize=12, fontweight="bold", color="#1B2A4A")
    ax.legend(title="Stratégie", fontsize=9, framealpha=0.9)

    ax.xaxis.set_major_formatter(mticker.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mticker.PercentFormatter(decimals=1))
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(color="#E5E5E5", linewidth=0.6)

    fig.tight_layout()
    return fig


def embed_matplotlib_chart(ws, fig: plt.Figure, anchor: str,
                            width_px: int = 520, height_px: int = 380) -> None:
    """Convertit la figure en PNG et l'insère dans la feuille."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=130, bbox_inches="tight",
                facecolor="white", edgecolor="none")
    plt.close(fig)
    buf.seek(0)

    img = XLImage(buf)
    img.width  = width_px
    img.height = height_px
    img.anchor = anchor
    ws.add_image(img)


# ── Entry point ───────────────────────────────────────────────────────────────

def build(output_path: Path, title: str = "Export données") -> Path:
    df = sample_dataframe()

    wb = Workbook()
    register_styles(wb)

    ws = wb.active
    ws.title = "Données & Charts"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    # Titre
    from openpyxl.utils import get_column_letter
    n_cols = len(df.columns)
    ws.merge_cells(f"A1:{get_column_letter(n_cols)}1")
    ws["A1"].value = title
    ws["A1"].font = Font("Calibri", size=14, bold=True, color=NAVY)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 32

    # Table de données à partir de la ligne 2
    last_row, last_col = write_dataframe(ws, df, start_row=2, start_col=1)
    add_table(ws, 2, 1, last_row, last_col, name="FondsTable")

    # Chart natif : col I, ligne 2
    chart_col = last_col + 2
    chart_anchor = f"{get_column_letter(chart_col)}2"
    add_native_bar_chart(ws, df, data_start_row=2, chart_anchor=chart_anchor)

    # Chart matplotlib : col I, ligne 22 (sous le chart natif)
    fig = make_scatter_matplotlib(df)
    scatter_anchor = f"{get_column_letter(chart_col)}{last_row + 2}"
    embed_matplotlib_chart(ws, fig, anchor=scatter_anchor, width_px=520, height_px=380)

    wb.save(output_path)
    print(f"✓ Fichier généré : {output_path}")
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out",   default=".", help="Répertoire de sortie")
    parser.add_argument("--title", default="Export données fonds", help="Titre du rapport")
    args = parser.parse_args()
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)
    build(out_dir / "data_export.xlsx", title=args.title)
