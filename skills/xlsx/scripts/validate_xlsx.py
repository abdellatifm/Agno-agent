"""
validate_xlsx.py — Vérifie qu'un fichier .xlsx est valide
==========================================================
Proxy de validité : si openpyxl peut l'ouvrir et itérer toutes les feuilles,
Excel le pourra aussi dans la très grande majorité des cas.

Contrôles effectués :
  1. Le fichier existe et a une extension .xlsx
  2. openpyxl peut l'ouvrir (pas de corruption ZIP)
  3. Chaque feuille est itérable sans erreur
  4. Toutes les formules ont la syntaxe =... correcte (heuristique)
  5. Les tables ont des noms uniques
  6. Les charts ont des références valides (pas de ref None)
  7. Rapport de synthèse : nb feuilles, nb cellules écrites, nb charts, nb tables

Usage :
    python validate_xlsx.py rapport_financier.xlsx
    python validate_xlsx.py *.xlsx --strict
    python validate_xlsx.py fichier.xlsx --quiet   # exit code seulement
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import NamedTuple


class ValidationResult(NamedTuple):
    path: Path
    ok: bool
    errors: list[str]
    warnings: list[str]
    stats: dict


def validate(path: Path, strict: bool = False) -> ValidationResult:
    errors: list[str] = []
    warnings: list[str] = []
    stats: dict = {}

    # ── 1. Existence & extension ──────────────────────────────────────────────
    if not path.exists():
        return ValidationResult(path, False, [f"Fichier introuvable : {path}"], [], {})

    if path.suffix.lower() != ".xlsx":
        errors.append(f"Extension inattendue : '{path.suffix}' (attendu .xlsx)")

    # ── 2. Ouverture openpyxl ─────────────────────────────────────────────────
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=False)
    except Exception as exc:
        return ValidationResult(
            path, False,
            [f"Impossible d'ouvrir le fichier : {exc}"],
            [], {}
        )

    stats["sheets"] = wb.sheetnames
    stats["n_sheets"] = len(wb.sheetnames)

    # ── 3. Itération de chaque feuille ────────────────────────────────────────
    total_cells = 0
    total_formulas = 0
    total_charts = 0
    total_tables = 0
    table_names: list[str] = []

    for sheet_name in wb.sheetnames:
        try:
            ws = wb[sheet_name]
        except Exception as exc:
            errors.append(f"[{sheet_name}] Impossible d'accéder à la feuille : {exc}")
            continue

        sheet_cells = 0
        sheet_formulas = 0

        # Cellules
        try:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        sheet_cells += 1
                        total_cells += 1
                        # Vérification heuristique formule
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            sheet_formulas += 1
                            total_formulas += 1
                            if len(cell.value) < 2:
                                warnings.append(
                                    f"[{sheet_name}!{cell.coordinate}] "
                                    f"Formule suspecte : '{cell.value}'"
                                )
        except Exception as exc:
            errors.append(f"[{sheet_name}] Erreur lors de l'itération des cellules : {exc}")

        # Charts
        try:
            n_charts = len(ws._charts)
            total_charts += n_charts
            for i, chart in enumerate(ws._charts):
                # Vérifier que les séries ont des références
                series_list = getattr(chart, "series", [])
                for j, series in enumerate(series_list):
                    val = getattr(series, "val", None)
                    if val is None:
                        warnings.append(
                            f"[{sheet_name}] Chart {i+1}, série {j+1} : "
                            f"pas de référence de données (val=None)"
                        )
        except Exception as exc:
            warnings.append(f"[{sheet_name}] Impossible d'inspecter les charts : {exc}")

        # Tables
        try:
            sheet_tables = list(ws.tables.values()) if hasattr(ws.tables, "values") else []
            total_tables += len(sheet_tables)
            for tbl in sheet_tables:
                tname = getattr(tbl, "displayName", str(tbl))
                if tname in table_names:
                    errors.append(
                        f"[{sheet_name}] Nom de table dupliqué : '{tname}' — "
                        f"Excel refusera d'ouvrir le fichier"
                    )
                table_names.append(tname)
        except Exception as exc:
            warnings.append(f"[{sheet_name}] Impossible d'inspecter les tables : {exc}")

        stats[f"sheet:{sheet_name}"] = {
            "cells": sheet_cells,
            "formulas": sheet_formulas,
        }

    stats["total_cells"]    = total_cells
    stats["total_formulas"] = total_formulas
    stats["total_charts"]   = total_charts
    stats["total_tables"]   = total_tables

    # ── 4. Strict mode : warnings → errors ───────────────────────────────────
    if strict:
        errors.extend(warnings)
        warnings = []

    ok = len(errors) == 0
    return ValidationResult(path, ok, errors, warnings, stats)


# ── Affichage ─────────────────────────────────────────────────────────────────

_GREEN = "\033[92m"
_RED   = "\033[91m"
_YEL   = "\033[93m"
_BOLD  = "\033[1m"
_RST   = "\033[0m"


def _c(text, code):
    """Colorisation ANSI (désactivée si stdout n'est pas un TTY)."""
    if sys.stdout.isatty():
        return f"{code}{text}{_RST}"
    return text


def print_result(result: ValidationResult, quiet: bool = False) -> None:
    status = _c("✓ VALIDE", _GREEN + _BOLD) if result.ok else _c("✗ INVALIDE", _RED + _BOLD)
    print(f"\n{status}  {result.path}")

    if quiet and result.ok:
        return

    # Statistiques
    s = result.stats
    print(
        f"  Feuilles   : {s.get('n_sheets', 0)}"
        f"  ({', '.join(s.get('sheets', []))})"
    )
    print(f"  Cellules   : {s.get('total_cells', 0):,}  "
          f"dont formules : {s.get('total_formulas', 0):,}")
    print(f"  Charts     : {s.get('total_charts', 0)}   "
          f"Tables : {s.get('total_tables', 0)}")

    if result.errors:
        print()
        for err in result.errors:
            print(f"  {_c('ERREUR', _RED)}  {err}")

    if result.warnings:
        print()
        for w in result.warnings:
            print(f"  {_c('AVERT.', _YEL)}  {w}")

    # Détail par feuille
    print()
    for sheet_name in s.get("sheets", []):
        sheet_stats = s.get(f"sheet:{sheet_name}", {})
        cells    = sheet_stats.get("cells", 0)
        formulas = sheet_stats.get("formulas", 0)
        print(f"    {sheet_name:<30} {cells:>6} cellules  {formulas:>4} formules")


# ── Entry point ───────────────────────────────────────────────────────────────

def main() -> int:
    parser = argparse.ArgumentParser(
        description="Valide un ou plusieurs fichiers .xlsx avec openpyxl"
    )
    parser.add_argument("files", nargs="+", help="Fichier(s) .xlsx à valider")
    parser.add_argument("--strict", action="store_true",
                        help="Traiter les avertissements comme des erreurs")
    parser.add_argument("--quiet", action="store_true",
                        help="Afficher seulement le statut (exit code 0/1)")
    args = parser.parse_args()

    all_ok = True
    for pattern in args.files:
        paths = list(Path(".").glob(pattern)) if "*" in pattern else [Path(pattern)]
        if not paths:
            print(f"{_c('AVERT.', _YEL)}  Aucun fichier trouvé pour : {pattern}")
            continue
        for path in sorted(paths):
            result = validate(path, strict=args.strict)
            print_result(result, quiet=args.quiet)
            if not result.ok:
                all_ok = False

    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
