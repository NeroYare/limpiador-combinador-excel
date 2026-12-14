"""CLI del limpiador-combinador: `limpiar` / `python -m excel_cleaner`.

Ejemplos:
    limpiar datos_sucios/ -o combinado_limpio.xlsx
    limpiar a.xlsx b.csv --config reglas.yaml --recursive
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__
from .engine import clean_and_combine
from .excel_exporter import export_cleaned
from .models import CleanConfig

DEFAULT_CONFIG = Path(__file__).resolve().parents[2] / "config.example.yaml"


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="limpiar",
        description="Limpia y combina archivos Excel/CSV en un solo libro.",
    )
    p.add_argument("inputs", nargs="+", help="Archivos Excel/CSV y/o carpetas")
    p.add_argument("-o", "--output", default="combinado_limpio.xlsx",
                   help="Excel de salida (defecto: combinado_limpio.xlsx)")
    p.add_argument("--config", default=str(DEFAULT_CONFIG),
                   help="YAML de reglas (defecto: config.example.yaml del proyecto)")
    p.add_argument("--recursive", action="store_true",
                   help="Buscar archivos también en subcarpetas")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    config_path = Path(args.config)
    if config_path.exists():
        config = CleanConfig.from_yaml(config_path)
    else:
        print(f"Aviso: no existe {config_path}; se usan reglas por defecto.", file=sys.stderr)
        config = CleanConfig()

    try:
        columns, rows, report = clean_and_combine(
            args.inputs, config, recursive=args.recursive
        )
    except FileNotFoundError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2

    if not columns:
        print("No se encontró ningún archivo Excel/CSV válido.", file=sys.stderr)
        for err in report.errors:
            print(f"  {err}", file=sys.stderr)
        return 1

    out = export_cleaned(columns, rows, report, args.output)

    print(f"Archivos: {report.files_processed} · Filas: {report.rows_in} -> {report.rows_out} limpias")
    print(f"Duplicados eliminados: {report.duplicates_removed} · Vacías: {report.empty_rows_removed} · Celdas corregidas: {report.cells_cleaned}")
    for issue in report.warnings + report.errors:
        print(f"  aviso: {issue}")
    print(f"Excel guardado en: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
