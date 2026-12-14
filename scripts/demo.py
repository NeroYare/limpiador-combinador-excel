"""Demo de 30 segundos: genera datos sucios y los deja limpios y combinados.

Uso:
    py -m scripts.demo
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT))

from scripts.generate_dirty import main as generate  # noqa: E402

from excel_cleaner import CleanConfig, clean_and_combine  # noqa: E402
from excel_cleaner.excel_exporter import export_cleaned  # noqa: E402


def main() -> None:
    print("== 1. Generando archivos sucios de ejemplo ==")
    generate()

    dirty = ROOT / "samples" / "excel_sucios"
    out = ROOT / "output" / "ventas_consolidadas.xlsx"
    config = CleanConfig.from_yaml(ROOT / "config.example.yaml")

    print("\n== 2. Limpiando y combinando ==")
    columns, rows, report = clean_and_combine([dirty], config)
    print(f"  Columnas: {columns}")
    print(f"  Filas: {report.rows_in} sucias -> {report.rows_out} limpias")
    print(f"  Duplicados eliminados: {report.duplicates_removed} · Vacías: {report.empty_rows_removed}")
    print(f"  Celdas corregidas: {report.cells_cleaned}")

    print("\n== 3. Exportando a Excel ==")
    export_cleaned(columns, rows, report, out)
    print(f"  Listo -> {out}")
    print("  Hojas: Resumen Gerencial | Datos Limpios | Informe")


if __name__ == "__main__":
    main()
