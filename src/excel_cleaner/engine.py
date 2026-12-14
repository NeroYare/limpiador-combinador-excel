"""Motor de limpieza + combinación.

Pipeline (en este orden):
    1. Leer cada archivo (Excel/CSV) con openpyxl/csv y localizar la fila
       de encabezados (puede no ser la fila 1: títulos/filas vacías antes).
    2. Normalizar encabezados con los alias de la config.
    3. Limpiar celdas por tipo (texto / número / fecha).
    4. Descartar filas totalmente vacías.
    5. Deduplicar por las claves configuradas (conserva la primera).
    6. Combinar todo en una sola tabla ordenada por fecha si existe.

El resultado incluye un CleanReport auditable para la hoja 'Informe'.
"""

from __future__ import annotations

import csv
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

from .cleaning import canonical_header, clean_date, clean_number, clean_text, is_empty
from .models import CleanConfig, CleanReport

SUPPORTED_SUFFIXES = {".xlsx", ".xlsm", ".csv"}


def _find_header_row(rows: list[list[object]], alias_map: dict[str, str]) -> int:
    """Índice de la fila de encabezados.

    Es la primera fila con >= 3 celdas no vacías de las cuales al menos
    2 coinciden (tras normalizar) con encabezados canónicos conocidos.
    Así se saltan títulos y filas vacías iniciales de cada sucursal.
    """
    for i, row in enumerate(rows):
        cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
        if len(cells) < 3:
            continue
        known = sum(1 for c in cells if c.lower() in alias_map)
        if known >= 2:
            return i
    return 0


def _read_rows(path: Path, alias_map: dict[str, str]) -> tuple[list[str], list[list[object]]]:
    """Devuelve (encabezados crudos, filas de datos) de un Excel o CSV."""
    if path.suffix.lower() == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as fh:
            rows = [r for r in csv.reader(fh)]
    else:
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    if not rows:
        return [], []
    idx = _find_header_row(rows, alias_map)
    headers = ["" if h is None else str(h) for h in rows[idx]]
    return headers, rows[idx + 1:]


def _branch_from_filename(path: Path) -> str:
    """'ventas_lima.xlsx' -> 'Lima'; 'caja_mayo.csv' -> 'Caja_mayo'."""
    stem = path.stem
    for prefix in ("ventas_", "reporte_", "caja_"):
        if stem.lower().startswith(prefix):
            stem = stem[len(prefix):]
            break
    return stem.replace("_", " ").title() if stem else path.stem

def collect_files(inputs: list[str | Path], *, recursive: bool = False) -> list[Path]:
    """Resuelve archivos/carpetas a una lista ordenada de Excel/CSV."""
    found: list[Path] = []
    for raw in inputs:
        p = Path(raw)
        if p.is_dir():
            pattern = "**/*" if recursive else "*"
            for f in sorted(p.glob(pattern)):
                if f.is_file() and f.suffix.lower() in SUPPORTED_SUFFIXES:
                    found.append(f)
        elif p.is_file() and p.suffix.lower() in SUPPORTED_SUFFIXES:
            found.append(p)
        elif p.is_file():
            continue
        else:
            raise FileNotFoundError(f"No existe: {p}")
    seen: set[Path] = set()
    unique: list[Path] = []
    for f in found:
        key = f.resolve() if f.exists() else f
        if key not in seen:
            seen.add(key)
            unique.append(f)
    return unique


def clean_and_combine(
    inputs: list[str | Path],
    config: CleanConfig,
    *,
    recursive: bool = False,
) -> tuple[list[str], list[dict[str, object]], CleanReport]:
    """Limpia y combina varios archivos. Devuelve (columnas, filas, informe)."""
    report = CleanReport()
    files = collect_files(inputs, recursive=recursive)
    report.files_processed = len(files)
    if not files:
        report.warnings.append("No se encontró ningún archivo Excel/CSV.")
        return [], [], report

    alias_map = config.alias_map()
    sentinels = {s.strip().lower() for s in config.empty_sentinels}
    columns: list[str] = []
    rows: list[dict[str, object]] = []

    for path in files:
        try:
            raw_headers, raw_rows = _read_rows(path, alias_map)
        except Exception as exc:  # un archivo corrupto no tumba el lote
            report.errors.append(f"{path.name}: no se pudo leer ({exc})")
            continue

        headers = [canonical_header(h, alias_map) for h in raw_headers]
        # Columnas canónicas nuevas (en orden de aparición).
        for h in headers:
            if h and h not in columns:
                columns.append(h)

        for raw in raw_rows:
            report.rows_in += 1
            # Fila totalmente vacía -> fuera.
            if all(is_empty(v, sentinels) for v in raw):
                report.empty_rows_removed += 1
                continue
            row: dict[str, object] = {}
            for idx, header in enumerate(headers):
                if not header:
                    continue
                value = raw[idx] if idx < len(raw) else None
                cleaned, changed = _clean_cell(header, value, config, sentinels)
                if changed:
                    report.cells_cleaned += 1
                    report.fixes_by_column[header] = report.fixes_by_column.get(header, 0) + 1
                row[header] = cleaned
            # Procedencia: sucursal inferida del nombre de archivo
            # (ventas_lima.xlsx -> Lima). Solo si no viene en los datos.
            if "Sucursal" not in row:
                row["Sucursal"] = _branch_from_filename(path)
                if "Sucursal" not in columns:
                    columns.append("Sucursal")
            rows.append(row)

    # Columnas obligatorias ausentes.
    for req in config.required_columns:
        if req not in columns:
            report.warnings.append(f"Falta la columna obligatoria: {req}")

    # Deduplicar por claves (tras normalizar; conserva la primera aparición).
    if config.dedupe_keys:
        seen_keys: set[tuple[object, ...]] = set()
        deduped: list[dict[str, object]] = []
        for row in rows:
            key = tuple(row.get(k) for k in config.dedupe_keys)
            if key in seen_keys:
                report.duplicates_removed += 1
                continue
            seen_keys.add(key)
            deduped.append(row)
        rows = deduped

    # Ordenar por la primera columna de fecha configurada, si existe.
    date_col = config.date_columns[0] if config.date_columns else None
    if date_col and date_col in columns:
        rows.sort(key=lambda r: (r.get(date_col) is None, r.get(date_col), str(r.get("Sucursal") or "")))

    # Sucursal como segunda columna (tras Fecha) si existe.
    if "Sucursal" in columns:
        columns.remove("Sucursal")
        pos = columns.index("Fecha") + 1 if "Fecha" in columns else 0
        columns.insert(pos, "Sucursal")

    report.rows_out = len(rows)
    return columns, rows, report


def _clean_cell(
    header: str, value: object, config: CleanConfig, sentinels: set[str]
) -> tuple[object, bool]:
    """Limpia una celda según el tipo configurado para su columna."""
    if header in config.date_columns:
        cleaned, changed = clean_date(value)
        return cleaned, changed
    if header in config.number_columns:
        cleaned, changed = clean_number(value, decimal_comma=config.decimal_comma)
        return cleaned, changed
    if header in config.text_columns or _looks_textual(value):
        cleaned, changed = clean_text(value, sentinels)
        return cleaned, changed
    # Columnas sin tipo declarado: solo trim si es texto.
    if isinstance(value, str):
        cleaned, changed = clean_text(value, sentinels)
        return cleaned, changed
    if is_empty(value, sentinels):
        return None, False
    return value, False


def _looks_textual(value: object) -> bool:
    return isinstance(value, str)
