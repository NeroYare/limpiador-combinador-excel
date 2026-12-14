"""Exportador del Excel combinado con openpyxl.

Libro resultante:
    Datos     -> tabla limpia y combinada (vista principal)
    Informe   -> auditoría: archivos, filas, duplicados, correcciones
    (opcional) Errores se integran en Informe.

Diseño coherente con el proyecto de facturas: paleta azul pizarra,
bandas alternas, filtros, anchos con margen y formatos reales.
"""

from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import CleanReport

NAVY = "1F3864"
NAVY_LIGHT = "2E5596"
ACCENT = "ED7D31"
GREY_MID = "808080"
BLUE_PALE = "D9E2F3"
WHITE = "FFFFFF"

HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name="Calibri", bold=True, color=WHITE, size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=16)
SUBTITLE_FONT = Font(name="Calibri", color=GREY_MID, size=10)
SECTION_FONT = Font(name="Calibri", bold=True, color=NAVY, size=12)
BAND_FILL = PatternFill("solid", fgColor="F7F9FC")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
MONEY_FMT = '#,##0.00'
DATE_FMT = "dd/mm/yyyy"
INT_FMT = '#,##0'

# Mínimos por encabezado para que ningún título se corte.
MIN_HEADER_WIDTHS = {
    "Fecha": 13, "Cliente": 14, "Proveedor": 14, "Descripción": 16,
    "Cantidad": 12, "Precio": 13, "Importe": 13, "Moneda": 11,
    "Nº Factura": 14, "Total": 13, "Subtotal": 13, "Impuesto": 13,
}


def export_cleaned(
    columns: list[str],
    rows: list[dict[str, object]],
    report: CleanReport,
    output_path: str | Path,
) -> Path:
    """Escribe el libro combinado y devuelve la ruta creada."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    _write_data_sheet(wb.active, columns, rows)
    _write_report_sheet(wb.create_sheet("Informe"), report, columns, rows)
    wb.active = wb["Datos"]
    wb.properties.creator = "Limpiador-Combinador de Excel"
    wb.properties.title = "Datos limpios y combinados"
    wb.save(out)
    return out


def _write_data_sheet(ws, columns: list[str], rows: list[dict[str, object]]) -> None:
    ws.title = "Datos"
    if not columns:
        ws["A1"] = "Sin datos: no se encontró ningún archivo válido."
        ws["A1"].font = SUBTITLE_FONT
        return
    ws.append(columns)
    _style_header(ws, len(columns))
    for row in rows:
        ws.append([row.get(c) for c in columns])

    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 20
        for c in range(1, len(columns) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if r % 2 == 0:
                cell.fill = BAND_FILL
            if isinstance(cell.value, date):
                cell.number_format = DATE_FMT
            elif isinstance(cell.value, Decimal):
                cell.number_format = MONEY_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")

    _auto_width(ws, max_width=44)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"
    ws.sheet_view.showGridLines = False


def _write_report_sheet(ws, report: CleanReport, columns: list[str], rows: list[dict]) -> None:
    ws.title = "Informe"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 55

    ws.merge_cells("A1:B1")
    ws["A1"] = "🧹  Informe de limpieza"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A2:B2")
    ws["A2"] = "Auditoría automática: qué se leyó, qué se corrigió y qué se descartó."
    ws["A2"].font = SUBTITLE_FONT
    ws.merge_cells("A3:B3")
    ws["A3"].fill = PatternFill("solid", fgColor=ACCENT)
    ws.row_dimensions[3].height = 6

    summary = [
        ("Archivos procesados", report.files_processed),
        ("Filas de entrada", report.rows_in),
        ("Filas de salida (limpias)", report.rows_out),
        ("Duplicados eliminados", report.duplicates_removed),
        ("Filas vacías eliminadas", report.empty_rows_removed),
        ("Celdas corregidas", report.cells_cleaned),
        ("Columnas combinadas", len(columns)),
    ]
    row = 5
    for label, value in summary:
        ws.cell(row=row, column=1, value=label).font = Font(
            name="Calibri", bold=True, color=NAVY
        )
        c = ws.cell(row=row, column=2, value=value)
        c.number_format = INT_FMT
        c.font = Font(name="Calibri", bold=True, color=NAVY)
        for col in (1, 2):
            cell = ws.cell(row=row, column=col)
            cell.border = THIN_BORDER
            if row % 2 == 1:
                cell.fill = BAND_FILL
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="Correcciones por columna").font = SECTION_FONT
    row += 1
    for col_idx, title in enumerate(["Columna", "Celdas corregidas"], start=1):
        cell = ws.cell(row=row, column=col_idx, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
    row += 1
    if report.fixes_by_column:
        for col_name, count in sorted(report.fixes_by_column.items(), key=lambda kv: -kv[1]):
            ws.cell(row=row, column=1, value=col_name)
            c = ws.cell(row=row, column=2, value=count)
            c.number_format = INT_FMT
            for col in (1, 2):
                cell = ws.cell(row=row, column=col)
                cell.border = THIN_BORDER
                if row % 2 == 0:
                    cell.fill = BAND_FILL
            row += 1
    else:
        ws.cell(row=row, column=1, value="(sin correcciones)")
        ws.cell(row=row, column=1).font = SUBTITLE_FONT
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="Avisos y errores").font = SECTION_FONT
    row += 1
    issues = report.warnings + report.errors
    if issues:
        for issue in issues:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            ws.cell(row=row, column=1, value=f"• {issue}")
            row += 1
    else:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        ws.cell(row=row, column=1, value="• Sin incidencias.").font = SUBTITLE_FONT

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_title_rows = "1:3"


def _style_header(ws, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 32


def _auto_width(ws, max_width: int = 44, margin: int = 4) -> None:
    """Ancho automático con margen extra y mínimos por encabezado."""
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        header = ws.cell(row=1, column=col).value
        width = MIN_HEADER_WIDTHS.get(str(header), 11) if header else 11
        for cell in ws[f"{letter}1:{letter}{ws.max_row}"]:
            for c in cell:
                if c.value is not None:
                    width = max(width, min(len(str(c.value)) + margin, max_width))
        ws.column_dimensions[letter].width = width
