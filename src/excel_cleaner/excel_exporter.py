"""Exportador del Excel consolidado con openpyxl.

Libro resultante (orden pensado para gerencia):
    Resumen Gerencial -> dashboard: KPIs, totales por sucursal y gráfico
    Datos Limpios     -> tabla consolidada y limpia (vista principal)
    Informe           -> auditoría: archivos, filas, duplicados, correcciones

Diseño coherente con el proyecto de facturas: paleta azul pizarra,
bandas alternas, filtros, anchos holgados (margen extra + mínimos por
encabezado) y formatos reales de Excel. Todo con openpyxl.
"""

from __future__ import annotations

from collections import Counter
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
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
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=18)
SUBTITLE_FONT = Font(name="Calibri", color=GREY_MID, size=10)
KPI_LABEL_FONT = Font(name="Calibri", bold=True, color=GREY_MID, size=10)
KPI_VALUE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=16)
KPI_SUB_FONT = Font(name="Calibri", color=GREY_MID, size=9)
SECTION_FONT = Font(name="Calibri", bold=True, color=NAVY, size=13)
BAND_FILL = PatternFill("solid", fgColor="F7F9FC")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
MONEY_FMT = '#,##0.00'
MONEY_PEN_FMT = '#,##0.00" S/"'
DATE_FMT = "dd/mm/yyyy"
INT_FMT = '#,##0'

# Mínimos holgados por encabezado: ningún texto debe cortarse.
MIN_HEADER_WIDTHS = {
    "Fecha": 14, "Sucursal": 14, "Cliente": 26, "Proveedor": 22,
    "Producto": 30, "Descripcion": 30, "Descripción": 30,
    "Cantidad": 13, "Precio": 15, "Importe": 15, "Moneda": 11,
    "Vendedor": 16, "Nº Factura": 15, "Total": 15, "Subtotal": 15,
    "Impuesto": 15, "Archivo": 20,
}


def export_cleaned(
    columns: list[str],
    rows: list[dict[str, object]],
    report: CleanReport,
    output_path: str | Path,
) -> Path:
    """Escribe el libro consolidado y devuelve la ruta creada."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    _write_summary_sheet(wb.active, columns, rows, report)
    _write_data_sheet(wb.create_sheet("Datos Limpios"), columns, rows)
    _write_report_sheet(wb.create_sheet("Informe"), report, columns, rows)
    wb.active = wb["Resumen Gerencial"]
    wb.properties.creator = "Limpiador-Combinador de Excel"
    wb.properties.title = "Ventas consolidadas (sucursales Perú)"
    wb.save(out)
    return out


# ---------------------------------------------------------------------------
# Resumen Gerencial / Dashboard (primera hoja al abrir)
# ---------------------------------------------------------------------------


def _write_summary_sheet(ws, columns: list[str], rows: list[dict], report: CleanReport) -> None:
    ws.title = "Resumen Gerencial"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False

    total_amount = sum(
        (Decimal(str(r.get("Importe"))) for r in rows
         if isinstance(r.get("Importe"), (int, float, Decimal))),
        Decimal("0"),
    )
    by_branch: Counter[str] = Counter()
    count_by_branch: Counter[str] = Counter()
    for r in rows:
        branch = str(r.get("Sucursal") or "Sin sucursal")
        amount = r.get("Importe")
        if isinstance(amount, (int, float, Decimal)):
            by_branch[branch] += Decimal(str(amount))
        count_by_branch[branch] += 1

    widths = {"A": 4, "B": 22, "C": 22, "D": 22, "E": 22, "F": 4, "G": 30, "H": 20}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = "🧹  Limpiador-Combinador de Excel"
    c.font = TITLE_FONT
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:H2")
    c = ws["A2"]
    c.value = (
        "Resumen gerencial automático · Sucursales Perú (Lima · Arequipa · Trujillo · Cusco) · "
        "Python + openpyxl"
    )
    c.font = SUBTITLE_FONT
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 18

    ws.merge_cells("A3:H3")
    ws["A3"].fill = PatternFill("solid", fgColor=ACCENT)
    ws.row_dimensions[3].height = 6

    # --- Tarjetas KPI ---------------------------------------------------------
    kpis = [
        ("VENTAS LIMPIAS", len(rows), f"de {report.rows_in} filas sucias"),
        ("IMPORTE TOTAL (S/)", float(total_amount), "suma consolidada"),
        ("DUPLICADOS FUERA", report.duplicates_removed, "eliminados"),
        ("CELDAS CORREGIDAS", report.cells_cleaned, "normalizadas"),
    ]
    for idx, (label, value, sub) in enumerate(kpis):
        col = ["B", "C", "D", "E"][idx]
        for r in (4, 5):
            cell = ws[f"{col}{r}"]
            cell.fill = PatternFill("solid", fgColor=WHITE)
            cell.border = Border(
                left=Side(style="medium", color=ACCENT if idx == 1 else NAVY_LIGHT),
                right=Side(style="thin", color="D9D9D9"),
                top=Side(style="thin", color="D9D9D9"),
                bottom=Side(style="thin", color="D9D9D9"),
            )
        lab = ws[f"{col}4"]
        lab.value = label
        lab.font = KPI_LABEL_FONT
        lab.alignment = Alignment(horizontal="center", vertical="bottom")
        val = ws[f"{col}5"]
        val.value = value
        val.font = KPI_VALUE_FONT
        val.alignment = Alignment(horizontal="center", vertical="top")
        if label.startswith("IMPORTE"):
            val.number_format = MONEY_PEN_FMT
        else:
            val.number_format = INT_FMT
        sub_cell = ws[f"{col}6"]
        sub_cell.value = sub
        sub_cell.font = KPI_SUB_FONT
        sub_cell.alignment = Alignment(horizontal="center")
    ws.row_dimensions[4].height = 16
    ws.row_dimensions[5].height = 26
    ws.row_dimensions[6].height = 14

    # --- Tabla: total por sucursal (G4:H...) ----------------------------------
    ws["G4"] = "TOTAL POR SUCURSAL"
    ws["G4"].font = SECTION_FONT
    ws["G5"] = "Sucursal"
    ws["H5"] = "Total (S/)"
    for col in ("G", "H"):
        cell = ws[f"{col}5"]
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[5].height = 26

    row = 6
    branch_start = row
    for branch, amount in by_branch.most_common():
        ws.cell(row=row, column=7, value=f"{branch} ({count_by_branch[branch]} vent.)")
        c = ws.cell(row=row, column=8, value=float(amount))
        c.number_format = MONEY_FMT
        for col in (7, 8):
            cell = ws.cell(row=row, column=col)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if row % 2 == 0:
                cell.fill = BAND_FILL
        row += 1
    ws.cell(row=row, column=7, value="TOTAL").font = Font(name="Calibri", bold=True, color=NAVY)
    tot = ws.cell(row=row, column=8, value=float(total_amount))
    tot.number_format = MONEY_FMT
    tot.font = Font(name="Calibri", bold=True, color=NAVY)
    for col in (7, 8):
        ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor=BLUE_PALE)
        ws.cell(row=row, column=col).border = THIN_BORDER

    # --- Tabla: ventas más altas (B8:E...) ------------------------------------
    ws.merge_cells("B8:E8")
    ws["B8"] = "🏆  VENTAS DE MAYOR IMPORTE"
    ws["B8"].font = SECTION_FONT
    for i, h in enumerate(["Fecha", "Cliente", "Sucursal", "Importe"]):
        cell = ws.cell(row=9, column=2 + i, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[9].height = 22

    def _amount(r: dict) -> Decimal:
        v = r.get("Importe")
        return Decimal(str(v)) if isinstance(v, (int, float, Decimal)) else Decimal("0")

    top = sorted(rows, key=_amount, reverse=True)[:5]
    row = 10
    for r in top:
        dcell = ws.cell(row=row, column=2, value=r.get("Fecha"))
        if isinstance(r.get("Fecha"), date):
            dcell.number_format = DATE_FMT
        ws.cell(row=row, column=3, value=r.get("Cliente") or "—")
        ws.cell(row=row, column=4, value=r.get("Sucursal") or "—")
        tcell = ws.cell(row=row, column=5, value=float(_amount(r)))
        tcell.number_format = MONEY_FMT
        tcell.font = Font(name="Calibri", bold=True, color=NAVY)
        for col in range(2, 6):
            cell = ws.cell(row=row, column=col)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if row % 2 == 0:
                cell.fill = BAND_FILL
        ws.row_dimensions[row].height = 18
        row += 1

    # --- Gráfico de barras por sucursal (openpyxl) ----------------------------
    if by_branch:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Importe total por sucursal (S/)"
        chart.y_axis.title = "Total (S/)"
        chart.x_axis.title = None
        chart.height = 7.2
        chart.width = 13.5
        chart.legend = None
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showVal = True
        chart.dataLabels.showCatName = False
        data = Reference(ws, min_col=8, min_row=5, max_row=5 + len(by_branch))
        cats = Reference(ws, min_col=7, min_row=branch_start, max_row=5 + len(by_branch))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.shape = 4
        try:
            chart.series[0].graphicalProperties.solidFill = NAVY_LIGHT
            chart.series[0].graphicalProperties.line.solidFill = NAVY
        except Exception:
            pass
        ws.add_chart(chart, "B16")

    ws.merge_cells("A32:H32")
    ws["A32"] = (
        "Generado automáticamente · Hojas: Resumen Gerencial (este dashboard) · "
        "Datos Limpios (tabla consolidada) · Informe (auditoría)"
    )
    ws["A32"].font = Font(name="Calibri", italic=True, color=GREY_MID, size=9)
    ws["A32"].alignment = Alignment(horizontal="center")


# ---------------------------------------------------------------------------
# Datos Limpios
# ---------------------------------------------------------------------------


def _write_data_sheet(ws, columns: list[str], rows: list[dict[str, object]]) -> None:
    ws.title = "Datos Limpios"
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

    _auto_width(ws, max_width=46)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"
    ws.sheet_view.showGridLines = False


# ---------------------------------------------------------------------------
# Informe
# ---------------------------------------------------------------------------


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
        ws.cell(row=row, column=1, value=label).font = Font(name="Calibri", bold=True, color=NAVY)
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


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _style_header(ws, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 32


def _auto_width(ws, max_width: int = 46, margin: int = 5) -> None:
    """Ancho automático holgado: margen extra + mínimos por encabezado."""
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        header = ws.cell(row=1, column=col).value
        width = MIN_HEADER_WIDTHS.get(str(header), 12) if header else 12
        for cell in ws[f"{letter}1:{letter}{ws.max_row}"]:
            for c in cell:
                if c.value is not None:
                    width = max(width, min(len(str(c.value)) + margin, max_width))
        ws.column_dimensions[letter].width = width
