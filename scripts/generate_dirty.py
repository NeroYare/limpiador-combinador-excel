"""Genera 3 archivos 'sucios' de ejemplo (Excel + CSV) para la demo.

Cada archivo simula lo que entrega un cliente real al final de mes:
encabezados distintos, fechas en 4 formatos, importes con coma decimal
y símbolos de moneda, textos con mayúsculas/espacios, filas vacías,
centinelas N/A y duplicados entre archivos.

Ejecutar:  py -m scripts.generate_dirty
"""

from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "samples" / "sucios"

HEADER_FILL = PatternFill("solid", fgColor="C00000")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF")


def _write_xlsx(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Datos"
    ws.append(headers)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for row in rows:
        ws.append(row)
    wb.save(path)


def _write_csv(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        writer.writerows(rows)


def ventas_enero() -> Path:
    """Excel: encabezados en mayúsculas, fechas dd/mm/aaaa, importes con €."""
    headers = ["FECHA", "CLIENTE", "PROVEEDOR", "DESCRIPCIÓN", "CANTIDAD", "PRECIO", "IMPORTE", "MONEDA"]
    rows = [
        ["15/01/2026", "  taller hermanos ruiz ", "Nova Tech SL", "Licencias software anual", 10, "120,00 €", "1.200,00 €", "EUR"],
        ["2026-01-18", "CAFÉ CENTRAL SL", "Oficina Total SA", "Papel A4 caja 10 paquetes", 4, "28,50", "114,00", "EUR"],
        ["20 de enero de 2026", "Greenfield Studios", "Bright Media LLC", "Video production hours", 20, "$150.00", "$3,000.00", "USD"],
        ["", "", "", "", "", "", "", ""],  # fila vacía
        ["22/01/2026", "Minimarket Los Andes EIRL", "Andina Suministros SAC", "Papel bond A4 millar", 20, "S/ 18.50", "S/ 370.00", "PEN"],
        ["25/01/2026", "N/A", "Oficina Total SA", "Tóner láser negro", 2, "59,99", "119,98", "EUR"],
        ["28/01/2026", "Harbour Hotels Ltd", "London Creative Studio Ltd", "Brand identity package", 1, "£1,800.00", "£1,800.00", "GBP"],
    ]
    path = OUT / "ventas_enero.xlsx"
    _write_xlsx(path, headers, rows)
    return path


def compras_marzo() -> Path:
    """Excel: alias distintos (Fecha de emisión, Customer...), fechas ISO/texto."""
    headers = ["Fecha de emisión", "Customer", "Supplier", "Concepto", "Qty", "Unit Price", "Amount", "Currency"]
    rows = [
        ["2026-03-10", "Taller Hermanos Ruiz", "Nova Tech SL", "Licencias software anual", 12, "120,00", "1.440,00", "EUR"],
        ["12/03/2026", "Café Central SL", "Oficina Total SA", "Sillas oficina ergonómicas", 6, "89,00", "534,00", "EUR"],
        ["14 March 2026", "Greenfield Studios", "Bright Media LLC", "Motion graphics package", 2, "$1,250.00", "$2,500.00", "USD"],
        ["2026-03-15", "Minimarket Los Andes EIRL", "Andina Suministros SAC", "Archivadores de palanca", 40, "S/ 9.90", "S/ 396.00", "PEN"],
        ["16/03/2026", "Harbour Hotels Ltd", "London Creative Studio Ltd", "SEO audit and setup", 1, "£650.00", "£650.00", "GBP"],
        # Duplicado exacto de la fila 1 (tras normalizar) -> debe eliminarse.
        ["10/03/2026", "TALLER HERMANOS RUIZ", "Nova Tech SL", "Licencias software anual", 12, "120,00", "1.440,00", "EUR"],
    ]
    path = OUT / "compras_marzo.xlsx"
    _write_xlsx(path, headers, rows)
    return path


def caja_mayo() -> Path:
    """CSV: separador coma, importes europeos con punto de miles, duplicado con enero."""
    headers = ["Dia", "Cliente / Razón Social", "Proveedor / Empresa", "Detalle", "Cant.", "P. Unitario", "Importe total", "Divisa"]
    rows = [
        ["20/05/2026", "Taller Hermanos Ruiz", "Nova Tech SL", "Hosting cloud anual", "1", "480,00", "480,00", "EUR"],
        ["05/05/2026", "Café Central SL", "Oficina Total SA", "Mesa de oficina 120x60", "2", "149,00", "298,00", "EUR"],
        ["18/05/2026", "Greenfield Studios", "Bright Media LLC", "Video production hours", "25", "150.00", "3,750.00", "USD"],
        ["10/05/2026", "Minimarket Los Andes EIRL", "Andina Suministros SAC", "Toner láser HP 26A", "5", "210,00", "1.050,00", "PEN"],
        ["09/05/2026", "Harbour Hotels Ltd", "London Creative Studio Ltd", "Social media content pack", "4", "420,00", "1,680.00", "GBP"],
        # Duplicado de enero (misma fecha/cliente/concepto/importe tras limpiar).
        ["15/01/2026", "taller hermanos ruiz", "Nova Tech SL", "Licencias software anual", "10", "120,00", "1.200,00", "EUR"],
        ["", "sin datos", "-", "N/A", "", "", "", ""],
    ]
    path = OUT / "caja_mayo.csv"
    _write_csv(path, headers, rows)
    return path


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    for fn in (ventas_enero, compras_marzo, caja_mayo):
        print(f"Creado: {fn()}")


if __name__ == "__main__":
    main()
