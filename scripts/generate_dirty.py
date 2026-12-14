"""Genera 4 reportes de ventas 'sucios' de sucursales en Perú.

Cada archivo simula lo que envía una sucursal a fin de mes:
    - Filas vacías al inicio (el encabezado NO está en la fila 1)
    - Encabezados inconsistentes por sucursal
      (Cliente / Nombre Cliente / CLIENTE / Cliente / Razón Social…)
    - Fechas en formatos mezclados (dd/mm/aaaa, ISO, texto largo, US)
    - Importes como texto con S/, coma decimal o separador de miles
    - Textos con espacios extra y MAYÚSCULAS/minúsculas mezcladas
    - Filas duplicadas dentro del archivo y entre sucursales
    - Al menos 15 filas de datos por archivo

Ejecutar:  py -m scripts.generate_dirty
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "samples" / "excel_sucios"

HEADER_FILL = PatternFill("solid", fgColor="C00000")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", bold=True, color="C00000", size=13)


def _write(path: Path, title: str | None, headers: list[str], rows: list[list[object]], blank_top: int = 0) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Reporte"
    r = 1
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        r += 1
    for _ in range(blank_top):
        r += 1  # filas vacías antes del encabezado
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=r, column=col, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    r += 1
    for row in rows:
        for col, value in enumerate(row, start=1):
            ws.cell(row=r, column=col, value=value)
        r += 1
    wb.save(path)


def lima() -> Path:
    """Lima: título + 2 filas vacías, encabezados en mayúsculas, S/ con coma."""
    headers = ["FECHA", "CLIENTE", "PRODUCTO", "CANTIDAD", "PRECIO UNITARIO", "IMPORTE", "VENDEDOR"]
    rows = [
        ["05/01/2026", "  minimarket los andes ", "Papel bond A4 millar", 20, "S/ 18,50", "S/ 370,00", "J. Quispe"],
        ["2026-01-08", "CAFÉ CENTRAL", "Tóner láser HP 26A", 5, "S/ 210,00", "S/ 1.050,00", "J. Quispe"],
        ["12 de enero de 2026", "Librería El Saber", "Cuadernos universitarios", 50, "S/ 6,50", "S/ 325,00", "M. Torres"],
        ["15/01/2026", "Oficina Total", "Sillas oficina ergonómicas", 6, "S/ 320,00", "S/ 1.920,00", "M. Torres"],
        ["01/20/2026", "Greenfield Studios", "Horas de producción de video", 20, "S/ 540,00", "S/ 10.800,00", "J. Quispe"],
        ["22/01/2026", "Taller Hermanos Ruiz", "Licencias de software (anual)", 10, "S/ 432,00", "S/ 4.320,00", "L. Prado"],
        ["25/01/2026", "  minimarket los andes ", "Archivadores de palanca", 40, "S/ 9,90", "S/ 396,00", "J. Quispe"],
        ["2026-01-28", "CAFÉ CENTRAL", "Papel bond A4 millar", 15, "S/ 18,50", "S/ 277,50", "M. Torres"],
        ["30/01/2026", "Librería El Saber", "Lapiceros caja x50", 10, "S/ 22,00", "S/ 220,00", "L. Prado"],
        ["02/02/2026", "Oficina Total", "Mesa de oficina 120x60", 2, "S/ 540,00", "S/ 1.080,00", "M. Torres"],
        ["05/02/2026", "Taller Hermanos Ruiz", "Soporte técnico mensual", 12, "S/ 162,00", "S/ 1.944,00", "J. Quispe"],
        # Duplicado interno (misma fecha/cliente/producto/importe).
        ["05/01/2026", "Minimarket Los Andes", "Papel bond A4 millar", 20, "S/ 18,50", "S/ 370,00", "J. Quispe"],
        ["10/02/2026", "Greenfield Studios", "Paquete de motion graphics", 1, "S/ 4.500,00", "S/ 4.500,00", "L. Prado"],
        ["12/02/2026", "CAFÉ CENTRAL", "Tóner láser HP 26A", 3, "S/ 210,00", "S/ 630,00", "J. Quispe"],
        ["15/02/2026", "Librería El Saber", "Cuadernos universitarios", 30, "S/ 6,50", "S/ 195,00", "M. Torres"],
        ["18/02/2026", "Oficina Total", "Archivadores de palanca", 25, "S/ 9,90", "S/ 247,50", "L. Prado"],
    ]
    path = OUT / "ventas_lima.xlsx"
    _write(path, "REPORTE DE VENTAS — SUCURSAL LIMA (enero–febrero 2026)", headers, rows, blank_top=2)
    return path


def arequipa() -> Path:
    """Arequipa: sin título, 1 fila vacía inicial, alias 'Nombre Cliente'."""
    headers = ["Fecha", "Nombre Cliente", "Producto", "Cantidad", "Precio", "Total", "Vendedor"]
    rows = [
        ["2026-01-06", "  bodega la campiña ", "Papel bond A4 millar", 12, "18.50", "222.00", "R. Mamani"],
        ["09/01/2026", "HOTEL CASA ANDINA", "Sillas oficina ergonómicas", 4, "320.00", "1,280.00", "R. Mamani"],
        ["13 de enero de 2026", "Librería El Saber", "Cuadernos universitarios", 40, "6.50", "260.00", "P. Ccopa"],
        ["17/01/2026", "bodega la campiña", "Lapiceros caja x50", 8, "22.00", "176.00", "R. Mamani"],
        ["21/01/2026", "Oficina Total", "Tóner láser HP 26A", 2, "210.00", "420.00", "P. Ccopa"],
        ["01/24/2026", "HOTEL CASA ANDINA", "Mesa de oficina 120x60", 1, "540.00", "540.00", "R. Mamani"],
        ["28/01/2026", "Minimarket Los Andes", "Archivadores de palanca", 30, "9.90", "297.00", "P. Ccopa"],
        ["31/01/2026", "Librería El Saber", "Papel bond A4 millar", 18, "18.50", "333.00", "R. Mamani"],
        ["2026-02-03", "  bodega la campiña ", "Cuadernos universitarios", 25, "6.50", "162.50", "P. Ccopa"],
        ["06/02/2026", "HOTEL CASA ANDINA", "Lapiceros caja x50", 6, "22.00", "132.00", "R. Mamani"],
        ["11/02/2026", "Oficina Total", "Sillas oficina ergonómicas", 3, "320.00", "960.00", "P. Ccopa"],
        ["14/02/2026", "Minimarket Los Andes", "Tóner láser HP 26A", 4, "210.00", "840.00", "R. Mamani"],
        ["18/02/2026", "Librería El Saber", "Archivadores de palanca", 20, "9.90", "198.00", "P. Ccopa"],
        # Duplicado entre sucursales: misma venta que Lima (05/01, Minimarket, Papel bond, 370).
        ["05/01/2026", "Minimarket Los Andes", "Papel bond A4 millar", 20, "18.50", "370.00", "R. Mamani"],
        ["21/02/2026", "HOTEL CASA ANDINA", "Papel bond A4 millar", 10, "18.50", "185.00", "R. Mamani"],
        ["25/02/2026", "bodega la campiña", "Tóner láser HP 26A", 2, "210.00", "420.00", "P. Ccopa"],
    ]
    path = OUT / "ventas_arequipa.xlsx"
    _write(path, None, headers, rows, blank_top=1)
    return path


def trujillo() -> Path:
    """Trujillo: título, sin filas vacías, alias 'Cliente / Razón Social'."""
    headers = ["FECHA DE VENTA", "Cliente / Razón Social", "PRODUCTO", "CANT.", "P. UNITARIO", "IMPORTE TOTAL", "VENDEDOR"]
    rows = [
        ["07/01/2026", "  pollería don pollo ", "Papel bond A4 millar", 9, "S/ 18,50", "S/ 166,50", "S. Vega"],
        ["10/01/2026", "LIBRERÍA EL SABER", "Cuadernos universitarios", 35, "S/ 6,50", "S/ 227,50", "S. Vega"],
        ["2026-01-14", "Hotel Casa Andina", "Sillas oficina ergonómicas", 5, "S/ 320,00", "S/ 1.600,00", "D. Ríos"],
        ["18 de enero de 2026", "Bodega La Campiña", "Lapiceros caja x50", 7, "S/ 22,00", "S/ 154,00", "S. Vega"],
        ["23/01/2026", "pollería don pollo", "Archivadores de palanca", 22, "S/ 9,90", "S/ 217,80", "D. Ríos"],
        ["27/01/2026", "LIBRERÍA EL SABER", "Tóner láser HP 26A", 3, "S/ 210,00", "S/ 630,00", "S. Vega"],
        ["01/30/2026", "Hotel Casa Andina", "Mesa de oficina 120x60", 2, "S/ 540,00", "S/ 1.080,00", "D. Ríos"],
        ["02/02/2026", "Bodega La Campiña", "Papel bond A4 millar", 14, "S/ 18,50", "S/ 259,00", "S. Vega"],
        ["05/02/2026", "  pollería don pollo ", "Cuadernos universitarios", 28, "S/ 6,50", "S/ 182,00", "D. Ríos"],
        ["09/02/2026", "LIBRERÍA EL SABER", "Archivadores de palanca", 15, "S/ 9,90", "S/ 148,50", "S. Vega"],
        ["13/02/2026", "Hotel Casa Andina", "Lapiceros caja x50", 5, "S/ 22,00", "S/ 110,00", "D. Ríos"],
        ["17/02/2026", "Bodega La Campiña", "Tóner láser HP 26A", 2, "S/ 210,00", "S/ 420,00", "S. Vega"],
        ["20/02/2026", "pollería don pollo", "Sillas oficina ergonómicas", 2, "S/ 320,00", "S/ 640,00", "D. Ríos"],
        ["24/02/2026", "LIBRERÍA EL SABER", "Papel bond A4 millar", 16, "S/ 18,50", "S/ 296,00", "S. Vega"],
        ["27/02/2026", "Hotel Casa Andina", "Cuadernos universitarios", 20, "S/ 6,50", "S/ 130,00", "D. Ríos"],
    ]
    path = OUT / "ventas_trujillo.xlsx"
    _write(path, "REPORTE DE VENTAS — SUCURSAL TRUJILLO (enero–febrero 2026)", headers, rows, blank_top=0)
    return path


def cusco() -> Path:
    """Cusco: 3 filas vacías iniciales, alias en inglés (Date/Customer...)."""
    headers = ["Date", "Customer", "Description", "Qty", "Unit Price", "Amount", "Sales Rep"]
    rows = [
        ["08/01/2026", "  andes travel tours ", "Papel bond A4 millar", 11, "18.50", "203.50", "K. Huamán"],
        ["2026-01-11", "HOTEL INKA PALACE", "Sillas oficina ergonómicas", 6, "320.00", "1,920.00", "K. Huamán"],
        ["16 de enero de 2026", "Librería El Saber", "Cuadernos universitarios", 45, "6.50", "292.50", "Y. Quispe"],
        ["20/01/2026", "andes travel tours", "Lapiceros caja x50", 9, "22.00", "198.00", "K. Huamán"],
        ["24/01/2026", "HOTEL INKA PALACE", "Mesa de oficina 120x60", 2, "540.00", "1,080.00", "Y. Quispe"],
        ["01/27/2026", "Bodega La Campiña", "Archivadores de palanca", 18, "9.90", "178.20", "K. Huamán"],
        ["30/01/2026", "andes travel tours", "Tóner láser HP 26A", 3, "210.00", "630.00", "Y. Quispe"],
        ["03/02/2026", "HOTEL INKA PALACE", "Papel bond A4 millar", 13, "18.50", "240.50", "K. Huamán"],
        ["07/02/2026", "Librería El Saber", "Archivadores de palanca", 24, "9.90", "237.60", "Y. Quispe"],
        ["10/02/2026", "  andes travel tours ", "Cuadernos universitarios", 32, "6.50", "208.00", "K. Huamán"],
        ["14/02/2026", "HOTEL INKA PALACE", "Lapiceros caja x50", 7, "22.00", "154.00", "Y. Quispe"],
        ["18/02/2026", "Bodega La Campiña", "Sillas oficina ergonómicas", 3, "320.00", "960.00", "K. Huamán"],
        ["21/02/2026", "andes travel tours", "Tóner láser HP 26A", 2, "210.00", "420.00", "Y. Quispe"],
        ["25/02/2026", "HOTEL INKA PALACE", "Cuadernos universitarios", 22, "6.50", "143.00", "K. Huamán"],
        ["28/02/2026", "Librería El Saber", "Papel bond A4 millar", 17, "18.50", "314.50", "Y. Quispe"],
    ]
    path = OUT / "ventas_cusco.xlsx"
    _write(path, None, headers, rows, blank_top=3)
    return path


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    for fn in (lima, arequipa, trujillo, cusco):
        print(f"Creado: {fn()}")


if __name__ == "__main__":
    main()
