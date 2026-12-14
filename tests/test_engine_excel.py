"""Tests de integración: archivos sucios -> tabla limpia -> Excel."""

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_cleaner import CleanConfig, clean_and_combine
from excel_cleaner.excel_exporter import export_cleaned


@pytest.fixture()
def config() -> CleanConfig:
    return CleanConfig(
        column_aliases={
            "Fecha": ["FECHA", "Fecha de emisión"],
            "Cliente": ["CLIENTE", "Customer"],
            "Descripcion": ["DESCRIPCIÓN", "Concepto"],
            "Importe": ["IMPORTE", "Amount"],
        },
        date_columns=["Fecha"],
        number_columns=["Importe"],
        text_columns=["Cliente", "Descripcion"],
        dedupe_keys=["Fecha", "Cliente", "Descripcion", "Importe"],
        required_columns=["Fecha", "Cliente", "Importe"],
    )


def _write_dirty(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.append(["FECHA", "CLIENTE", "DESCRIPCIÓN", "IMPORTE"])
    ws.append(["15/01/2026", "  taller ruiz ", "Licencias", "1.200,00 €"])
    ws.append(["2026-01-15", "Taller Ruiz", "Licencias", "1200,00"])  # duplicado tras limpiar
    ws.append(["", "", "", ""])  # vacía
    wb.save(path)


def test_clean_and_combine_dedupes_and_normalizes(tmp_path, config):
    _write_dirty(tmp_path / "sucio.xlsx")
    columns, rows, report = clean_and_combine([tmp_path], config)
    assert columns == ["Fecha", "Sucursal", "Cliente", "Descripcion", "Importe"]
    assert report.rows_in == 3
    assert report.rows_out == 1
    assert report.duplicates_removed == 1
    assert report.empty_rows_removed == 1
    assert rows[0]["Cliente"] == "Taller Ruiz"
    assert float(rows[0]["Importe"]) == 1200.00


def test_export_cleaned_excel(tmp_path, config):
    _write_dirty(tmp_path / "sucio.xlsx")
    columns, rows, report = clean_and_combine([tmp_path], config)
    out = export_cleaned(columns, rows, report, tmp_path / "limpio.xlsx")
    assert out.exists()
    wb = load_workbook(out)
    assert wb.sheetnames == ["Resumen Gerencial", "Datos Limpios", "Informe"]
    ws = wb["Datos Limpios"]
    assert ws["A1"].value == "Fecha"
    assert ws.max_row == 2
    assert float(ws["E2"].value) == 1200.00
