"""Tests de limpieza de celdas: texto, números y fechas."""

from decimal import Decimal

from excel_cleaner.cleaning import clean_date, clean_number, clean_text, is_empty


def test_clean_text_trims_and_capitalizes():
    value, changed = clean_text("  taller hermanos ruiz ")
    assert value == "Taller Hermanos Ruiz"
    assert changed


def test_clean_text_empty_sentinel():
    value, _ = clean_text("N/A")
    assert value == ""


def test_is_empty_sentinels():
    assert is_empty("sin datos")
    assert is_empty("  ")
    assert not is_empty("algo")


def test_clean_number_european():
    value, _ = clean_number("1.234,56 €")
    assert value == Decimal("1234.56")
    value, _ = clean_number("120,00")
    assert value == Decimal("120.00")


def test_clean_number_american_and_pen():
    value, _ = clean_number("$3,000.00")
    assert value == Decimal("3000.00")
    value, _ = clean_number("S/ 1,050.00")
    assert value == Decimal("1050.00")
    value, _ = clean_number("£1,800.00")
    assert value == Decimal("1800.00")


def test_clean_number_parentheses_negative():
    value, _ = clean_number("(1.200,00)")
    assert value == Decimal("-1200.00")


def test_clean_number_invalid():
    value, changed = clean_number("abc")
    assert value is None
    assert changed


def test_clean_date_formats():
    assert clean_date("15/01/2026")[0].isoformat() == "2026-01-15"
    assert clean_date("2026-03-10")[0].isoformat() == "2026-03-10"
    assert clean_date("20 de enero de 2026")[0].isoformat() == "2026-01-20"
    assert clean_date("14 March 2026")[0].isoformat() == "2026-03-14"
    assert clean_date("01/20/2026")[0].isoformat() == "2026-01-20"
