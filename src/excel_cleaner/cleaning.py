"""Normalización de celdas individuales.

Cada función recibe el valor crudo de Excel (str | int | float | date)
y devuelve el valor limpio + si hubo corrección. Nunca inventa datos:
lo que no se puede interpretar queda vacío y se contabiliza como error
en el informe, no como dato falso.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

# Sentinelas por defecto (se amplían desde la config YAML).
DEFAULT_SENTINELS = {"", "n/a", "na", "null", "none", "-", "sin datos", "s/d"}

_MONTHS = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10,
    "noviembre": 11, "diciembre": 12,
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11,
    "december": 12,
}


def is_empty(value: object, sentinels: set[str] | None = None) -> bool:
    """True si la celda está vacía o es un centinela tipo 'N/A'."""
    if value is None:
        return True
    if isinstance(value, str):
        s = sentinels if sentinels is not None else DEFAULT_SENTINELS
        return value.strip().lower() in s
    return False


def clean_text(value: object, sentinels: set[str] | None = None) -> tuple[str, bool]:
    """Trim + colapsa espacios + capitalización suave. Devuelve (valor, cambió)."""
    if value is None:
        return "", False
    raw = str(value)
    if is_empty(raw, sentinels):
        return "", raw.strip() != ""
    cleaned = re.sub(r"\s+", " ", raw).strip()
    # Capitalización por palabra cuando el texto viene en un solo caso
    # (TODO MAYÚSCULAS o todo minúsculas): 'TALLER HERMANOS RUIZ' y
    # 'taller hermanos ruiz' -> 'Taller Hermanos Ruiz'. Si ya trae mezcla
    # de casos ('Taller Ruiz'), se respeta tal cual.
    if cleaned and (cleaned.isupper() or cleaned.islower()):
        cleaned = " ".join(w[:1].upper() + w[1:].lower() if w else w for w in cleaned.split(" "))
    elif cleaned and cleaned[0].islower():
        cleaned = cleaned[:1].upper() + cleaned[1:]
    return cleaned, cleaned != raw


def clean_number(value: object, *, decimal_comma: bool = True) -> tuple[Decimal | None, bool]:
    """Acepta 1.234,56 / 1,234.56 / 'S/ 1,234.50' / '€ 850' / '(1.200,00)'."""
    if value is None or isinstance(value, bool):
        return None, False
    if isinstance(value, (int, float, Decimal)):
        try:
            return Decimal(str(value)), False
        except InvalidOperation:
            return None, True
    raw = str(value).strip()
    if is_empty(raw):
        return None, raw != ""
    s = raw
    negative = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    # Quitar símbolos de moneda y espacios.
    s = re.sub(r"(S/|€|\$|£|EUR|USD|PEN|GBP|MXN)", "", s, flags=re.IGNORECASE)
    s = s.replace(" ", "").replace("\u00a0", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s and decimal_comma:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) <= 3 and "." not in s:
            # '1,234' como miles solo si no parece decimal con 3 decimales.
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    try:
        result = Decimal(s)
    except InvalidOperation:
        return None, True
    return (-result if negative else result), True


def clean_date(value: object) -> tuple[date | None, bool]:
    """Acepta datetime/date de Excel y textos dd/mm/aaaa, ISO y '12 de enero de 2026'."""
    if value is None or (isinstance(value, str) and is_empty(value)):
        return None, False
    if isinstance(value, datetime):
        return value.date(), False
    if isinstance(value, date):
        return value, False
    raw = str(value).strip()
    s = raw.lower()

    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        y, mo, d = (int(x) for x in m.groups())
        try:
            return date(y, mo, d), True
        except ValueError:
            return None, True

    m = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", s)
    if m:
        d, mo, y = (int(x) for x in m.groups())
        if mo > 12 and d <= 12:  # formato US m/d/Y
            d, mo = mo, d
        try:
            return date(y, mo, d), True
        except ValueError:
            return None, True

    m = re.search(r"(\d{1,2})\s+de\s+(\w+)\s+de\s+(\d{4})", s)
    if m and m.group(2) in _MONTHS:
        try:
            return date(int(m.group(3)), _MONTHS[m.group(2)], int(m.group(1))), True
        except ValueError:
            return None, True

    m = re.search(r"(\d{1,2})\s+(\w+)\s+(\d{4})", s)
    if m and m.group(2) in _MONTHS:
        try:
            return date(int(m.group(3)), _MONTHS[m.group(2)], int(m.group(1))), True
        except ValueError:
            return None, True
    return None, True


def canonical_header(value: object, alias_map: dict[str, str]) -> str:
    """Normaliza un encabezado: trim, minúsculas para buscar alias, canónico si existe."""
    if value is None:
        return ""
    raw = re.sub(r"\s+", " ", str(value)).strip()
    return alias_map.get(raw.lower(), raw)
