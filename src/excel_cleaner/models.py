"""Modelos y configuración del limpiador-combinador.

La configuración (YAML) describe *qué* limpiar sin tocar código:
columnas canónicas, sinónimos, reglas por tipo y claves de deduplicación.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import yaml


@dataclass(slots=True)
class CleanConfig:
    """Reglas de limpieza configurables (ver config.example.yaml)."""

    # Nombre canónico -> lista de alias/sinónimos tal cual aparecen sucios.
    column_aliases: dict[str, list[str]] = field(default_factory=dict)
    # Columnas que deben ser fecha / número.
    date_columns: list[str] = field(default_factory=list)
    number_columns: list[str] = field(default_factory=list)
    # Columnas de texto a normalizar (trim + capitalización suave).
    text_columns: list[str] = field(default_factory=list)
    # Claves para deduplicar (tras normalizar).
    dedupe_keys: list[str] = field(default_factory=list)
    # Valores que cuentan como "vacío".
    empty_sentinels: list[str] = field(
        default_factory=lambda: ["", "N/A", "NA", "null", "None", "-", "sin datos"]
    )
    # Columnas obligatorias: si faltan tras limpiar, se avisa.
    required_columns: list[str] = field(default_factory=list)
    # Separador de miles/decimal aceptado además del de Excel.
    decimal_comma: bool = True

    @classmethod
    def from_yaml(cls, path: str | Path) -> "CleanConfig":
        data = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}
        return cls(
            column_aliases={str(k): [str(v) for v in vals] for k, vals in (data.get("column_aliases") or {}).items()},
            date_columns=[str(c) for c in data.get("date_columns") or []],
            number_columns=[str(c) for c in data.get("number_columns") or []],
            text_columns=[str(c) for c in data.get("text_columns") or []],
            dedupe_keys=[str(c) for c in data.get("dedupe_keys") or []],
            empty_sentinels=[str(c) for c in data.get("empty_sentinels") or ["", "N/A", "NA", "null", "None", "-", "sin datos"]],
            required_columns=[str(c) for c in data.get("required_columns") or []],
            decimal_comma=bool(data.get("decimal_comma", True)),
        )

    def alias_map(self) -> dict[str, str]:
        """'nombre sucio' (minúsculas) -> nombre canónico."""
        mapping: dict[str, str] = {}
        for canonical, aliases in self.column_aliases.items():
            mapping[canonical.strip().lower()] = canonical
            for alias in aliases:
                mapping[str(alias).strip().lower()] = canonical
        return mapping


@dataclass(slots=True)
class CleanReport:
    """Resumen auditable de una limpieza (para la hoja 'Informe')."""

    files_processed: int = 0
    rows_in: int = 0
    rows_out: int = 0
    duplicates_removed: int = 0
    empty_rows_removed: int = 0
    cells_cleaned: int = 0
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    # Columna canónica -> nº de celdas corregidas (solo informativa).
    fixes_by_column: dict[str, int] = field(default_factory=dict)
