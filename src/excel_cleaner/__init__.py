"""Limpiador-Combinador de Excel.

Limpia y combina varios archivos Excel/CSV desordenados en un único
libro listo para analizar, con informe auditable de cada corrección.
"""

from .engine import clean_and_combine, collect_files
from .models import CleanConfig, CleanReport

__version__ = "1.0.0"
__all__ = ["CleanConfig", "CleanReport", "clean_and_combine", "collect_files"]
