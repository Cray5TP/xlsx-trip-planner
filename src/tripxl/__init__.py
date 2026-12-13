"""tripxl: trip JSON -> polished, macro-free .xlsx."""
from .cli import build_file
from .kit import build
from .schema import SCHEMA, TripError, validate

__all__ = ["build", "build_file", "validate", "SCHEMA", "TripError"]
__version__ = "0.1.0"
