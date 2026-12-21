"""Local payroll normalization. No network calls or payroll calculations."""

from .core import ConversionError, ConversionResult, convert

__all__ = ["ConversionError", "ConversionResult", "convert"]
__version__ = "0.1.0"
