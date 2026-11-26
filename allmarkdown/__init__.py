"""allmarkdown - a standalone library that converts docx / pdf / xlsx / xls / txt to Markdown."""

from . import formats  # noqa: F401  triggers format-module registration
from .core import SUPPORTED_EXTENSIONS, convert_all, convert_to_md

__version__ = "0.0.1"

__all__ = [
    "SUPPORTED_EXTENSIONS",
    "convert_to_md",
    "convert_all",
    "__version__",
]