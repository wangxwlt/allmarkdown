"""allmarkdown - a standalone library that converts docx / pdf / xlsx / xls / txt to Markdown."""

from importlib.metadata import PackageNotFoundError, version as _version

from . import formats  # noqa: F401  triggers format-module registration
from .core import SUPPORTED_EXTENSIONS, convert_all, convert_to_md

try:
    __version__ = _version("allmarkdown")
except PackageNotFoundError:
    __version__ = "0.0.2"

__all__ = [
    "SUPPORTED_EXTENSIONS",
    "convert_to_md",
    "convert_all",
    "__version__",
]