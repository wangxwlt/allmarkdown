"""allmarkdown —— 将 docx / pdf / xlsx / xls / txt 转为 Markdown 的独立工具库。"""

from . import formats  # noqa: F401  触发各格式模块注册
from .core import SUPPORTED_EXTENSIONS, convert_all, convert_to_md

__version__ = "0.0.1"

__all__ = [
    "SUPPORTED_EXTENSIONS",
    "convert_to_md",
    "convert_all",
    "__version__",
]