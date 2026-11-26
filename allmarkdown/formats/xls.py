"""xls conversion: read directly via xlrd."""

from pathlib import Path

from ..common import _table_to_md
from ..core import register


@register(".xls")
def convert(file_path: Path, **options) -> str:
    try:
        import xlrd
    except ImportError:
        raise ImportError("xlrd is not installed; run: pip install xlrd")

    wb = xlrd.open_workbook(str(file_path))
    lines = [f"# {file_path.stem}\n"]

    for sheet in wb.sheets():
        lines.append(f"## {sheet.name}\n")
        rows = []
        for row_idx in range(sheet.nrows):
            cells = [str(sheet.cell_value(row_idx, col_idx))
                     for col_idx in range(sheet.ncols)]
            if all(c.strip() == "" for c in cells):
                continue
            rows.append(cells)
        if rows:
            lines.append(_table_to_md(rows))
        lines.append("")

    return "\n".join(lines)