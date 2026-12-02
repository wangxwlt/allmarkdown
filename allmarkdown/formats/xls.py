"""xls conversion: read directly via xlrd."""

from pathlib import Path

from ..common import _build_doc_title, _render_heading, _sheet_rows_to_markdown
from ..core import register


@register(".xls")
def convert(file_path: Path, **options) -> str:
    try:
        import xlrd
    except ImportError:
        raise ImportError("xlrd is not installed; run: pip install xlrd")

    wb = xlrd.open_workbook(str(file_path))
    lines = [_build_doc_title(None, file_path), ""]

    for sheet in wb.sheets():
        lines.append(_render_heading(sheet.name, 1))
        lines.append("")
        rows = (
            [sheet.cell_value(row_idx, col_idx) for col_idx in range(sheet.ncols)]
            for row_idx in range(sheet.nrows)
        )
        table = _sheet_rows_to_markdown(rows)
        if table:
            lines.append(table)
        lines.append("")

    return "\n".join(lines)
