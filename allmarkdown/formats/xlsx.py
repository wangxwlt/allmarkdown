"""xlsx conversion: read directly via openpyxl; each sheet becomes an H2 heading plus a table."""

from pathlib import Path

from ..common import _build_doc_title, _render_heading, _sheet_rows_to_markdown
from ..core import register


@register(".xlsx")
def convert(file_path: Path, **options) -> str:
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise ImportError("openpyxl is not installed; run: pip install openpyxl")

    wb = load_workbook(str(file_path), data_only=True)
    lines = [_build_doc_title(None, file_path), ""]

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        lines.append(_render_heading(sheet_name, 1))
        lines.append("")
        if ws.max_row == 0:
            continue

        table = _sheet_rows_to_markdown(
            ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True)
        )
        if table:
            lines.append(table)
        lines.append("")

    wb.close()
    return "\n".join(lines)
