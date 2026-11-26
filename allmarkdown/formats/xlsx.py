"""xlsx conversion: read directly via openpyxl; each sheet becomes an H2 heading plus a table."""

from pathlib import Path

from ..common import _table_to_md
from ..core import register


@register(".xlsx")
def convert(file_path: Path, **options) -> str:
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise ImportError("openpyxl is not installed; run: pip install openpyxl")

    wb = load_workbook(str(file_path), data_only=True)
    lines = [f"# {file_path.stem}\n"]

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        lines.append(f"## {sheet_name}\n")
        if ws.max_row == 0:
            continue

        rows = []
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
            cells = ["" if c is None else str(c) for c in row]
            if all(c == "" for c in cells):
                continue
            rows.append(cells)
        if rows:
            lines.append(_table_to_md(rows))
        lines.append("")

    wb.close()
    return "\n".join(lines)