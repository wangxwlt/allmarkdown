"""xls 转换：xlrd 直读。"""

from pathlib import Path

from ..core import register


@register(".xls")
def convert(file_path: Path, **options) -> str:
    try:
        import xlrd
    except ImportError:
        raise ImportError("xlrd 未安装，请执行: pip install xlrd")

    wb = xlrd.open_workbook(str(file_path))
    lines = [f"# {file_path.stem}\n"]

    for sheet in wb.sheets():
        lines.append(f"## {sheet.name}\n")
        header_added = False
        for row_idx in range(sheet.nrows):
            cells = [str(sheet.cell_value(row_idx, col_idx)).replace("|", "\\|").replace("\n", "<br>")
                     for col_idx in range(sheet.ncols)]
            if all(c.strip() == "" for c in cells):
                continue
            lines.append("| " + " | ".join(cells) + " |")
            if not header_added:
                lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
                header_added = True
        lines.append("")

    return "\n".join(lines)