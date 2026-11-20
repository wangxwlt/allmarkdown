"""xlsx 转换：openpyxl 直读，每个 sheet 输出为二级标题 + 表格。"""

from pathlib import Path

from ..core import register


@register(".xlsx")
def convert(file_path: Path, **options) -> str:
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise ImportError("openpyxl 未安装，请执行: pip install openpyxl")

    wb = load_workbook(str(file_path), data_only=True)
    lines = [f"# {file_path.stem}\n"]

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        lines.append(f"## {sheet_name}\n")
        if ws.max_row == 0:
            continue

        header_added = False
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
            cells = [str(c).replace("|", "\\|").replace("\n", "<br>") if c is not None else ""
                     for c in row]
            if all(c == "" for c in cells):
                continue
            lines.append("| " + " | ".join(cells) + " |")
            if not header_added:
                lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
                header_added = True
        lines.append("")

    wb.close()
    return "\n".join(lines)