#!/usr/bin/env python3
"""Generate non-standard (corner-case leaning) test samples into examples/samples/synthetic/.

Deliberately crafted corner cases:
  docx: hand-numbered headings without Heading styles, auto-numbered/bulleted lists, nested tables, special characters
  pdf : two columns, Chinese headings, mixed numbering (1)/（一）/第1节), per-page headers
  xlsx: merged cells, formulas, leading zeros, vertical bars/newlines, very long text
  txt : paragraphs without blank lines, indentation, mixed numbering

Usage:
  cd <project root>
  .venv/bin/python examples/gen_messy_samples.py
"""
from pathlib import Path

EXAMPLES = Path(__file__).resolve().parent


def gen_messy_docx(path):
    from docx import Document

    doc = Document()
    # No Heading style: bold + Chinese numbering, headings are inferred from numbering alone
    p = doc.add_paragraph()
    r = p.add_run("第一章 总则")
    r.bold = True
    doc.add_paragraph("第一条 目的")
    doc.add_paragraph("正文内容，未使用任何内置标题样式。")

    # Auto-numbered / bulleted lists (w:numPr)
    doc.add_paragraph("列表项一", style="List Number")
    doc.add_paragraph("列表项二", style="List Number")
    doc.add_paragraph("项目符号项", style="List Bullet")

    # Nested table: another table inside a cell
    outer = doc.add_table(rows=1, cols=2)
    outer.cell(0, 0).text = "外左"
    inner = outer.cell(0, 1).add_table(rows=1, cols=2)
    inner.cell(0, 0).text = "内左"
    inner.cell(0, 1).text = "内右"

    # Special characters
    doc.add_paragraph("特殊字符 | * ` [ ] < > &")

    doc.save(str(path))


def gen_messy_pdf(path):
    import pymupdf

    doc = pymupdf.open()

    cn = "零一二三四五六七八九"

    def cn_num(n):
        if n == 10:
            return "十"
        if n < 10:
            return cn[n]
        if n < 20:
            return "十" + cn[n - 10]
        if n % 10 == 0:
            return cn[n // 10] + "十"
        return cn[n // 10] + "十" + cn[n % 10]

    chapters = ["第一章 概述", "第二章 背景", "第三章 方法",
                "第四章 实验", "第五章 结果", "第六章 结论"]
    topics = ["概述", "背景", "方法", "实验", "结果", "结论"]

    for i, chapter in enumerate(chapters):
        page = doc.new_page()
        # Uniform header: fixed book title + page number (should be filtered by the page pattern after cross-page number normalization)
        page.insert_text((72, 40), f"测试文档 · 第 {i + 1} 页",
                         fontname="china-s", fontsize=9)
        # Heading: far enough from the header, forms its own block, recognized normally
        page.insert_text((72, 100), chapter, fontname="china-s", fontsize=14)

        # Fill the first 5 pages, leave whitespace at the end of the last page
        rows = 5 if i == len(chapters) - 1 else 30
        for r in range(rows):
            y = 130 + r * 20
            if i == 0 and r < 2:
                left = ("1) 第一个要点", "（一）子要点")[r]
            else:
                left = f"{topics[i]}部分左栏正文第{cn_num(r + 1)}段"
            page.insert_text((72, y), left, fontname="china-s", fontsize=10)

            if i == 0 and r < 2:
                right = ("Right column text", "second right line")[r]
            else:
                right = f"{topics[i]}部分右栏正文第{cn_num(r + 1)}段"
            page.insert_text((330, y), right, fontname="china-s", fontsize=10)

    doc.save(str(path))
    doc.close()


def gen_messy_xlsx(path):
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.merge_cells("A1:B1")
    ws["A1"] = "合并表头"
    ws["A2"] = "a|b"
    ws["B2"] = "x\ny"
    ws["A3"] = "00123"  # Leading zero
    ws["B3"] = "超长文本" * 50
    ws["A4"] = "=SUM(1,2)"  # Formula
    wb.save(str(path))


def gen_messy_txt(path):
    path.write_text(
        "    第一章 总则\n"
        "一、基本原则\n"
        "（一）第一点\n"
        "1) 第二点\n"
        "第1节 附则\n"
        "\n"
        "    第二章 分则\n"
        "2) 某条款\n"
        "正文内容缩进两格，无空行分隔。\n",
        encoding="utf-8",
    )


def main():
    out = EXAMPLES / "samples" / "synthetic"
    out.mkdir(parents=True, exist_ok=True)
    gen_messy_docx(out / "messy.docx")
    gen_messy_pdf(out / "messy.pdf")
    gen_messy_xlsx(out / "messy.xlsx")
    gen_messy_txt(out / "messy.txt")
    print("Generated ->", out)


if __name__ == "__main__":
    main()