#!/usr/bin/env python3
"""生成不规范（corner case 倾向）的测试样例到 examples/samples/synthetic/。

刻意构造的 corner case：
  docx: 无 Heading 样式的手工编号标题、自动编号/项目符号列表、嵌套表格、特殊字符
  pdf : 双栏、中文标题、编号混用（1)/（一）/第1节）、每页不同页眉
  xlsx: 合并单元格、公式、前导零、竖线/换行、超长文本
  txt : 无空行段落、缩进、编号混用

用法:
  cd <项目根目录>
  .venv/bin/python examples/gen_messy_samples.py
"""
from pathlib import Path

EXAMPLES = Path(__file__).resolve().parent


def gen_messy_docx(path):
    from docx import Document

    doc = Document()
    # 无 Heading 样式：加粗 + 中文编号，仅靠编号推断识别标题
    p = doc.add_paragraph()
    r = p.add_run("第一章 总则")
    r.bold = True
    doc.add_paragraph("第一条 目的")
    doc.add_paragraph("正文内容，未使用任何内置标题样式。")

    # 自动编号 / 项目符号列表（w:numPr）
    doc.add_paragraph("列表项一", style="List Number")
    doc.add_paragraph("列表项二", style="List Number")
    doc.add_paragraph("项目符号项", style="List Bullet")

    # 嵌套表格：单元格内再放一个表格
    outer = doc.add_table(rows=1, cols=2)
    outer.cell(0, 0).text = "外左"
    inner = outer.cell(0, 1).add_table(rows=1, cols=2)
    inner.cell(0, 0).text = "内左"
    inner.cell(0, 1).text = "内右"

    # 特殊字符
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
        # 统一页眉：固定书名 + 页码（跨页数字归一化后应被 page 模式过滤）
        page.insert_text((72, 40), f"测试文档 · 第 {i + 1} 页",
                         fontname="china-s", fontsize=9)
        # 标题：离页眉足够远，独立成 block，正常识别
        page.insert_text((72, 100), chapter, fontname="china-s", fontsize=14)

        # 前 5 页填满，最后一页结尾留白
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
    ws["A3"] = "00123"  # 前导零
    ws["B3"] = "超长文本" * 50
    ws["A4"] = "=SUM(1,2)"  # 公式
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
    print("生成完毕 ->", out)


if __name__ == "__main__":
    main()