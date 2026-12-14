"""allmarkdown regression tests (pytest).

Three layers of coverage:
  1. Unit layer: common numbering signature / heading levels / table escaping, pdf rich-text merging
  2. Generation layer: generate minimal docx / xlsx / xls / pdf / txt samples on the fly and verify conversion output
  3. Corner-case layer: examples dirty samples (non-standard documents, corner-case leaning)

Usage:
  cd <project root>
  pip install -e ".[test]"
  pytest
"""
from pathlib import Path

import pytest

from allmarkdown.common import _build_heading_levels, _numbering_signature, _table_to_md
from allmarkdown.core import convert_to_md
from allmarkdown.formats.pdf import (
    _expand_stacked_rows, _format_words, _is_numeric_cell, _numeric_column_anchors,
    _region_is_figure,
)

ROOT = Path(__file__).resolve().parent.parent


def convert_text(path):
    return convert_to_md(path)[1]


def W(x0, y0, x1, y1, text, block=0, line=0, word=0):
    return (x0, y0, x1, y1, text, block, line, word)


# --------------------------------------------------------------------------
# Unit layer
# --------------------------------------------------------------------------
def test_numbering_signature():
    assert _numbering_signature("第一条 总则") == "struct:条"
    assert _numbering_signature("Article 3") == "struct:article"
    assert _numbering_signature("1.1 概述") == "num:1:dot"
    assert _numbering_signature("一、背景") == "enum:cjk"
    assert _numbering_signature("（1）要求") == "enum:arab_paren"
    assert _numbering_signature("1、概述") == "num:0:dun"
    assert _numbering_signature("4.5.2016") is None
    assert _numbering_signature("2024 年") is None
    assert _numbering_signature("3 个方面") is None
    assert _numbering_signature("这是一段普通文本") is None


def test_build_heading_levels():
    lv = _build_heading_levels([
        ("第一章 总则", "struct:章", None),
        ("第一条 目的", "struct:条", None),
        ("第二章 分则", "struct:章", None),
        ("第二条 内容", "struct:条", None),
    ])
    assert lv == [1, 2, 1, 2]

    lv = _build_heading_levels([
        ("1 总则", "num:0:space", None),
        ("1.1 概述", "num:1:dot", None),
        ("1.1.1 细节", "num:2:dot", None),
    ])
    assert lv == [1, 2, 3]


def test_table_to_md():
    md = _table_to_md([["名称", "值"], ["a|b", "x\ny"]])
    assert md == "| 名称 | 值 |\n| --- | --- |\n| a\\|b | x<br>y |"


def test_format_words():
    words = [W(0, 0, 10, 10, "This"), W(12, 0, 22, 10, "is"), W(24, 0, 34, 10, "bold")]
    spans = [(0, 0, 34, 10, True, False)]
    assert _format_words(words, spans) == "**This is bold**"

    words = [W(0, 0, 10, 10, "This"), W(12, 0, 22, 10, "is"), W(24, 0, 40, 10, "italic")]
    spans = [(0, 0, 40, 10, False, True)]
    assert _format_words(words, spans) == "*This is italic*"

    words = [W(0, 0, 10, 10, "Bold"), W(12, 0, 22, 10, "Italic")]
    spans = [(0, 0, 22, 10, True, True)]
    assert _format_words(words, spans) == "***Bold Italic***"

    words = [W(0, 0, 10, 10, "Bold"), W(12, 0, 22, 10, "word"),
             W(24, 0, 34, 10, "italic"), W(36, 0, 46, 10, "word")]
    spans = [(0, 0, 22, 10, True, False), (24, 0, 46, 10, False, True)]
    assert _format_words(words, spans) == "**Bold word** *italic word*"

    words = [W(0, 0, 10, 10, "Normal"), W(12, 0, 22, 10, "text")]
    assert _format_words(words, []) == "Normal text"

    words = [W(0, 0, 10, 10, "A"), W(12, 0, 22, 10, "B"), W(24, 0, 34, 10, "C")]
    assert _format_words(words, []) == "A B C"

    words = [W(0, 0, 10, 10, "bold"), W(12, 0, 22, 10, "normal"), W(24, 0, 34, 10, "bold")]
    spans = [(0, 0, 10, 10, True, False), (24, 0, 34, 10, True, False)]
    assert _format_words(words, spans) == "**bold** normal **bold**"


def test_expand_stacked_rows():
    header = ["Bracket", "2024", "2025"]
    # a rule band holding three stacked numeric records expands into three rows
    stacked = ["$0 - 9,999\n$10,000 - 19,999\n$20,000 - 29,999",
               "$0\n0\n780", "$240\n870\n1,020"]
    assert _expand_stacked_rows([header, stacked]) == [
        header,
        ["$0 - 9,999", "$0", "$240"],
        ["$10,000 - 19,999", "0", "870"],
        ["$20,000 - 29,999", "780", "1,020"],
    ]

    # a column-label row whose first segment is not a number stays one row
    labels = ["", "$0 -\n9,999", "$10,000 -\n19,999"]
    assert _expand_stacked_rows([header, labels]) == [header, labels]

    # wrapped prose in a single column is not a stack of records
    prose = ["a long label that wraps\nacross two lines", "plain", "text"]
    assert _expand_stacked_rows([header, prose]) == [header, prose]

    # the header row itself is never split
    assert _expand_stacked_rows([stacked]) == [stacked]


def test_numeric_column_anchors_right_aligned():
    # right edges are stable while left edges shift with the number of digits
    nums = [("1", 90, 100), ("2", 140, 150),
            ("10", 80, 100), ("20", 130, 150),
            ("100", 70, 100), ("300", 120, 150),
            ("7", 85, 100), ("40", 125, 150),
            ("55", 75, 100), ("600", 105, 150)]
    lines = [[W(0, i * 10, 10, i * 10 + 10, "row"),
              W(x0, i * 10, x1, i * 10 + 10, text)]
             for i, (text, x0, x1) in enumerate(nums)]
    axis, cols = _numeric_column_anchors(lines, len(lines))
    assert axis == 2
    assert len(cols) == 2


def test_is_numeric_cell_formats():
    for ok in ("182", "1,234.56", "$182.4", "$ 1,234", "-$5", "($1,234)",
               "(1,234)", "12%", "1,234*"):
        assert _is_numeric_cell(ok), ok
    for bad in ("N/A", "$0 -", "-", "see note", "1 2 3"):
        assert not _is_numeric_cell(bad), bad


def _pt(x, y):
    return type("P", (), {"x": x, "y": y})()


def _draw(rect, *items):
    return {"rect": rect, "items": list(items)}


def test_region_is_figure_uses_ink_scale():
    bbox = (0, 0, 100, 100)
    # checkmark-sized glyphs inside cells are too small relative to the region to be a figure
    tiny = [_draw((10, 10, 14, 12), ("l", _pt(10, 10), _pt(12, 11)),
                  ("l", _pt(12, 11), _pt(14, 10))) for _ in range(4)]
    assert not _region_is_figure(tiny, bbox)
    # one curve spanning the region is a plot
    assert _region_is_figure([_draw((5, 5, 95, 95), ("c", _pt(5, 50), _pt(30, 5), _pt(60, 95), _pt(95, 50)))], bbox)
    # three large drawings are enough even without a single dominant one
    big3 = [_draw((5, 5, 45, 45), ("c", _pt(5, 5), _pt(20, 10), _pt(30, 40), _pt(45, 45))),
            _draw((50, 5, 95, 45), ("c", _pt(50, 5), _pt(65, 10), _pt(80, 40), _pt(95, 45))),
            _draw((5, 50, 45, 95), ("c", _pt(5, 50), _pt(20, 55), _pt(30, 90), _pt(45, 95)))]
    assert _region_is_figure(big3, bbox)
    # a single diagonal header line stays a table
    assert not _region_is_figure([_draw((0, 0, 100, 10), ("l", _pt(0, 0), _pt(100, 10)))], bbox)


# --------------------------------------------------------------------------
# Generation layer: docx
# --------------------------------------------------------------------------
def test_docx_rich_text(tmp_path):
    pytest.importorskip("docx")
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE
    from docx.oxml.ns import qn

    doc = Document()
    p = doc.add_paragraph()
    p.add_run("加粗文本").bold = True
    p = doc.add_paragraph()
    p.add_run("斜体文本").italic = True
    p = doc.add_paragraph()
    r = p.add_run("粗斜文本")
    r.bold = True
    r.italic = True
    p = doc.add_paragraph()
    r = p.add_run("代码文本")
    r._element.get_or_add_rPr().get_or_add_rStyle().set(qn("w:val"), "VerbatimChar")
    p = doc.add_paragraph()
    p.add_run("前文")
    r_id = p.part.relate_to(
        "https://example.com", RELATIONSHIP_TYPE.HYPERLINK, is_external=True
    )
    hl = p._p.makeelement(qn("w:hyperlink"), {qn("r:id"): r_id})
    r_el = hl.makeelement(qn("w:r"), {})
    t_el = r_el.makeelement(qn("w:t"), {})
    t_el.text = "链接文字"
    r_el.append(t_el)
    hl.append(r_el)
    p._p.append(hl)
    fmt_docx = tmp_path / "fmt.docx"
    doc.save(str(fmt_docx))

    md = convert_text(fmt_docx)
    assert "**加粗文本**" in md
    assert "*斜体文本*" in md
    assert "***粗斜文本***" in md
    assert "`代码文本`" in md
    assert "链接文字" in md
    assert "[链接文字](https://example.com)" in md


def test_docx_headings(tmp_path):
    pytest.importorskip("docx")
    from docx import Document

    doc = Document()
    doc.add_heading("一级标题", level=1)
    doc.add_heading("二级标题", level=2)
    doc.add_heading("三级标题", level=3)
    doc.add_paragraph("正文内容")
    h_docx = tmp_path / "heading.docx"
    doc.save(str(h_docx))

    md = convert_text(h_docx)
    lines = md.splitlines()
    assert "## 一级标题" in lines
    assert "### 二级标题" in lines
    assert "#### 三级标题" in lines
    assert "正文内容" in lines


def test_docx_table_escape(tmp_path):
    pytest.importorskip("docx")
    from docx import Document

    doc = Document()
    tbl = doc.add_table(rows=1, cols=2)
    tbl.cell(0, 0).text = "a|b"
    tbl.cell(0, 1).text = "x\ny"
    esc_docx = tmp_path / "escape.docx"
    doc.save(str(esc_docx))

    md = convert_text(esc_docx)
    assert "| a\\|b | x<br>y |" in md
    assert "x<br>y" in md


def test_docx_merged_cells(tmp_path):
    pytest.importorskip("docx")
    from docx import Document

    vdoc = Document()
    vt = vdoc.add_table(rows=2, cols=2)
    vt.cell(0, 0).text = "合并"
    vt.cell(0, 1).text = "B"
    vt.cell(1, 1).text = "D"
    vt.cell(0, 0).merge(vt.cell(1, 0))
    vmerge = tmp_path / "vmerge.docx"
    vdoc.save(str(vmerge))

    hdoc = Document()
    ht = hdoc.add_table(rows=1, cols=2)
    ht.cell(0, 0).text = "水平"
    ht.cell(0, 0).merge(ht.cell(0, 1))
    hmerge = tmp_path / "hmerge.docx"
    hdoc.save(str(hmerge))

    for mode in ("v", "both"):
        md = convert_to_md(vmerge, fill_merged_cells=mode)[1]
        assert "| 合并 | D |" in md
    for mode in ("none", "h"):
        md = convert_to_md(vmerge, fill_merged_cells=mode)[1]
        assert "|  | D |" in md
    md = convert_to_md(vmerge, fill_merged_cells="v")[1]
    assert "| 合并 | B |" in md

    for mode in ("h", "both"):
        md = convert_to_md(hmerge, fill_merged_cells=mode)[1]
        assert "| 水平 | 水平 |" in md
    for mode in ("none", "v"):
        md = convert_to_md(hmerge, fill_merged_cells=mode)[1]
        assert "| 水平 |  |" in md


# --------------------------------------------------------------------------
# Generation layer: xlsx / xls
# --------------------------------------------------------------------------
def test_xlsx(tmp_path):
    pytest.importorskip("openpyxl")
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "数据"
    ws.append(["名称", "值"])
    ws.append(["a|b", "x\ny"])
    ws.append(["仅左", None])
    ws.append([None, None])
    ws2 = wb.create_sheet("第二表")
    ws2.append(["列1", "列2"])
    ws2.append(["1", "2"])
    xlsx = tmp_path / "multi.xlsx"
    wb.save(str(xlsx))

    md = convert_text(xlsx)
    assert "## 数据" in md
    assert "| --- | --- |" in md
    assert "| a\\|b | x<br>y |" in md
    assert "| 仅左 |  |" in md
    assert "|  |  |" not in md
    assert "## 第二表" in md


def test_xls(tmp_path):
    pytest.importorskip("xlwt")
    import xlwt

    wb = xlwt.Workbook()
    ws = wb.add_sheet("数据")
    ws.write(0, 0, "名称")
    ws.write(0, 1, "值")
    ws.write(1, 0, "a|b")
    ws.write(1, 1, "x\ny")
    xls = tmp_path / "multi.xls"
    wb.save(str(xls))

    md = convert_text(xls)
    assert "| a\\|b | x<br>y |" in md


# --------------------------------------------------------------------------
# Generation layer: pdf / txt
# --------------------------------------------------------------------------
def test_pdf_rich_text(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Normal text here", fontsize=12)
    page.insert_text((72, 100), "This is bold text", fontname="hebo", fontsize=12)
    page.insert_text((72, 128), "This is italic text", fontname="heit", fontsize=12)
    page.insert_text((72, 156), "This is bold italic text", fontname="hebi", fontsize=12)
    pdf = tmp_path / "fmt.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    lines = [line.strip() for line in md.splitlines() if line.strip()]
    assert "Normal text here" in lines
    assert "**This is bold text**" in lines
    assert "*This is italic text*" in lines
    assert "***This is bold italic text***" in lines


def test_txt_headings(tmp_path):
    txt = tmp_path / "doc.txt"
    txt.write_text("第一章 总则\n\n第一条 目的\n\n正文内容\n\n第二章 分则\n\n第二条 内容\n",
                   encoding="utf-8")
    md = convert_text(txt)
    lines = md.splitlines()
    assert "## 第一章 总则" in lines
    assert "### 第一条 目的" in lines
    assert "正文内容" in lines


# --------------------------------------------------------------------------
# Corner-case layer: examples dirty samples
# --------------------------------------------------------------------------
def test_corner_txt():
    md = convert_text(ROOT / "examples" / "samples" / "synthetic" / "messy.txt")
    assert "## 第一章 总则" in md
    assert "## 第二章 分则" in md
    assert all(s in md for s in ("一、基本原则", "第1节 附则"))


def test_corner_docx():
    md = convert_text(ROOT / "examples" / "samples" / "synthetic" / "messy.docx")
    assert "## **第一章 总则**" in md
    assert "### 第一条 目的" in md
    assert "1. 列表项一" in md and "2. 列表项二" in md
    assert "- 项目符号项" in md
    assert all(s in md for s in ("外左", "内左", "内右"))


def test_corner_pdf():
    md = convert_text(ROOT / "examples" / "samples" / "synthetic" / "messy.pdf")
    assert "## 第二章 背景" in md
    assert "测试文档" not in md
    assert "Right column text" in md and "second right line" in md
    assert all(s in md for s in ("第一个要点", "（一）子要点"))


def test_corner_xlsx():
    md = convert_text(ROOT / "examples" / "samples" / "synthetic" / "messy.xlsx")
    assert "## 数据" in md
    assert "| 合并表头 |  |" in md
    assert "| a\\|b | x<br>y |" in md
    assert "00123" in md
    assert "超长文本" in md