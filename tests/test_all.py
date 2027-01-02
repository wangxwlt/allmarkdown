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
    _clean_table_rows, _expand_stacked_rows, _flatten_subheaders, _format_words,
    _is_numeric_cell, _numeric_column_anchors, _region_is_figure, _render_rows_as_tables,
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


def test_pdf_ruleless_table(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    rows = [
        ("Item", "Owner", "Status"),
        ("Alpha", "Team A", "Open"),
        ("Beta", "Team B", "Closed"),
        ("Gamma", "Team C", "Open"),
    ]
    for ri, row in enumerate(rows):
        y = 72 + ri * 18
        for x, text in zip((72, 190, 310), row):
            page.insert_text((x, y), text, fontsize=11)
    pdf = tmp_path / "ruleless.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| Item | Owner | Status |" in md
    assert "| --- | --- | --- |" in md
    assert "| Alpha | Team A | Open |" in md
    assert "| Beta | Team B | Closed |" in md


def test_pdf_ruleless_table_right_aligned_numbers(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    headers = ("Revenue", "2024", "2025")
    for x, text in zip((72, 200, 300), headers):
        page.insert_text((x, 72), text, fontsize=11)
    data = [
        ("Licensing", "1,000", "1,250"),
        ("Services", "200", "2,400"),
        ("Other", "35", "40"),
    ]
    for ri, (label, a, b) in enumerate(data, start=1):
        y = 72 + ri * 18
        page.insert_text((72, y), label, fontsize=11)
        for text, right_x in ((a, 260), (b, 360)):
            w = pymupdf.get_text_length(text, fontname="helv", fontsize=11)
            page.insert_text((right_x - w, y), text, fontsize=11)
    pdf = tmp_path / "ruleless_numbers.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| Revenue | 2024 | 2025 |" in md
    assert "| Licensing | 1,000 | 1,250 |" in md
    assert "| Services | 200 | 2,400 |" in md


def test_pdf_mixed_bordered_and_ruleless_tables(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    # Bordered table at the top.
    xs = (72, 180, 300, 400)
    ys = (60, 84, 108)
    for y in ys:
        page.draw_line((xs[0], y), (xs[-1], y), width=1)
    for x in xs:
        page.draw_line((x, ys[0]), (x, ys[-1]), width=1)
    for ri in range(2):
        for ci, text in enumerate(("Code", "Name", "Qty") if ri == 0 else ("A1", "Widget", "4")):
            page.insert_text((xs[ci] + 4, ys[ri] + 16), text, fontsize=11)
    # Ruleless table lower on the same page.
    rows = [
        ("Region", "Q1", "Q2"),
        ("North", "10", "12"),
        ("South", "7", "9"),
        ("West", "5", "8"),
    ]
    for ri, row in enumerate(rows):
        y = 180 + ri * 18
        for x, text in zip((72, 220, 330), row):
            page.insert_text((x, y), text, fontsize=11)
    pdf = tmp_path / "mixed_tables.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| Code | Name | Qty |" in md
    assert "| A1 | Widget | 4 |" in md
    assert "| Region | Q1 | Q2 |" in md
    assert "| North | 10 | 12 |" in md


def test_pdf_two_column_prose_is_not_a_table(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    left = [
        "This is a long paragraph in the left column of a paper.",
        "It continues with more prose text that should stay body",
        "text and must not be mistaken for a borderless table by",
        "the layout heuristics used for PDF conversion.",
    ]
    right = [
        "This is a long paragraph in the right column of a paper.",
        "It also continues with ordinary prose that should not be",
        "split into table cells even though the two columns have",
        "stable left edges across several consecutive lines.",
    ]
    for ri, (left_line, right_line) in enumerate(zip(left, right)):
        y = 72 + ri * 16
        page.insert_text((72, y), left_line, fontsize=10)
        page.insert_text((320, y), right_line, fontsize=10)
    pdf = tmp_path / "two_column_prose.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| ---" not in md
    assert "long paragraph" in md


def test_pdf_ruleless_table_beside_two_column_prose(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    rows = [
        ("Metric", "Base", "Ours"),
        ("Score", "81.2", "86.4"),
        ("Recall", "74.0", "79.5"),
        ("Latency", "12", "15"),
    ]
    for ri, row in enumerate(rows):
        y = 100 + ri * 18
        for x, text in zip((50, 110, 180), row):
            page.insert_text((x, y), text, fontsize=10)
    prose = [
        "This right column contains ordinary body text that should",
        "continue as running prose across several lines rather than",
        "being merged into the adjacent table or treated as a table",
        "of its own merely because both columns have stable edges.",
    ]
    for ri in range(10):
        y = 80 + ri * 14
        page.insert_text((320, y), prose[ri % len(prose)], fontsize=9)
    pdf = tmp_path / "table_beside_prose.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| Metric | Base | Ours |" in md
    assert "| Score | 81.2 | 86.4 |" in md
    assert "ordinary body text" in md


def test_pdf_ruleless_full_width_table_on_two_column_page(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    prose = [
        "This column contains ordinary prose text that should remain body text",
        "and should not be mistaken for a table merely due to alignment.",
        "Another line of running prose continues the paragraph on this page.",
    ]
    for ri in range(14):
        y = 70 + ri * 13
        page.insert_text((55, y), prose[ri % 3], fontsize=8)
        page.insert_text((320, y), prose[(ri + 1) % 3], fontsize=8)
    rows = [
        ("Model", "MNLI", "QQP", "SST-2"),
        ("Base", "80.1", "88.2", "91.0"),
        ("Ours", "84.6", "89.5", "93.2"),
        ("Ensemble", "86.0", "90.1", "94.0"),
    ]
    for ri, row in enumerate(rows):
        y = 320 + ri * 18
        for x, text in zip((55, 200, 350, 470), row):
            page.insert_text((x, y), text, fontsize=10)
    pdf = tmp_path / "full_width_table.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| Model | MNLI | QQP | SST-2 |" in md
    assert "| Ensemble | 86.0 | 90.1 | 94.0 |" in md


def test_pdf_figure_labels_are_not_ruleless_table(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    page.draw_line((50, 90), (420, 300), width=1)
    rows = [("50", "50"), ("40", "40"), ("30", "30"), ("20", "20")]
    for ri, (left, right) in enumerate(rows):
        y = 120 + ri * 20
        page.insert_text((120, y), left, fontsize=10)
        page.insert_text((320, y), right, fontsize=10)
    pdf = tmp_path / "figure_labels.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| ---" not in md


def test_flatten_subheaders_multilevel_and_sparse():
    # Parent header spanning two columns followed by a sub-header row.
    rows = [
        ["Model", "BLEU", "", "Training Cost", ""],
        ["", "EN-DE", "EN-FR", "EN-DE", "EN-FR"],
        ["ByteNet", "23.75", "24.2", "1.0", "1.2"],
    ]
    assert _flatten_subheaders(rows) == [
        ["Model", "BLEU-EN-DE", "BLEU-EN-FR", "Training Cost-EN-DE", "Training Cost-EN-FR"],
        ["ByteNet", "23.75", "24.2", "1.0", "1.2"],
    ]
    # A sparse sub-header under a merged parent in the middle of a wide table.
    sparse = [
        ["Shareholder", "Pledge Status", "", "Note"],
        ["", "Status", "Count", ""],
        ["A", "Pledged", "100", "ok"],
    ]
    assert _flatten_subheaders(sparse) == [
        ["Shareholder", "Pledge Status-Status", "Pledge Status-Count", "Note"],
        ["A", "Pledged", "100", "ok"],
    ]
    # Ordinary all-text data rows are not folded into the header.
    plain = [["Name", "City", "Status"], ["Alice", "Paris", "Ok"]]
    assert _flatten_subheaders(plain) == plain
    # Data rows below the leading header block are never folded, even when an empty cell is
    # followed by a text row that fills the gap.
    data = [
        ["Name", "Code", "Value"],
        ["Alice", "A1", "10"],
        ["Bob", "", "thirty"],
        ["", "X9", "forty"],
    ]
    assert _flatten_subheaders(data) == data
    # A fully populated next row is a separate row/table header, not a sub-header fill.
    separate_rows = [
        ["Step 5: Sign Here", "Under penalties of perjury ...", "", ""],
        ["Employers Only", "Employer's name", "First date", "EIN"],
    ]
    assert _flatten_subheaders(separate_rows) == separate_rows
    # One spanning parent label covering most of a wide table is not repeated into every column.
    wide_parent = [
        ["Age group", "Long merged heading\nwith several lines", "", "", "", "", "", ""],
        ["", "", "Under 15", "15-64", "70+", "75+", "80+", "85+"],
    ]
    assert _flatten_subheaders(wide_parent) == wide_parent


def test_merged_cells_do_not_duplicate_or_add_columns():
    # A merged cell is emitted twice by find_tables (outer span + covered inner cell) and can also
    # sit on an outer border that includes a narrow spacer column. Both forms must align to the same
    # column center without duplicating text or creating phantom empty columns.
    header = [
        (10, 15, ""), (15, 90, "Name"), (90, 95, ""),
        (95, 180, "Value"), (180, 185, ""),
    ]
    row_dup = [
        (10, 95, "Alpha"), (15, 90, "Alpha"), None,
        (95, 185, "42"), None,
    ]
    row_outer = [
        (10, 95, "Beta"), None, None,
        (95, 185, "7"), None,
    ]
    tables = _render_rows_as_tables(
        [header, row_dup, row_outer], (10, 10, 185, 100), [], []
    )
    assert len(tables) == 1
    assert tables[0]["md"] == (
        "| Name | Value |\n"
        "| --- | --- |\n"
        "| Alpha | 42 |\n"
        "| Beta | 7 |"
    )


def test_sparse_rows_attach_to_table_grid_and_keep_distinct_tables():
    # A form-like region where most cells span several columns must stay attached to the multi-column
    # header grid instead of becoming a header-only table plus a dropped sparse segment.
    header = [
        (35.8, 93.6, "Step 1"), (93.6, 273.6, "(a) First name"),
        (273.6, 475.2, "Last name"), (475.2, 576.2, "(b) SSN"),
    ]
    sparse = [
        [None, (93.6, 475.2, "Address"), None, (475.2, 576.2, "Match?")],
        [None, (93.6, 475.2, "City or town"), None, None],
        [None, (93.6, 576.2, "(c) Filing status"), None, None],
    ]
    tables = _render_rows_as_tables([header] + sparse, (35, 50, 576, 200), [], [])
    assert len(tables) == 1
    for text in ("Address", "City or town", "Filing status"):
        assert text in tables[0]["md"]

    # A three-column title grid followed by a four-column form grid is two distinct tables.
    title = [
        (35.8, 115.2, "Form W-4"), None, (115.2, 496.8, "Employee withholding"),
        None, None, (496.8, 576.2, "OMB"),
    ]
    year = [None, None, None, None, None, (496.8, 576.2, "2024")]
    step = [
        (35.8, 93.6, "Step 1"), (93.6, 273.6, "(a) First name"), None,
        (273.6, 475.2, "Last name"), (475.2, 576.2, "(b) SSN"), None,
    ]
    tables = _render_rows_as_tables(
        [title, year, step] + sparse, (35, 35, 576, 220), [], []
    )
    assert len(tables) == 2
    assert "2024" in tables[0]["md"]
    assert "Step 1" in tables[1]["md"] and "Address" in tables[1]["md"]


@pytest.mark.parametrize("reprint_header", [False, True])
def test_pdf_table_continues_across_pages(tmp_path, reprint_header):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page1 = doc.new_page()
    for ri, row in enumerate([
        ("Name", "Value", "Note"),
        ("Alpha", "10", "ok"),
        ("Beta", "20", "ok"),
    ]):
        y = 660 + ri * 20
        for x, text in zip((72, 220, 340), row):
            page1.insert_text((x, y), text, fontsize=11)
    page2 = doc.new_page()
    rows = [("Gamma", "30", "ok"), ("Delta", "40", "ok"), ("Epsilon", "50", "ok")]
    if reprint_header:
        rows = [("Name", "Value", "Note")] + rows
    for ri, row in enumerate(rows):
        y = 80 + ri * 20
        for x, text in zip((72, 220, 340), row):
            page2.insert_text((x, y), text, fontsize=11)
    pdf = tmp_path / "continued.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert md.count("| Name | Value | Note |") == 1
    assert md.count("| --- | --- | --- |") == 1
    expected = (
        "| Name | Value | Note |\n"
        "| --- | --- | --- |\n"
        "| Alpha | 10 | ok |\n"
        "| Beta | 20 | ok |\n"
        "| Gamma | 30 | ok |\n"
        "| Delta | 40 | ok |\n"
        "| Epsilon | 50 | ok |"
    )
    assert expected in md


def test_pdf_justified_prose_is_not_a_table(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    text = ("Benchmark leaderboards publish aggregate scores obtained from evaluation "
            "servers worldwide and maintain detailed documentation online.")
    page.insert_textbox(
        pymupdf.Rect(300, 80, 470, 260), text, fontsize=10,
        align=pymupdf.TEXT_ALIGN_JUSTIFY,
    )
    pdf = tmp_path / "justified.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| --- |" not in md


def test_pdf_table_with_spanning_header_is_kept(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "System", fontsize=11)
    # Header spanning both numeric columns: its text reaches across the first numeric anchor.
    header = "Development Test"
    w = pymupdf.get_text_length(header, fontname="helv", fontsize=11)
    page.insert_text((380 - w, 72), header, fontsize=11)
    for ri, (name, dev, test) in enumerate([
        ("ESIM+GloVe", "51.9", "52.7"),
        ("ESIM+ELMo", "59.1", "59.2"),
        ("OpenAI GPT", "-", "78.0"),
    ], start=1):
        y = 72 + ri * 18
        page.insert_text((72, y), name, fontsize=11)
        for value, right in ((dev, 330), (test, 380)):
            vw = pymupdf.get_text_length(value, fontname="helv", fontsize=11)
            page.insert_text((right - vw, y), value, fontsize=11)
    pdf = tmp_path / "spanning_header.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| ESIM+GloVe | 51.9 | 52.7 |" in md
    assert "| ESIM+ELMo | 59.1 | 59.2 |" in md
    assert "| OpenAI GPT | - | 78.0 |" in md


def test_pdf_slide_background_image_keeps_table(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    # Full-page backdrop image under the slide content.
    pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 20, 20), False)
    pix.clear_with(240)
    page.insert_image(page.rect, pixmap=pix)
    xs, ys = (72, 180, 300, 400), (60, 84, 108, 132, 156)
    for y in ys:
        page.draw_line((xs[0], y), (xs[-1], y), width=1)
    for x in xs:
        page.draw_line((x, ys[0]), (x, ys[-1]), width=1)
    for ri, row in enumerate([
        ("Code", "Name", "Qty"), ("A1", "Widget", "4"),
        ("B2", "Gadget", "7"), ("C3", "Thing", "9"),
    ]):
        for ci, text in enumerate(row):
            page.insert_text((xs[ci] + 4, ys[ri] + 16), text, fontsize=11)
    pdf = tmp_path / "slide_background.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert "| Code | Name | Qty |" in md
    assert "| A1 | Widget | 4 |" in md


def test_pdf_mixed_full_width_header_then_two_columns(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text(
        (42, 50),
        "Annual Estimated Tax Worksheet for All Filers and Household Employers",
        fontsize=11,
    )
    left = [
        "Left column starts with a unique sentence.",
        "Left column second line continues here.",
        "Left column third line finishes the block.",
        "Left column fourth line closes this paragraph.",
    ]
    right = [
        "Right column starts with another sentence.",
        "Right column second line continues here.",
        "Right column third line finishes the block.",
        "Right column fourth line closes this paragraph.",
    ]
    for ri, (left_line, right_line) in enumerate(zip(left, right)):
        y = 100 + ri * 16
        page.insert_text((42, y), left_line, fontsize=10)
        page.insert_text((320, y), right_line, fontsize=10)
    pdf = tmp_path / "mixed_header_columns.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert md.index("Left column fourth") < md.index("Right column starts")


def test_pdf_three_column_reading_order(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    columns = [
        ["First column first line.", "First column second line.",
         "First column third line.", "First column final line."],
        ["Middle column first line.", "Middle column second line.",
         "Middle column third line.", "Middle column final line."],
        ["Right column first line.", "Right column second line.",
         "Right column third line.", "Right column final line."],
    ]
    for ci, lines in enumerate(columns):
        x = 40 + ci * 190
        for ri, line in enumerate(lines):
            page.insert_text((x, 100 + ri * 16), line, fontsize=9)
    pdf = tmp_path / "three_columns.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    assert md.index("First column final") < md.index("Middle column first")
    assert md.index("Middle column final") < md.index("Right column first")


def test_pdf_leader_dots_keep_right_reference_on_line(tmp_path):
    pytest.importorskip("pymupdf")
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    rows = [
        ("1", "Adjusted gross income you expect in 2024", "1"),
        ("2a", "Deductions claimed on this worksheet", "2a"),
        ("3", "Subtract the deduction from line one", "3"),
    ]
    for ri, (label, text, ref) in enumerate(rows):
        y = 100 + ri * 16
        page.insert_text((45, y), label, fontsize=10)
        page.insert_text((70, y), text, fontsize=10)
        for di in range(8):
            page.insert_text((330 + di * 12, y), ".", fontsize=10)
        page.insert_text((500, y), ref, fontsize=10)
    pdf = tmp_path / "leader_dots.pdf"
    doc.save(str(pdf))
    doc.close()

    md = convert_text(pdf)
    lines = [line.strip() for line in md.splitlines() if line.strip()]
    first = next(line for line in lines if "Adjusted gross income" in line)
    assert first.startswith("1 Adjusted gross income") and first.endswith(" 1")
    assert any("Deductions claimed" in line and line.endswith(" 2a") for line in lines)


def test_clean_table_rows_keeps_form_ellipsis_and_strips_leaders():
    # A form label ending in an ellipsis placeholder has no leader cells around it: keep it.
    form = [["IF the entity on line 1 is a(n) . . .", "Answer"]]
    assert _clean_table_rows(form) == form
    # Dot-only cells mark a leader table, so the leader tail after the label is stripped.
    leaders = [["White . . .", ".", ". 84,955"]]
    assert _clean_table_rows(leaders) == [["White", ".", ". 84,955"]]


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