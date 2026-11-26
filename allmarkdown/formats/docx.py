"""docx 转换：python-docx 纯 Python 解析，保留标题层级、自动编号与表格。"""

import re
from pathlib import Path

from ..common import (
    _build_doc_title, _build_heading_levels, _norm_heading, _numbering_signature,
    _strip_toc_page, _table_to_md,
)
from ..core import register


def _to_letters(n: int, upper: bool) -> str:
    """1->a/A, 26->z/Z, 27->aa/AA，用于 Word 字母编号格式。"""
    result = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr((ord('A') if upper else ord('a')) + rem) + result
    return result


def _to_roman(n: int) -> str:
    """1->I, 4->IV, 9->IX, 40->XL，用于 Word 罗马数字编号格式。"""
    vals = [
        (1000, 'M'), (900, 'CM'), (500, 'D'), (400, 'CD'),
        (100, 'C'), (90, 'XC'), (50, 'L'), (40, 'XL'),
        (10, 'X'), (9, 'IX'), (5, 'V'), (4, 'IV'), (1, 'I'),
    ]
    result = ""
    for val, sym in vals:
        while n >= val:
            result += sym
            n -= val
    return result


def _to_chinese(n: int) -> str:
    """1->一, 10->十, 11->十一, 100->一百，用于 Word 中文编号格式。"""
    digits = "零一二三四五六七八九"
    if n <= 0:
        return str(n)
    if n < 10:
        return digits[n]
    if n < 20:
        return "十" + (digits[n % 10] if n % 10 else "")
    if n < 100:
        return digits[n // 10] + "十" + (digits[n % 10] if n % 10 else "")
    return str(n)


def _fmt_number(num_fmt: str, n: int) -> str:
    """按 Word numFmt 格式化编号计数器值。"""
    if num_fmt == "lowerLetter":
        return _to_letters(n, upper=False)
    if num_fmt == "upperLetter":
        return _to_letters(n, upper=True)
    if num_fmt == "lowerRoman":
        return _to_roman(n).lower()
    if num_fmt == "upperRoman":
        return _to_roman(n)
    if num_fmt in ("chineseCounting", "chineseCountingThousand", "chineseLegalSimplified"):
        return _to_chinese(n)
    return str(n)


def _get_num_info(para):
    """返回段落的 (num_id, ilvl)。段落直接 numPr 优先，其次沿样式链查找。

    Word 的「编号/项目符号」按钮生成的列表，编号定义通常存在样式（如
    ListNumber/ListBullet）的 w:pPr/w:numPr 里，段落本身没有直接 numPr。
    """
    from docx.oxml.ns import qn

    pPr = para._p.pPr
    if pPr is not None and pPr.numPr is not None:
        numPr = pPr.numPr
        num_id = str(numPr.numId.val) if numPr.numId is not None else None
        ilvl = numPr.ilvl.val if numPr.ilvl is not None else 0
        return num_id, ilvl
    style = para.style
    while style is not None:
        spPr = style._element.find(qn('w:pPr'))
        if spPr is not None:
            npr = spPr.find(qn('w:numPr'))
            if npr is not None:
                numId = npr.find(qn('w:numId'))
                ilvl = npr.find(qn('w:ilvl'))
                num_id = numId.get(qn('w:val')) if numId is not None else None
                ilvl_val = int(ilvl.get(qn('w:val'))) if ilvl is not None and ilvl.get(qn('w:val')) is not None else 0
                return num_id, ilvl_val
        style = style.base_style
    return None, 0


def _tc_text(tc) -> str:
    """递归提取单元格文本，嵌套表格逐行展平为「列1 / 列2」。"""
    from docx.oxml.ns import qn

    lines = []
    for child in tc.iterchildren():
        if child.tag == qn('w:p'):
            txt = ""
            for node in child.iter():
                if node.tag == qn('w:t'):
                    txt += node.text or ""
                elif node.tag == qn('w:br'):
                    txt += "\n"
            lines.append(txt)
        elif child.tag == qn('w:tbl'):
            for tr in child.findall(qn('w:tr')):
                cells = [_tc_text(tcell) for tcell in tr.findall(qn('w:tc'))]
                lines.append(" / ".join(cells))
    return "\n".join(lines)


def _extract_textbox_text(para) -> str:
    """提取段落内文本框（w:txbxContent）中的文本，多个段落用换行连接。"""
    from docx.oxml.ns import qn

    texts = []
    for txbx in para._p.iter(qn('w:txbxContent')):
        for p in txbx.findall(qn('w:p')):
            txt = "".join(t.text or "" for t in p.iter(qn('w:t')))
            if txt.strip():
                texts.append(txt)
    return "\n".join(texts)


def _format_run(r_el, para) -> str:
    """从 w:r 元素生成带加粗/斜体/代码格式的文本。

    加粗/斜体按 run 的 w:b/w:i 判断（True 才包裹）；行内代码按字符样式
    VerbatimChar 识别（与 pandoc 一致，不识别等宽字体，等宽字体非可靠标记）。
    """
    from docx.oxml.ns import qn
    from docx.text.run import Run

    run = Run(r_el, para)
    txt = run.text
    if not txt:
        return ""

    bold = run.bold is True
    italic = run.italic is True

    is_code = False
    rpr = r_el.find(qn('w:rPr'))
    if rpr is not None:
        rs = rpr.find(qn('w:rStyle'))
        if rs is not None and rs.get(qn('w:val')) == 'VerbatimChar':
            is_code = True

    if is_code:
        return f"`{txt}`"
    if bold and italic:
        return f"***{txt}***"
    if bold:
        return f"**{txt}**"
    if italic:
        return f"*{txt}*"
    return txt


def _hyperlink_to_md(child, para) -> str:
    """把 w:hyperlink 渲染为 [文字](url)。

    外部链接（is_external=True）保留 URL；内部锚点或关系缺失时回退纯文本，
    避免产出无法跳转的链接或因损坏关系崩溃。
    """
    from docx.oxml.ns import qn

    inner = "".join(_format_run(r, para) for r in child.findall(qn('w:r')))
    if not inner:
        return inner
    rid = child.get(qn('r:id'))
    if not rid:
        return inner
    try:
        rel = para.part.rels[rid]
    except KeyError:
        return inner
    if not rel.is_external:
        return inner
    return f"[{inner}]({rel.target_ref})"


def _runs_to_md(para) -> str:
    """遍历段落 run（含超链接内 run）按文档顺序拼接带格式文本。

    python-docx 的 para.runs 不含 w:hyperlink 内的 run，但 para.text 又包含其文字，
    故此处显式遍历直接子元素，保证超链接文字不丢失。
    """
    from docx.oxml.ns import qn

    parts = []
    for child in para._p.iterchildren():
        if child.tag == qn('w:r'):
            parts.append(_format_run(child, para))
        elif child.tag == qn('w:hyperlink'):
            parts.append(_hyperlink_to_md(child, para))
    return "".join(parts)


def _row_texts(row, fill_h: bool, fill_v: bool) -> list[str]:
    """提取一行单元格文本，按合并策略填充。

    - fill_h: 水平合并(gridSpan)是否每列重复填充；False 时首列显示、其余留空
    - fill_v: 垂直合并(vMerge)续行是否重复填充上方内容；False 时续行留空
    始终补齐行首/行尾缺列(grid_before/grid_after)，保证每行列数一致。
    """
    texts = [""] * row._tr.grid_before
    for tc in row._tr.tc_lst:
        src = tc
        while src.vMerge == "continue":
            src = src._tc_above
        span = src.grid_span
        if tc.vMerge == "continue" and not fill_v:
            texts.extend([""] * span)
            continue
        text = _tc_text(src)
        if fill_h:
            texts.extend([text] * span)
        else:
            texts.append(text)
            texts.extend([""] * (span - 1))
    texts.extend([""] * row._tr.grid_after)
    return texts


def _paragraph_has_toc_field(para) -> tuple[bool, bool, bool]:
    """检测段落是否属于 Word 自动目录域，返回 (has_begin, has_simple, has_end)。

    - has_begin: 含 w:instrText 且指令为 TOC，即跨段落 complex field 的起始；
    - has_simple: 含 w:fldSimple 且指令为 TOC，单段落简单域（目录内容仅在本段内）；
    - has_end: 含 w:fldChar 的 end 标记，即 complex field 结束。
    """
    from docx.oxml.ns import qn

    el = para._p
    has_begin = False
    has_simple = False
    has_end = False
    for instr in el.findall('.//' + qn('w:instrText')):
        if instr.text and 'TOC' in instr.text.upper():
            has_begin = True
    for fs in el.findall('.//' + qn('w:fldSimple')):
        if 'TOC' in (fs.get(qn('w:instr')) or '').upper():
            has_simple = True
    for fc in el.findall('.//' + qn('w:fldChar')):
        if fc.get(qn('w:fldCharType')) == 'end':
            has_end = True
    return has_begin, has_simple, has_end


# Word 自动目录条目样式：TOC1/TOC2/TOC3...（可能带空格），层级即样式编号
_TOC_STYLE_RE = re.compile(r'^TOC\s*(\d+)$', re.IGNORECASE)


def _parse_toc_field_entries(blocks):
    """从 Word 自动目录域段落解析目录条目，返回 [(归一化标题, level), ...]。

    层级来自 TOC n 样式（TOC1=一级=1，TOC2=二级=2...），与 _build_heading_levels
    的 1-based 层级对齐；无 TOC 样式的条目按一级处理。
    """
    entries = []
    for kind, block, is_toc in blocks:
        if kind != "para" or not is_toc:
            continue
        text = block.text.strip()
        if not text:
            continue
        style_name = block.style.name if block.style is not None else None
        level = 1
        m = _TOC_STYLE_RE.match(style_name or '')
        if m:
            level = int(m.group(1))
        title = _strip_toc_page(text)
        if title:
            entries.append((_norm_heading(title), level))
    return entries


def _para_visual_meta(para) -> dict:
    """提取段落主要视觉特征（样式/字体/字号/加粗/斜体），用于标题视觉降级判定。

    优先取 run 级属性（首个非空 run 的值），run 级缺失时回退段落样式级；
    字号统一转为 pt 浮点数，字体保留原名（归一化在 common 层完成）。
    """
    font = size = None
    bold = italic = None
    for r in para.runs:
        if not r.text.strip():
            continue
        if font is None and r.font.name:
            font = r.font.name
        if size is None and r.font.size is not None:
            size = r.font.size.pt
        if bold is None and r.font.bold is not None:
            bold = bool(r.font.bold)
        if italic is None and r.font.italic is not None:
            italic = bool(r.font.italic)
        if font is not None and size is not None and bold is not None and italic is not None:
            break
    style_obj = para.style
    if style_obj is not None:
        sf = style_obj.font
        if font is None and sf.name:
            font = sf.name
        if size is None and sf.size is not None:
            size = sf.size.pt
        if bold is None and sf.bold is not None:
            bold = bool(sf.bold)
        if italic is None and sf.italic is not None:
            italic = bool(sf.italic)
    return {
        'style': style_obj.name if style_obj is not None else None,
        'font': font,
        'size': size,
        'bold': bold,
        'italic': italic,
    }


def _heading_level(style) -> int | None:
    """从段落样式推断标题层级（1-based：Heading 1=1、Heading 2=2...），非标题返回 None。

    依据显示名 style.name 而非 style_id：第三方工具生成的 docx 会把内置样式的
    style_id 重写为短 ID（如 '1'/'2'），但 name 保持 'Heading 1'/'heading 1'。
    输出时 +1 得 H2/H3，与手动编号推断、txt/pdf 的正文标题层级对齐。
    """
    if style is None:
        return None
    name = (style.name or "").strip().lower()
    if not name.startswith("heading"):
        return None
    suffix = name[len("heading"):].strip()
    return int(suffix) if suffix.isdigit() else None


@register(".docx")
def convert(file_path: Path, **options) -> str:
    """纯 python-docx 解析 docx，保留标题层级、自动编号与表格，按文档顺序输出。

    keep_original_toc=False 时检测并跳过 Word 自动目录域（instrText/fldSimple 含 TOC，
    自 begin 至 fldChar end 之间的显示内容）。
    """
    keep_original_toc = options.get("keep_original_toc", False)
    fill_merged = options.get("fill_merged_cells", "v")
    fill_h = fill_merged in ("h", "both")
    fill_v = fill_merged in ("v", "both")
    try:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.table import Table
        from docx.text.paragraph import Paragraph
    except ImportError:
        raise ImportError("python-docx 未安装，请执行: pip install python-docx")

    doc = Document(str(file_path))
    body = doc.element.body

    # 解析 numbering.xml：numId -> abstractNumId；abstractNumId -> {ilvl: (lvlText, start, numFmt)}
    num_to_abstract = {}
    abstract_lvls = {}
    try:
        numbering_part = doc.part.numbering_part
    except NotImplementedError:
        # 无自动编号的文档（如纯表单）缺少 numbering.xml，python-docx 会尝试新建并抛 NotImplementedError
        numbering_part = None
    if numbering_part is not None:
        for num in numbering_part.element.findall(qn('w:num')):
            num_id = num.get(qn('w:numId'))
            abstract_ref = num.find(qn('w:abstractNumId'))
            if num_id is not None and abstract_ref is not None:
                num_to_abstract[num_id] = abstract_ref.get(qn('w:val'))
        for abstract in numbering_part.element.findall(qn('w:abstractNum')):
            abstract_id = abstract.get(qn('w:abstractNumId'))
            lvls = {}
            for lvl in abstract.findall(qn('w:lvl')):
                ilvl = lvl.get(qn('w:ilvl'))
                lvl_text = lvl.find(qn('w:lvlText'))
                start = lvl.find(qn('w:start'))
                num_fmt = lvl.find(qn('w:numFmt'))
                lvls[ilvl] = (
                    lvl_text.get(qn('w:val')) if lvl_text is not None else "%1.",
                    int(start.get(qn('w:val'))) if start is not None and start.get(qn('w:val')) is not None else 1,
                    num_fmt.get(qn('w:val')) if num_fmt is not None else "decimal",
                )
            abstract_lvls[abstract_id] = lvls

    # 按 body 顺序收集段落与表格（忽略 sectPr 等其它元素），
    # 同时用状态机检测 Word 自动目录域：instrText 含 TOC 起，至 fldChar end 止。
    blocks = []
    in_toc = False
    for child in body.iterchildren():
        if child.tag == qn('w:p'):
            para = Paragraph(child, doc)
            is_toc = in_toc
            if not keep_original_toc:
                has_begin, has_simple, has_end = _paragraph_has_toc_field(para)
                if has_begin:
                    is_toc = True
                    in_toc = True
                elif has_simple:
                    is_toc = True
                if has_end:
                    in_toc = False
            blocks.append(("para", para, is_toc))
        elif child.tag == qn('w:tbl'):
            blocks.append(("table", Table(child, doc), in_toc))

    # 第一遍：收集手动编号签名（自动编号段落与 Heading 样式段落不参与签名推断）
    paras = []
    for kind, block, is_toc in blocks:
        if kind != "para" or is_toc:
            continue
        num_id, _ = _get_num_info(block)
        if num_id is not None:
            continue
        if _heading_level(block.style) is not None:
            continue
        stripped = block.text.strip()
        if not stripped:
            continue
        clean = re.sub(r"\*{1,2}", "", stripped).strip()
        if clean == file_path.stem:
            continue
        sig = _numbering_signature(clean)
        paras.append((clean, sig, _para_visual_meta(block)))
    toc_entries = _parse_toc_field_entries(blocks)
    levels = _build_heading_levels(paras, toc_entries=toc_entries)

    # 第二遍：按顺序输出
    counters = {}
    # 文档标题：第一个非空 Title 样式段落，否则回退到文件名
    doc_title_block = None
    for _kind, _block, _is_toc in blocks:
        if _kind != "para" or _is_toc:
            continue
        _sname = (_block.style.name or "").strip() if _block.style is not None else ""
        if _sname.lower() == "title" and _block.text.strip():
            doc_title_block = _block
            break
    out = [_build_doc_title(doc_title_block.text if doc_title_block else None, file_path)]
    idx = 0
    for kind, block, is_toc in blocks:
        if is_toc:
            continue
        if block is doc_title_block:
            continue
        if kind == "table":
            md = _table_to_md([_row_texts(row, fill_h, fill_v) for row in block.rows])
            if md:
                out.append("")
                out.append(md)
                out.append("")
            continue

        para = block
        text = para.text.strip()

        # 计算自动编号文字（numbering.xml 中定义的 lvlText + 计数器）
        num_text = ""
        num_id, ilvl = _get_num_info(para)
        if num_id is not None:
            abstract_id = num_to_abstract.get(num_id)
            lvls = abstract_lvls.get(abstract_id, {}) if abstract_id else {}
            cnt = counters.setdefault(num_id, [])
            while len(cnt) <= ilvl:
                cnt.append(0)
            cnt[ilvl] += 1
            for k in range(ilvl + 1, len(cnt)):
                cnt[k] = 0
            parts = []
            for k in range(ilvl + 1):
                lvl = lvls.get(str(k))
                if lvl is None:
                    continue
                _, start, num_fmt = lvl
                parts.append(_fmt_number(num_fmt, start + cnt[k] - 1))
            lvl = lvls.get(str(ilvl))
            if lvl is not None:
                if lvl[2] == "bullet":
                    num_text = "-"
                else:
                    num_text = lvl[0]
                    for k in range(1, ilvl + 2):
                        if k - 1 < len(parts):
                            num_text = num_text.replace(f"%{k}", parts[k - 1])
            elif parts:
                num_text = ".".join(parts) + "."

        # 标题层级：优先 Word 原生 Heading 样式，其次手动编号签名推断
        level = _heading_level(para.style)

        # 标题保持纯文本，正文/列表应用加粗/斜体/代码格式
        body_text = text if level is not None else _runs_to_md(para).strip()

        if num_text:
            sep = "" if num_text[-1] in "、．。:：）]】 " else " "
            full = f"{num_text}{sep}{body_text}" if body_text else num_text
        else:
            full = body_text

        tb = _extract_textbox_text(para)

        if not full:
            out.append(tb if tb else "")
            continue
        if text == file_path.stem:
            continue

        if level is not None:
            out.append(f"{'#' * (level + 1)} {full}")
        else:
            # 仅手动编号段落（numPr 为空）参与 levels 索引映射，与第一遍收集条件对齐
            if num_id is None:
                lvl = levels[idx]
                idx += 1
            else:
                lvl = None
            if lvl is not None:
                out.append(f"{'#' * (lvl + 1)} {full}")
            else:
                out.append(full)

        if tb:
            out.append(tb)

    return "\n".join(out)