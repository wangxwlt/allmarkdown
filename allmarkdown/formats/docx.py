"""docx conversion: pure-Python parsing via python-docx, preserving heading levels, auto-numbering and tables."""

import re
from pathlib import Path

from ..common import (
    _build_doc_title, _build_heading_levels, _norm_heading, _numbering_signature,
    _strip_toc_page, _table_to_md,
)
from ..core import register


def _to_letters(n: int, upper: bool) -> str:
    """1->a/A, 26->z/Z, 27->aa/AA, for Word letter numbering formats."""
    result = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr((ord('A') if upper else ord('a')) + rem) + result
    return result


def _to_roman(n: int) -> str:
    """1->I, 4->IV, 9->IX, 40->XL, for Word Roman-numeral numbering formats."""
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
    """1->一, 10->十, 11->十一, 100->一百, for Word Chinese numbering formats."""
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
    """Format a numbering counter value according to Word numFmt."""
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
    """Return the paragraph's (num_id, ilvl). A direct paragraph numPr wins, otherwise search up the style chain.

    For lists created by Word's "Numbering/Bullets" button, the numbering definition is usually
    stored in the style (e.g. ListNumber/ListBullet) under w:pPr/w:numPr, while the paragraph
    itself has no direct numPr.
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
    """Recursively extract cell text; nested tables are flattened row by row as "col1 / col2"."""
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
    """Extract text from text boxes (w:txbxContent) inside the paragraph, joining multiple paragraphs with newlines."""
    from docx.oxml.ns import qn

    texts = []
    for txbx in para._p.iter(qn('w:txbxContent')):
        for p in txbx.findall(qn('w:p')):
            txt = "".join(t.text or "" for t in p.iter(qn('w:t')))
            if txt.strip():
                texts.append(txt)
    return "\n".join(texts)


def _format_run(r_el, para) -> str:
    """Generate bold/italic/code-formatted text from a w:r element.

    Bold/italic are decided by the run's w:b/w:i (wrapped only when True); inline code is
    recognized by the VerbatimChar character style (same as pandoc; monospace font is not
    used as it is not a reliable marker).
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


def _run_fmt_key(r_el, para):
    """Return (text, fmt_key) for a w:r element; fmt_key groups runs with identical formatting.

    fmt_key is one of 'code', 'both', 'bold', 'italic', 'plain', or None for empty runs.
    """
    from docx.oxml.ns import qn
    from docx.text.run import Run

    run = Run(r_el, para)
    txt = run.text
    if not txt:
        return "", None

    rpr = r_el.find(qn('w:rPr'))
    is_code = False
    if rpr is not None:
        rs = rpr.find(qn('w:rStyle'))
        if rs is not None and rs.get(qn('w:val')) == 'VerbatimChar':
            is_code = True
    if is_code:
        return txt, 'code'

    bold = run.bold is True
    italic = run.italic is True
    if bold and italic:
        return txt, 'both'
    if bold:
        return txt, 'bold'
    if italic:
        return txt, 'italic'
    return txt, 'plain'


def _hyperlink_to_md(child, para) -> str:
    """Render a w:hyperlink as [text](url).

    External links (is_external=True) keep the URL; internal anchors or missing relationships
    fall back to plain text, avoiding unjumpable links or crashes from broken relationships.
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
    """Concatenate formatted text from a paragraph's runs (including runs inside hyperlinks) in document order.

    python-docx's para.runs excludes runs inside w:hyperlink, but para.text includes their text,
    so we explicitly iterate direct children here to avoid losing hyperlink text.
    Adjacent runs with the same format are merged before wrapping, so a bold run split across
    multiple w:r elements no longer produces redundant ``**a****b**`` boundaries; a bold run
    followed by an italic run is still emitted as two separate ``**bold**`` + ``*italic*`` spans.
    """
    from docx.oxml.ns import qn

    chunks = []  # (text, fmt_key)
    for child in para._p.iterchildren():
        if child.tag == qn('w:r'):
            txt, key = _run_fmt_key(child, para)
            if key is not None:
                chunks.append((txt, key))
        elif child.tag == qn('w:hyperlink'):
            chunks.append((_hyperlink_to_md(child, para), 'link'))

    _WRAP = {
        'code': lambda t: f"`{t}`",
        'both': lambda t: f"***{t}***",
        'bold': lambda t: f"**{t}**",
        'italic': lambda t: f"*{t}*",
        'plain': lambda t: t,
        'link': lambda t: t,
    }

    parts = []
    buf, buf_key = [], None

    def flush():
        nonlocal buf, buf_key
        if buf:
            parts.append(_WRAP[buf_key]("".join(buf)))
        buf, buf_key = [], None

    for txt, key in chunks:
        if key != buf_key:
            flush()
        buf.append(txt)
        buf_key = key
    flush()
    return "".join(parts)


def _row_texts(row, fill_h: bool, fill_v: bool) -> list[str]:
    """Extract one row's cell texts, filled according to the merge strategy.

    - fill_h: whether a horizontal merge (gridSpan) repeats the value in each column; when False the first column shows it and the rest stay blank
    - fill_v: whether a vertical-merge (vMerge) continuation row repeats the content above; when False the continuation stays blank
    Always pad missing leading/trailing columns (grid_before/grid_after) so every row has the same column count.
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
    """Detect whether the paragraph belongs to a Word auto-TOC field; returns (has_begin, has_simple, has_end).

    - has_begin: contains w:instrText whose instruction is TOC, i.e. the start of a cross-paragraph complex field;
    - has_simple: contains w:fldSimple whose instruction is TOC, a single-paragraph simple field (TOC content only within this paragraph);
    - has_end: contains a w:fldChar end marker, i.e. the end of the complex field.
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


# Word auto-TOC entry styles: TOC1/TOC2/TOC3... (may contain spaces); the level is the style number
_TOC_STYLE_RE = re.compile(r'^TOC\s*(\d+)$', re.IGNORECASE)


def _parse_toc_field_entries(blocks):
    """Parse TOC entries from Word auto-TOC field paragraphs; returns [(normalized title, level), ...].

    The level comes from the TOC n style (TOC1=level 1, TOC2=level 2...), aligned with the
    1-based levels of _build_heading_levels; entries without a TOC style are treated as level 1.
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
    """Extract the paragraph's main visual traits (style/font/size/bold/italic) for heading visual-downgrade decisions.

    Run-level attributes take priority (taken from the first non-empty run); when missing, fall
    back to the paragraph style level; font size is converted to a pt float, font keeps its
    original name (normalization happens in the common layer).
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
    """Infer the heading level from a paragraph style (1-based: Heading 1=1, Heading 2=2...); return None for non-headings.

    Use the display name style.name rather than style_id: docx produced by third-party tools may
    rewrite the built-in style's style_id to a short ID (e.g. '1'/'2'), but the name stays
    'Heading 1'/'heading 1'. The output adds 1 to get H2/H3, aligned with manual-numbering
    inference and the body-heading levels of txt/pdf.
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
    """Parse a docx via python-docx, preserving heading levels, auto-numbering and tables, output in document order.

    When keep_original_toc=False, detect and skip the Word auto-TOC field (instrText/fldSimple
    containing TOC, from begin to fldChar end).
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
        raise ImportError("python-docx is not installed; run: pip install python-docx")

    doc = Document(str(file_path))
    body = doc.element.body

    # Parse numbering.xml: numId -> abstractNumId; abstractNumId -> {ilvl: (lvlText, start, numFmt)}
    num_to_abstract = {}
    abstract_lvls = {}
    try:
        numbering_part = doc.part.numbering_part
    except NotImplementedError:
        # Documents without auto-numbering (e.g. pure forms) lack numbering.xml; python-docx would try to create one and raise NotImplementedError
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

    # Collect paragraphs and tables in body order (ignoring sectPr and other elements),
    # while a state machine detects the Word auto-TOC field: starts at instrText containing TOC, ends at fldChar end.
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

    # First pass: collect manual-numbering signatures (auto-numbered and Heading-styled paragraphs are excluded from signature inference)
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

    # Second pass: output in order
    counters = {}
    # Document title: the first non-empty Title-styled paragraph, otherwise fall back to the file name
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

        # Compute the auto-numbering text (lvlText defined in numbering.xml + counter)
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

        # Heading level: prefer the native Word Heading style, then manual-numbering signature inference
        level = _heading_level(para.style)

        # Headings keep plain text; body/list text applies bold/italic/code formatting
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
            # Only manual-numbered paragraphs (empty numPr) participate in the levels index mapping, matching the first-pass collection condition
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