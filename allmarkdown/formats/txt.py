"""txt conversion: parse directly and detect headings by numbering signature."""

import re
from pathlib import Path

from ..common import (
    _TOC_RE,
    _build_doc_title,
    _build_heading_levels,
    _has_structural_heading_role,
    _looks_like_layout_row,
    _numbering_signature,
    _render_heading,
)
from ..core import register


def _is_two_char_indent(line: str) -> bool:
    """Whether the line starts with a two-character indent of full-width spaces
    (Chinese first-line indent, >=2 full-width spaces).

    Only full-width spaces are recognized: English/RFC text commonly uses several
    half-width spaces for centering/alignment, so treating half-width width as
    indentation would misclassify thousands of layout lines as paragraph starts.
    """
    leading = line[:len(line) - len(line.lstrip())]
    return leading.count('\u3000') >= 2


_CJK_RE = re.compile(r'[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]')


def _mark_paragraph_starts(lines: list[str]) -> list[tuple[str, bool]]:
    """Mark paragraph starts: a line is a start if the previous line is blank, or
    if the current line is indented by two full-width spaces (first-line indent), or
    if it is a hand-written TOC entry (dot leaders + page number).

    Chinese body text often marks paragraphs by a two-character first-line indent
    rather than blank lines; either condition counts as a start. RFC-style documents
    list their TOC without blank lines, so every TOC entry must be its own paragraph
    start; otherwise the TOC is truncated and its numbering depth cannot be used to
    pin body heading levels.
    Returns [(line, is_start), ...]; blank lines themselves have is_start=False.
    """
    marked = []
    prev_blank = True
    for line in lines:
        if not line.strip():
            marked.append((line, False))
            prev_blank = True
        else:
            is_start = prev_blank or _is_two_char_indent(line) or bool(_TOC_RE.search(line))
            marked.append((line, is_start))
            prev_blank = False
    return marked


def _is_title_like(text: str, *, allow_digits: bool) -> bool:
    """Whether a line reads like the document title rather than body text or a heading."""
    t = text.strip()
    if not (3 <= len(t) <= 120):
        return False
    if ':' in t or '\uFF1A' in t:
        return False
    if t[-1] in '.\u3002;\uFF1B,\uFF0C!\uFF01?\uFF1F':
        return False
    if _numbering_signature(t):
        return False
    if _has_structural_heading_role(t, "title_exclusion", uppercase_only=True):
        return False
    if _looks_like_layout_row(t):
        return False
    if not allow_digits and sum(ch.isdigit() for ch in t) > 3:
        return False
    if len(t.split()) < 2 and not _CJK_RE.search(t):
        return False
    return True


def _detect_doc_title(lines: list[str]):
    """Locate the document title line in plain text, which carries no font metadata.

    Two signals replace the visual cues used for docx/pdf: a centered line (indent >= 8)
    in the masthead block, e.g. RFC "TRANSMISSION CONTROL PROTOCOL"; otherwise the
    longest non-navigational line among the first few non-blank lines, e.g. the
    "政府工作报告——..." title that sits flush left after a dateline.
    Returns (line_index, title) or (None, None).
    """
    nonblank = [(i, ln) for i, ln in enumerate(lines) if ln.strip()]
    for i, ln in nonblank[:45]:
        indent = len(ln) - len(ln.lstrip())
        if indent >= 8 and _is_title_like(ln.strip(), allow_digits=True):
            return i, ln.strip()
    for i, ln in nonblank[:3]:
        t = ln.strip()
        if len(t) >= 10 and _is_title_like(t, allow_digits=False):
            return i, t
    return None, None


def _apply_headings_to_text(text: str) -> str:
    """Post-process text to add # heading markers based on document context.

    Two-pass: first scan to discover numbering patterns and infer levels,
    then apply # markers. Only paragraph-start lines (blank-line separated)
    participate in heading detection, to avoid misclassifying wrapped body lines.
    """
    lines = text.split('\n')
    marked = _mark_paragraph_starts(lines)

    # --- Pass 1: collect heading signatures (paragraph-start lines only) ---
    paras = []
    for line, is_start in marked:
        if not is_start:
            continue
        stripped = line.strip()
        if not stripped or stripped.startswith('#'):
            continue
        clean = re.sub(r'\*{1,2}', '', stripped).strip()
        sig = _numbering_signature(clean)
        # Leading whitespace width serves as an indentation hint for TOC entry level resolution (flush-left = 0)
        indent = len(line) - len(line.lstrip())
        layout_meta = {'plain_text_indent': indent}
        if sig and _looks_like_layout_row(clean, layout_meta):
            sig = None
        paras.append((clean, sig, {'indent': indent}))

    levels = _build_heading_levels(paras)

    # --- Pass 2: apply heading markers ---
    result = []
    idx = 0
    for line, is_start in marked:
        stripped = line.strip()
        if not stripped or stripped.startswith('#'):
            result.append(line)
            continue
        if not is_start:
            result.append(line)
            continue

        clean = re.sub(r'\*{1,2}', '', stripped).strip()
        level = levels[idx]
        idx += 1
        if level is not None:
            result.append(_render_heading(clean, level))
        else:
            result.append(line)

    return '\n'.join(result)


@register(".txt")
def convert(file_path: Path, **options) -> str:
    text = file_path.read_text(encoding="utf-8", errors="replace")
    lines = text.split('\n')
    title_idx, title = _detect_doc_title(lines)
    if title_idx is not None:
        # The title becomes the "# title" line, so drop it from the body to avoid duplication
        lines[title_idx] = ''
        text = '\n'.join(lines)
    text = _apply_headings_to_text(text)
    if title:
        text = _build_doc_title(title, file_path) + "\n\n" + text
    elif not re.match(r'^# ', text.split('\n')[0].strip()):
        text = _build_doc_title(None, file_path) + "\n\n" + text
    return text
