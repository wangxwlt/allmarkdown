"""txt conversion: parse directly and detect headings by numbering signature."""

import re
from pathlib import Path

from ..common import _build_doc_title, _build_heading_levels, _numbering_signature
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


def _mark_paragraph_starts(lines: list[str]) -> list[tuple[str, bool]]:
    """Mark paragraph starts: a line is a start if the previous line is blank, or
    if the current line is indented by two full-width spaces (first-line indent).

    Chinese body text often marks paragraphs by a two-character first-line indent
    rather than blank lines; either condition counts as a start.
    Returns [(line, is_start), ...]; blank lines themselves have is_start=False.
    """
    marked = []
    prev_blank = True
    for line in lines:
        if not line.strip():
            marked.append((line, False))
            prev_blank = True
        else:
            is_start = prev_blank or _is_two_char_indent(line)
            marked.append((line, is_start))
            prev_blank = False
    return marked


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
            result.append(f"{'#' * (level + 1)} {stripped}")
        else:
            result.append(line)

    return '\n'.join(result)


@register(".txt")
def convert(file_path: Path, **options) -> str:
    text = file_path.read_text(encoding="utf-8", errors="replace")
    text = _apply_headings_to_text(text)
    if not re.match(r'^# ', text.split('\n')[0].strip()):
        text = _build_doc_title(None, file_path) + "\n\n" + text
    return text