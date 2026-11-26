"""txt 转换：直接解析，按编号签名识别标题。"""

import re
from pathlib import Path

from ..common import _build_doc_title, _build_heading_levels, _numbering_signature
from ..core import register


def _is_two_char_indent(line: str) -> bool:
    """当前行行首是否以全角空格缩进空两字（中文首行缩进，>=2 个全角空格）。

    仅认全角空格：英文/RFC 文本常用多个半角空格做居中/对齐排版，
    若按半角宽度判缩进会把上千行排版误判为段首。
    """
    leading = line[:len(line) - len(line.lstrip())]
    return leading.count('\u3000') >= 2


def _mark_paragraph_starts(lines: list[str]) -> list[tuple[str, bool]]:
    """标记段首：前一行空行，或当前行行首空两字（全角空格首行缩进）时为段首。

    中文正文常以首行缩进两字标识段落而非空行，两者任一满足即视为段首。
    返回 [(line, is_start), ...]，空行本身 is_start=False。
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
    then apply # markers. 仅段首行（空行分隔）参与标题识别，避免正文断行误判。
    """
    lines = text.split('\n')
    marked = _mark_paragraph_starts(lines)

    # --- Pass 1: collect heading signatures (仅段首行) ---
    paras = []
    for line, is_start in marked:
        if not is_start:
            continue
        stripped = line.strip()
        if not stripped or stripped.startswith('#'):
            continue
        clean = re.sub(r'\*{1,2}', '', stripped).strip()
        sig = _numbering_signature(clean)
        # 行首空白宽度作为缩进线索，供目录条目层级解析（顶格=0）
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