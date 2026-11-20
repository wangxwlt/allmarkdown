"""txt 转换：直接解析，按编号签名识别标题。"""

import re
from pathlib import Path

from ..common import _build_heading_levels, _numbering_signature
from ..core import register


def _mark_paragraph_starts(lines: list[str]) -> list[tuple[str, bool]]:
    """按空行分隔标记段首：某非空行的前一行是空行（或为文件首个非空行）时为段首。

    返回 [(line, is_start), ...]，空行本身 is_start=False。
    """
    marked = []
    prev_blank = True
    for line in lines:
        if not line.strip():
            marked.append((line, False))
            prev_blank = True
        else:
            marked.append((line, prev_blank))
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
        paras.append((clean, sig))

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
        text = f"# {file_path.stem}\n\n{text}"
    return text