"""pdf 转换：PyMuPDF 提取文本，按编号签名识别标题，自动过滤页眉/页码。"""

import re
from collections import Counter
from pathlib import Path

from ..common import _build_heading_levels, _numbering_signature
from ..core import register


def _build_span_map(page) -> list[tuple[float, float, float, float, bool, bool]]:
    """从 get_text('dict') 提取每个 span 的 (bbox, bold, italic)。

    仅用于正文富文本包裹，不参与标题识别；标题层级判定仍基于纯文本，
    因此格式误判/遗漏不影响标题级别。
    """
    spans = []
    d = page.get_text("dict")
    for block in d.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                bbox = span.get("bbox")
                if not bbox:
                    continue
                flags = span.get("flags", 0)
                font = (span.get("font") or "").lower()
                bold = bool(flags & 16) or any(
                    k in font for k in ("bold", "black", "heavy", "semibold", "demibold")
                )
                italic = bool(flags & 2) or "italic" in font or "oblique" in font
                spans.append((bbox[0], bbox[1], bbox[2], bbox[3], bold, italic))
    return spans


def _format_words(words, spans) -> str:
    """按 word 中心点匹配 span 格式，渲染为带 **/* 的 markdown。

    连续且格式相同的 word 合并为一个片段再包裹（**bold text** 而非
    **bold** **text**）；格式不同的相邻片段之间仍用单个空格分隔，
    因此去除包裹符号后的纯文本与原来逐 word 空格拼接完全一致。
    """

    def _fmt(w):
        cx = (w[0] + w[2]) / 2
        cy = (w[1] + w[3]) / 2
        for sx0, sy0, sx1, sy1, sb, si in spans:
            if sx0 <= cx <= sx1 and sy0 <= cy <= sy1:
                return (sb, si)
        return (False, False)

    def _wrap(text, bold, italic):
        if bold and italic:
            return f"***{text}***"
        if bold:
            return f"**{text}**"
        if italic:
            return f"*{text}*"
        return text

    parts = []
    group, group_fmt = [], (False, False)
    for w in words:
        fmt = _fmt(w)
        if group and fmt != group_fmt:
            parts.append(_wrap(" ".join(group), *group_fmt))
            group = []
        group.append(w[4])
        group_fmt = fmt
    if group:
        parts.append(_wrap(" ".join(group), *group_fmt))
    return " ".join(parts).strip()


def _rebuild_lines(page, y_threshold=8.0, col_threshold=40.0) -> list[tuple[str, bool, str]]:
    """按页重建视觉行：先按 y 坐标聚类，再每行内按 x 间距分栏。

    替代 PyMuPDF get_text("text") 的拆行，解决「同一视觉行因分散对齐
    （编号与名称间距大）被拆成多行」的问题，同时兼容双栏文档。

    返回 (行文本, 是否段首, 带格式markdown)。段首 = 该视觉行属于某个
    block 的首行（line_no 最小），标题识别只发生在段首，避免正文断行
    开头误判。行文本用于标题识别/页眉过滤，带格式文本仅用于正文输出。
    """
    words = page.get_text("words")
    if not words:
        return []
    spans = _build_span_map(page)

    # 每个 block 的最小 line_no（即该 block 的首行）
    block_first_line = {}
    for w in words:
        block_no = w[5]
        line_no = w[6]
        if block_no not in block_first_line or line_no < block_first_line[block_no]:
            block_first_line[block_no] = line_no

    # 按 (y0, x0) 排序，保证同一行的 word 相邻
    words.sort(key=lambda w: (round(w[1], 1), w[0]))

    # 按 y0 聚类成行
    ygroups = []
    cur, last_y = [], None
    for w in words:
        y = w[1]
        if last_y is None or abs(y - last_y) <= y_threshold:
            cur.append(w)
        else:
            ygroups.append(cur)
            cur = [w]
        last_y = y
    if cur:
        ygroups.append(cur)

    # 每行内按 x 间距分栏（兼容双栏），栏内按 x 排序拼接
    lines = []
    for g in ygroups:
        g.sort(key=lambda w: w[0])
        cols, curc = [], []
        for w in g:
            if curc and w[0] - curc[-1][2] > col_threshold:
                cols.append(curc)
                curc = [w]
            else:
                curc.append(w)
        if curc:
            cols.append(curc)
        for c in cols:
            line = " ".join(w[4] for w in c).strip()
            if not line:
                continue
            md_line = _format_words(c, spans)
            first_w = c[0]
            is_para_start = first_w[6] == block_first_line.get(first_w[5], first_w[6])
            lines.append((line, is_para_start, md_line))
    return lines


_MARGIN_WINDOW = 6  # 页眉/页脚候选观察窗口：只统计每页最前/最后若干行的文本


def _norm_digits(text: str) -> str:
    """把连续数字替换为 #，用于跨页比较以自动归纳页码格式。"""
    return re.sub(r"\d+", "#", text)


def _collect_margin_patterns(candidate_windows, threshold):
    """从「每页边缘窗口内的文本」归纳页眉/页脚模式。

    candidate_windows: 每页一个窗口（该页顶部/底部若干行文本的列表）。
    归纳两类模式，均要求跨「出现页数」达到 threshold：
      - fixed: 原始文本在足够多页重复出现（固定文字）；
      - page : 原始文本不固定、但数字归一化后跨页重复且含 #（页码等）。
    不依赖行号精确对应，因此兼容奇偶页镜像、页眉行数漂移等布局。
    """
    fixed_counter = Counter()
    for win in candidate_windows:
        for text in {t.strip() for t in win if t.strip()}:
            fixed_counter[text] += 1
    fixed = {t for t, c in fixed_counter.items() if c >= threshold}

    norm_counter = Counter()
    for win in candidate_windows:
        for text in {t.strip() for t in win if t.strip() and t not in fixed}:
            norm_counter[_norm_digits(text)] += 1
    page_patterns = set()
    for norm, count in norm_counter.items():
        if count >= threshold and "#" in norm:
            page_patterns.add(r"\d+".join(re.escape(p) for p in norm.split("#")))

    return [("fixed", t) for t in sorted(fixed)] + [("page", p) for p in sorted(page_patterns)]


def _detect_margin_lines(lines_by_page, page_count, min_ratio=0.8):
    """归纳页眉/页脚模式：取每页最前/最后 _MARGIN_WINDOW 行的文本，
    按跨页出现频率归纳固定文字与页码模式，返回模式列表（供按文本匹配过滤）。
    """
    threshold = max(2, int(page_count * min_ratio))
    top_windows = [[text for text, _, _ in page[:_MARGIN_WINDOW]] for page in lines_by_page]
    bottom_windows = [[text for text, _, _ in page[-_MARGIN_WINDOW:]] for page in lines_by_page]
    header_specs = _collect_margin_patterns(top_windows, threshold)
    footer_specs = _collect_margin_patterns(bottom_windows, threshold)
    return header_specs, footer_specs


def _match_margin_spec(spec, text: str) -> bool:
    kind, pattern = spec
    if kind == "fixed":
        return text == pattern
    return bool(re.fullmatch(pattern, text))


def _is_margin_line(li, plen, text, header_specs, footer_specs) -> bool:
    """行落在页眉/页脚窗口内 且 文本命中任一归纳模式（与关系）才判定为页眉页脚。"""
    if li < _MARGIN_WINDOW and any(_match_margin_spec(spec, text) for spec in header_specs):
        return True
    from_bottom = plen - 1 - li
    if from_bottom < _MARGIN_WINDOW and any(_match_margin_spec(spec, text) for spec in footer_specs):
        return True
    return False


@register(".pdf")
def convert(file_path: Path, **options) -> str:
    """用 PyMuPDF 提取 PDF 文本，识别编号标题，输出带 # 的 Markdown。

    PDF 无自动编号/标题样式，标题靠编号签名（第X章/第X条）识别；
    按坐标重建视觉行（还原被分散对齐拆开的行），自动归纳页眉/页码固定格式并过滤，
    扫描件（无文本层）则报错提示需 OCR。
    """
    try:
        import pymupdf
    except ImportError:
        raise ImportError("pymupdf 未安装，请执行: pip install pymupdf")

    doc = pymupdf.open(str(file_path))
    try:
        page_count = doc.page_count
        lines_by_page = [list(_rebuild_lines(page)) for page in doc]
    finally:
        doc.close()

    # 扫描件检测：几乎无文本层
    if sum(len(text) for page in lines_by_page for text, _, _ in page) < 20:
        raise RuntimeError(f"{file_path.name} 无文本层（可能是扫描件），需 OCR 处理")

    # 自动归纳页眉/页脚固定格式，按「位置 + 格式」与关系过滤
    header_specs, footer_specs = _detect_margin_lines(lines_by_page, page_count)
    lines = []
    for page_lines in lines_by_page:
        plen = len(page_lines)
        for li, (text, is_start, md_text) in enumerate(page_lines):
            if _is_margin_line(li, plen, text, header_specs, footer_specs):
                continue
            lines.append((text, is_start, md_text))

    # 两遍扫描识别编号标题：先按「段首行 + 后续续行」拼成完整段落，
    # 让句子形态判断基于完整文本（与 docx/txt 一致），输出仍按行、levels 与段首行一一对应。
    paras = []  # (完整段落文本, 签名)
    cur = None
    for text, is_start, _md in lines:
        clean = re.sub(r"\*{1,2}", "", text).strip()
        if clean == file_path.stem:
            continue
        if is_start:
            if cur is not None:
                paras.append((cur, _numbering_signature(cur)))
            cur = clean
        elif cur is not None:
            cur = cur + " " + clean
    if cur is not None:
        paras.append((cur, _numbering_signature(cur)))
    levels = _build_heading_levels(paras)

    out = [f"# {file_path.stem}"]
    idx = 0
    for text, is_start, md_text in lines:
        clean = re.sub(r"\*{1,2}", "", text).strip()
        if clean == file_path.stem:
            continue
        if not is_start:
            out.append(md_text)
            continue
        level = levels[idx]
        idx += 1
        if level is not None:
            out.append(f"{'#' * (level + 1)} {text}")
        else:
            out.append(md_text)

    return "\n".join(out)