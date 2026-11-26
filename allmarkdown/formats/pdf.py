"""pdf 转换：PyMuPDF 提取文本，按编号签名识别标题，自动过滤页眉/页码。

支持两种表格来源：
  - docx/xlsx 原生结构由各自格式处理；
  - pdf 无原生表格，通过 PyMuPDF find_tables() 做视觉表格检测，
    检测到的表格以 Markdown 管道格式输出。
"""

import re
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from pathlib import Path

from ..common import (
    _body_baseline, _build_doc_title, _build_heading_levels,
    _is_sentence_form, _numbering_signature, _table_to_md,
)
from ..core import register


def _collect_page_text(page):
    """一次 get_text('dict') 同时产出三类信息，避免多次重复提取：
    - line_ids: [(block_no, line_no, 文本)]，用于跨页重复行（水印/页脚）识别；
    - vertical_ids: {(block_no, line_no)}，竖排/旋转文本行；
    - spans: [(x0,y0,x1,y1,bold,italic,font,size)]，用于富文本包裹与视觉判定。

    block_no/line_no 与 get_text("words") 的 (w[5], w[6]) 一一对应；font 转小写，
    size 为 span 字号（pt）。
    """
    d = page.get_text("dict")
    line_ids = []
    vertical_ids = set()
    spans = []
    for bi, block in enumerate(d.get("blocks", [])):
        if block.get("type") != 0:
            continue
        for li, line in enumerate(block.get("lines", [])):
            dx, _ = line.get("dir", (1.0, 0.0))
            texts = []
            for span in line.get("spans", []):
                texts.append(span.get("text", ""))
                bbox = span.get("bbox")
                if not bbox:
                    continue
                flags = span.get("flags", 0)
                font = (span.get("font") or "").lower()
                bold = bool(flags & 16) or any(
                    k in font for k in ("bold", "black", "heavy", "semibold", "demibold")
                )
                italic = bool(flags & 2) or "italic" in font or "oblique" in font
                spans.append((bbox[0], bbox[1], bbox[2], bbox[3], bold, italic, font, span.get("size")))
            line_ids.append((bi, li, "".join(texts).strip()))
            if abs(dx) < 0.5:
                vertical_ids.add((bi, li))
    return line_ids, vertical_ids, spans


def _span_at(cx, cy, spans):
    """返回覆盖点 (cx, cy) 的 span 完整元组，无匹配返回 None。

    原先 _format_words 与 _line_meta 各自按 word 中心点线性扫描 span，
    此处抽成公共查找，消除两处重复扫描逻辑。
    """
    for span in spans:
        sx0, sy0, sx1, sy1 = span[:4]
        if sx0 <= cx <= sx1 and sy0 <= cy <= sy1:
            return span
    return None


def _format_words_meta(words, spans) -> tuple[str, dict | None]:
    """一次遍历同时产出（带格式 markdown, 首词视觉元数据），避免重复 span 扫描。

    按 word 中心点匹配 span 格式，渲染为带 **/* 的 markdown；连续且格式相同的
    word 合并为一个片段再包裹（**bold text** 而非 **bold** **text**）；格式不同的
    相邻片段仍用单个空格分隔，因此去包裹后的纯文本与原逐 word 空格拼接一致。
    元数据取首个匹配到 span 的 word（行内字体通常一致），匹配不到返回 None。
    """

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
    meta = None
    for w in words:
        cx = (w[0] + w[2]) / 2
        cy = (w[1] + w[3]) / 2
        span = _span_at(cx, cy, spans)
        fmt = (span[4], span[5]) if span else (False, False)
        if meta is None:
            # 行首 x 坐标作为缩进线索，供目录条目层级解析（左对齐起点）
            meta = {'indent': words[0][0]}
            if span is not None:
                meta.update({
                    'font': span[6] if len(span) > 6 else None,
                    'size': span[7] if len(span) > 7 else None,
                    'bold': span[4], 'italic': span[5],
                })
        if group and fmt != group_fmt:
            parts.append(_wrap(" ".join(group), *group_fmt))
            group = []
        group.append(w[4])
        group_fmt = fmt
    if group:
        parts.append(_wrap(" ".join(group), *group_fmt))
    return " ".join(parts).strip(), meta


def _format_words(words, spans) -> str:
    """仅返回带格式 markdown（不带元数据），保留原签名供测试/外部调用。"""
    return _format_words_meta(words, spans)[0]


def _detect_gutters(words, page_width, bin_width=3.0):
    """整页「贯穿空白列」检测，返回 gutter 中心 x 坐标列表（升序）。

    把 x 轴离散成等宽 bin，统计每个 bin 被多少 word 覆盖（覆盖计数）；
    覆盖计数远低于峰值（< 峰值 20%）的连续区间视为候选空白列。真 gutter 须
    左右两侧都有文字覆盖且两侧覆盖宽度相当（均 > 页宽 20%），以此区分
    页边距（单侧宽）与 tab 对齐/段首缩进（单侧窄），避免把单栏文档误切。

    左右两侧覆盖宽度用「按左右边界预排序 + 二分」计算，避免每个候选列都
    对全部 word 全量扫描（原先 O(候选列 × words) 降为 O(words·log words)）。
    """
    if not words:
        return []
    nbins = max(1, int(page_width / bin_width))
    cnt = [0] * nbins
    for w in words:
        i0 = max(0, int(w[0] / bin_width))
        i1 = min(nbins - 1, int(w[2] / bin_width))
        for i in range(i0, i1 + 1):
            cnt[i] += 1
    mx = max(cnt)
    if mx == 0:
        return []
    thr = mx * 0.2

    # 预排序：left 侧 = 右边界 <= x0 的 word，right 侧 = 左边界 >= x1 的 word。
    # 配合前缀 min(x0)/后缀 max(x1) 数组，用二分在 O(log n) 内得到两侧覆盖宽度。
    by_end = sorted(words, key=lambda w: w[2])
    ends = [w[2] for w in by_end]
    left_min_start = []
    m = float('inf')
    for w in by_end:
        m = min(m, w[0])
        left_min_start.append(m)

    by_start = sorted(words, key=lambda w: w[0])
    starts = [w[0] for w in by_start]
    right_max_end = [0.0] * len(words)
    m = 0.0
    for i in range(len(by_start) - 1, -1, -1):
        m = max(m, by_start[i][2])
        right_max_end[i] = m

    gutters = []
    i = 0
    while i < nbins:
        if cnt[i] <= thr:
            j = i
            while j < nbins and cnt[j] <= thr:
                j += 1
            x0, x1 = i * bin_width, j * bin_width
            il = bisect_right(ends, x0)
            ir = bisect_left(starts, x1)
            if il > 0 and ir < len(words):
                lw = ends[il - 1] - left_min_start[il - 1]
                rw = right_max_end[ir] - starts[ir]
                if lw > page_width * 0.2 and rw > page_width * 0.2:
                    gutters.append((x0 + x1) / 2)
            i = j
        else:
            i += 1
    return gutters


def _rebuild_lines(page, spans, y_threshold=8.0,
                   skip_rects=None, tables=None, skip_line_ids=None) -> list[tuple[str, bool, str, dict | None]]:
    """按页重建视觉行：先按 y 坐标聚类，再每行内按 x 间距分栏。

    替代 PyMuPDF get_text("text") 的拆行，解决「同一视觉行因分散对齐
    （编号与名称间距大）被拆成多行」的问题，同时兼容双栏文档。

    返回 (行文本, 是否段首, 带格式markdown, 视觉元数据)。段首 = 该视觉行属于
    某个 block 的首行（line_no 最小），标题识别只发生在段首，避免正文断行
    开头误判。行文本用于标题识别/页眉过滤，带格式文本仅用于正文输出，
    视觉元数据（字体/字号/加粗/斜体）用于标题视觉降级判定。

    skip_rects: 表格区域 bbox 列表，区域内 word 会被剔除（表格由
        find_tables 单独提取，避免重复输出）。
    skip_line_ids: 需过滤的 (block_no, line_no) 集合（跨页重复的水印/页脚 line），
        对应 word 会被剔除，避免竖排/横排水印碎片污染行重建与正文基线统计。
    tables: (表格顶部 y, 管道格式 md) 列表，按 y 与正文行混排。
    spans: 本页 span 视觉信息（由 _collect_page_text 一次性产出，避免重复提取）。
    """
    words = page.get_text("words")
    if skip_rects:
        words = [w for w in words if not _word_in_rects(w, skip_rects)]
    if skip_line_ids:
        words = [w for w in words if (w[5], w[6]) not in skip_line_ids]
    if not words and not tables:
        return []
    gutters = _detect_gutters(words, page.rect.width)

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

    # 每行内按贯穿空白列（gutter）分栏，栏内按 x 排序拼接
    lines = []  # (行顶部 y, 行文本, 是否段首, 带格式markdown, 视觉元数据, 栏索引)
    for g in ygroups:
        g.sort(key=lambda w: w[0])
        top_y = g[0][1]
        cols, curc = [], []
        for w in g:
            if curc and any(curc[-1][2] < gx < w[0] for gx in gutters):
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
            md_line, meta = _format_words_meta(c, spans)
            first_w = c[0]
            is_para_start = first_w[6] == block_first_line.get(first_w[5], first_w[6])
            col_idx = _col_index(c, gutters)
            lines.append((top_y, line, is_para_start, md_line, meta, col_idx))
    for y0, table_md in (tables or []):
        lines.append((y0, "", False, table_md, None, 0))
    # 双栏文档按「栏优先」排序（跨栏/左栏/右栏），避免左右栏行按 y 交错导致
    # 左栏标题与右栏正文续行被错误拼接；单栏文档保持纯 y 排序。
    if gutters:
        lines.sort(key=lambda item: (item[5], item[0]))
    else:
        lines.sort(key=lambda item: item[0])
    return [(text, is_start, md, meta) for _y, text, is_start, md, meta, _ci in lines]


def _col_index(c, gutters) -> int:
    """判断一行 word 属于哪一栏：0=跨栏（横跨 gutter），1=左栏，2=右栏。

    单栏（无 gutter）恒为 0。跨栏行（标题/作者/摘要等横跨整页）判定为
    行的 x 范围覆盖任一 gutter 中心；否则按行 x 中心落在第一个 gutter 左/右。
    """
    if not gutters:
        return 0
    min_x = min(w[0] for w in c)
    max_x = max(w[2] for w in c)
    for gx in gutters:
        if min_x < gx < max_x:
            return 0
    cx = (min_x + max_x) / 2
    return 1 if cx < gutters[0] else 2


def _word_in_rects(w, rects) -> bool:
    """word 中心点是否落在任一矩形（表格区域）内。"""
    cx = (w[0] + w[2]) / 2
    cy = (w[1] + w[3]) / 2
    for (x0, y0, x1, y1) in rects:
        if x0 <= cx <= x1 and y0 <= cy <= y1:
            return True
    return False


def _cross_page_repeated_line_ids(all_ids, page_count, min_ratio=0.8):
    """识别跨页重复出现的 line（水印/页脚），返回每页需过滤的 (block_no, line_no) 集合。

    信号是「同一条 line 文本在足够多页重复出现」，与文字是否旋转无关，
    因此横排/竖排水印、页脚都能统一捕获；正常正文不会每页重复同一句话。
    """
    text_pages = defaultdict(set)
    for pno, ids in enumerate(all_ids):
        seen = set()
        for bi, li, txt in ids:
            if txt and txt not in seen:
                text_pages[txt].add(pno)
                seen.add(txt)
    threshold = max(2, int(page_count * min_ratio))
    repeated = {t for t, pages in text_pages.items() if len(pages) >= threshold}
    return [{(bi, li) for bi, li, txt in ids if txt in repeated} for ids in all_ids]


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
    top_windows = [[text for text, _, _, _ in page[:_MARGIN_WINDOW]] for page in lines_by_page]
    bottom_windows = [[text for text, _, _, _ in page[-_MARGIN_WINDOW:]] for page in lines_by_page]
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


def _rect_overlap_ratio(a, b) -> float:
    """两个 bbox 的重叠面积 / a 的面积，用于剔除图片文字框。"""
    x0 = max(a[0], b[0]); y0 = max(a[1], b[1])
    x1 = min(a[2], b[2]); y1 = min(a[3], b[3])
    area = max(0.0, x1 - x0) * max(0.0, y1 - y0)
    total = abs((a[2] - a[0]) * (a[3] - a[1]))
    return area / total if total else 0.0


def _detect_tables(page) -> list[tuple[tuple[float, float, float, float], str]]:
    """视觉表格检测：PyMuPDF find_tables() 定位表格区域并提取行列。

    返回 [(bbox, md表格), ...]，bbox 为 (x0, y0, x1, y1)。
    find_tables 依赖网格线/背景色区分单元格（无边框的视觉表格识别有限，
    属已知边界）；仅保留「至少 2 行且有非空单元格」的表格，过滤单行碎片
    与图片文字框；提取出的单元格 str(None) 转空串。
    """
    finder = None
    # 纯文本页预判：矢量图形极少（path≤6 且无矩形）不可能构成表格网格，直接跳过
    # 昂贵的 find_tables()（其内部对每个字符做矩阵变换，是主要耗时）。
    # 阈值来自基准文档统计：纯文本页 path≤6 且 rect=0，含表格页 path≥8。
    drawings = page.get_drawings()
    if not (len(drawings) <= 6 and not any(it[0] == "re" for d in drawings for it in d["items"])):
        finder = page.find_tables()
    tables = []
    if finder is None or not finder.tables:
        return tables
    img_rects = [i["bbox"] for i in page.get_image_info()]
    for tb in finder.tables:
        rows = tb.extract()
        if len(rows) < 2:
            continue
        row_texts = [["" if not isinstance(c, str) else c for c in row] for row in rows]
        if not any(c for row in row_texts for c in row):
            continue
        # 图片文字框：图片覆盖表格大部分区域时判定为图片而非表格
        if any(_rect_overlap_ratio(tb.bbox, r) > 0.1 for r in img_rects):
            continue
        # 外框型图形：非空行占比过低说明只有框架没有数据
        nonempty_rows = sum(1 for row in row_texts if any(c for c in row))
        if nonempty_rows < len(rows) / 2:
            continue
        md = _table_to_md(row_texts)
        if md:
            bbox = tb.bbox
            tables.append(((bbox[0], bbox[1], bbox[2], bbox[3]), md))
    return tables


_SKIP = -1  # 主标题段的层级占位：已作为文档 H1 输出，正文渲染时跳过该段

# 论文结构专有词：单独成行即为标题（摘要/致谢/参考文献等），不参与作者行排除
_PAPER_STRUCT_HEADINGS = {
    "abstract", "acknowledgements", "acknowledgment", "acknowledgments",
    "references", "appendix", "contents", "table of contents",
}


def _pdf_headings(lines, paras, levels, file_path):
    """识别文档主标题、排除作者行、升级无编号视觉标题。

    论文类 PDF 的标题常与「编号签名」无关，需按视觉特征补充：
      1. 文档开头连续「加粗 + 字号明显大于正文」的段首行 —— 主标题（H1）；
      2. 加粗短行且附近存在含 @ 的邮箱行 —— 作者行，不是标题；
      3. 加粗、字号与顶层编号章节一致、非句子形态的段首行 —— 无编号章节标题。

    返回 (title, new_levels)：
      title       文档内识别到的主标题文本，无则 None（回退文件名）；
      new_levels  与 paras 一一对应，主标题段标 _SKIP，无编号章节标对应层级，
                  其余保持原 levels 值。
    """
    body_font, body_size = _body_baseline(paras)

    # 1. 顶层编号章节（num:0:*）加粗时的字号众数与层级，作为无编号标题的字号参考
    top_size = None
    top_level = None
    top_size_counter = Counter()
    for (_text, sig, meta), lv in zip(paras, levels):
        if lv is None or not sig or not sig.startswith('num:0:'):
            continue
        if not isinstance(meta, dict) or not meta.get('bold'):
            continue
        s = meta.get('size')
        if s:
            top_size_counter[round(s, 1)] += 1
        if top_level is None:
            top_level = lv
    if top_size_counter:
        top_size = top_size_counter.most_common(1)[0][0]

    # 2. 主标题：文档开头第一组连续「加粗 + 字号明显大于正文」的段首行
    #    先建立段首行(lines 索引) -> paras 索引的映射，便于后续跳过对应段。
    line_para = {}
    para_idx = 0
    for li, (text, is_start, _md, _meta) in enumerate(lines):
        clean = re.sub(r"\*{1,2}", "", text).strip()
        if clean == file_path.stem:
            continue
        if is_start:
            line_para[li] = para_idx
            para_idx += 1

    title_parts = []
    title_para = set()
    seen = 0
    for li in sorted(line_para):
        seen += 1
        if seen > 10:
            break
        text, _is_start, _md, meta = lines[li]
        if not isinstance(meta, dict) or not meta.get('bold'):
            if title_parts:
                break
            continue
        s = meta.get('size')
        if not s or not body_size or not (s > body_size * 1.2):
            if title_parts:
                break
            continue
        clean = re.sub(r"\*{1,2}", "", text).strip()
        title_parts.append(clean)
        title_para.add(line_para[li])
    title = " ".join(title_parts).strip() if title_parts else None

    # 3. 作者行：加粗短行且附近（前后 2 条段）含 @ 邮箱
    author_para = set()
    n = len(paras)
    for i, (text, sig, meta) in enumerate(paras):
        if i in title_para:
            continue
        if sig is not None:
            continue
        if not isinstance(meta, dict) or not meta.get('bold'):
            continue
        if len(text) >= 60 or _is_sentence_form(text):
            continue
        if text.strip().lower() in _PAPER_STRUCT_HEADINGS:
            continue
        lo = max(0, i - 1)
        hi = min(n, i + 2)
        if any('@' in paras[j][0] for j in range(lo, hi)):
            author_para.add(i)

    # 4. 无编号章节标题升级
    new_levels = list(levels)
    if top_level is not None:
        for i, (text, sig, meta) in enumerate(paras):
            if i in title_para or i in author_para:
                continue
            if sig is not None or new_levels[i] is not None:
                continue
            if not isinstance(meta, dict) or not meta.get('bold'):
                continue
            s = meta.get('size')
            if not s or not body_size or not (s > body_size * 1.05):
                continue
            if len(text) >= 60 or _is_sentence_form(text):
                continue
            new_levels[i] = top_level

    # 主标题段标记为跳过（正文渲染时不再输出）
    for i in title_para:
        new_levels[i] = _SKIP

    return title, new_levels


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
        # 第一遍：一次提取，产出跨页重复行 id、竖排行 id、span 富文本信息
        page_data = [_collect_page_text(page) for page in doc]
        all_line_ids = [d[0] for d in page_data]
        skip_ids_by_page = _cross_page_repeated_line_ids(all_line_ids, page_count)
        vertical_ids_by_page = [d[1] for d in page_data]
        spans_by_page = [d[2] for d in page_data]
        # 第二遍：重建视觉行，剔除跨页重复的水印/页脚 word 与竖排旋转标注
        lines_by_page = []
        for pno, page in enumerate(doc):
            tables = _detect_tables(page)  # [(bbox, md表)]
            rects = [tb for tb, _ in tables]
            table_blocks = [(tb[1], md) for tb, md in tables]
            lines_by_page.append(
                list(_rebuild_lines(page, spans_by_page[pno], skip_rects=rects, tables=table_blocks,
                                    skip_line_ids=skip_ids_by_page[pno] | vertical_ids_by_page[pno]))
            )
    finally:
        doc.close()

    # 扫描件检测：几乎无文本层（表格文本计入，避免纯表格 PDF 误判）
    if sum(len(text or md) for page in lines_by_page for text, _, md, _ in page) < 20:
        raise RuntimeError(f"{file_path.name} 无文本层（可能是扫描件），需 OCR 处理")

    # 自动归纳页眉/页脚固定格式，按「位置 + 格式」与关系过滤
    header_specs, footer_specs = _detect_margin_lines(lines_by_page, page_count)
    lines = []
    for page_lines in lines_by_page:
        plen = len(page_lines)
        for li, (text, is_start, md_text, meta) in enumerate(page_lines):
            if _is_margin_line(li, plen, text, header_specs, footer_specs):
                continue
            lines.append((text, is_start, md_text, meta))

    # 两遍扫描识别编号标题：先按「段首行 + 后续续行」拼成完整段落，
    # 让句子形态判断基于完整文本（与 docx/txt 一致），输出仍按行、levels 与段首行一一对应。
    paras = []  # (完整段落文本, 签名, 视觉元数据)
    cur = None
    cur_meta = None
    for text, is_start, _md, meta in lines:
        clean = re.sub(r"\*{1,2}", "", text).strip()
        if clean == file_path.stem:
            continue
        if is_start:
            if cur is not None:
                paras.append((cur, _numbering_signature(cur), cur_meta))
            cur = clean
            cur_meta = meta
        elif cur is not None:
            cur = cur + " " + clean
    if cur is not None:
        paras.append((cur, _numbering_signature(cur), cur_meta))
    levels = _build_heading_levels(paras)
    title, levels = _pdf_headings(lines, paras, levels, file_path)

    out = [_build_doc_title(title, file_path)]
    idx = 0
    for text, is_start, md_text, _meta in lines:
        clean = re.sub(r"\*{1,2}", "", text).strip()
        if clean == file_path.stem:
            continue
        if not is_start:
            out.append(md_text)
            continue
        level = levels[idx]
        idx += 1
        if level == _SKIP:
            continue
        if level is not None:
            out.append(f"{'#' * (level + 1)} {text}")
        else:
            out.append(md_text)

    return "\n".join(out)