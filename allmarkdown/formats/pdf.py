"""pdf conversion: extract text via PyMuPDF, recognize headings by numbering signatures, auto-filter headers/page numbers.

Two table sources are supported:
  - docx/xlsx native structures are handled by their own format modules;
  - pdf has no native tables, so visual table detection uses PyMuPDF find_tables(),
    and detected tables are output in Markdown pipe format.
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
    """Produce three kinds of info from a single get_text('dict') call, avoiding repeated extraction:
    - line_ids: [(block_no, line_no, text)], for cross-page repeated-line (watermark/footer) recognition;
    - vertical_ids: {(block_no, line_no)}, vertical/rotated text lines;
    - spans: [(x0,y0,x1,y1,bold,italic,font,size)], for rich-text wrapping and visual decisions.

    block_no/line_no correspond one-to-one with get_text("words")'s (w[5], w[6]); font is lowercased,
    size is the span font size (pt).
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
    """Return the full tuple of the span covering point (cx, cy); return None if no match.

    Previously _format_words and _line_meta each linearly scanned spans by word center point;
    this is extracted into a shared lookup to remove the duplicated scanning.
    """
    for span in spans:
        sx0, sy0, sx1, sy1 = span[:4]
        if sx0 <= cx <= sx1 and sy0 <= cy <= sy1:
            return span
    return None


def _format_words_meta(words, spans) -> tuple[str, dict | None]:
    """Produce (formatted markdown, first-word visual metadata) in one pass, avoiding repeated span scans.

    Match span formatting by word center point and render markdown with **/*; consecutive words
    with identical formatting are merged into one fragment before wrapping (**bold text** rather
    than **bold** **text**); adjacent fragments with different formatting are still separated by a
    single space, so the unwrapped plain text matches the original per-word space join.
    Metadata is taken from the first word that matches a span (inline fonts are usually consistent);
    return None if no span matches.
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
            # The line-start x coordinate serves as an indent hint for TOC entry level parsing (left-aligned origin)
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
    """Return only the formatted markdown (no metadata), preserving the original signature for tests/external callers."""
    return _format_words_meta(words, spans)[0]


def _detect_gutters(words, page_width, bin_width=3.0):
    """Detect full-page "through white columns", returning the list of gutter center x coordinates (ascending).

    Discretize the x-axis into equal-width bins and count how many words cover each bin (coverage count);
    consecutive regions whose coverage is far below the peak (< 20% of peak) are candidate white columns.
    A real gutter must have text coverage on both sides with comparable widths (both > 20% of page width),
    which distinguishes page margins (single wide side) from tab alignment / paragraph indents (single
    narrow side), avoiding mistakenly splitting a single-column document.

    Left/right coverage widths are computed via "pre-sorted by left/right boundary + binary search",
    avoiding a full scan of all words per candidate column (O(candidate × words) reduced to O(words·log words)).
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

    # Pre-sort: left side = words whose right boundary <= x0, right side = words whose left boundary >= x1.
    # Combined with prefix min(x0)/suffix max(x1) arrays, binary search yields both side coverage widths in O(log n).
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
    """Rebuild visual lines per page: cluster by y coordinate first, then split into columns by x gaps within each line.

    Replaces PyMuPDF get_text("text") line splitting, solving "one visual line split into multiple lines
    due to scattered alignment (large gap between number and title)", and supports two-column documents.

    Returns (line text, is_para_start, formatted markdown, visual metadata). is_para_start means the visual
    line is the first line of some block (smallest line_no); heading recognition only happens at paragraph
    starts, avoiding false detection at body line-break starts. Line text is used for heading recognition/
    header filtering, formatted text is only used for body output, visual metadata (font/size/bold/italic)
    is used for heading visual-downgrade decisions.

    skip_rects: table-region bbox list; words inside are removed (tables are extracted separately by
        find_tables, avoiding duplicate output).
    skip_line_ids: set of (block_no, line_no) to filter (cross-page repeated watermark/footer lines);
        their words are removed, avoiding vertical/horizontal watermark fragments polluting line rebuild
        and body baseline statistics.
    tables: list of (table bbox, pipe-format md), interleaved with body lines by y.
    spans: this page's span visual info (produced once by _collect_page_text, avoiding repeated extraction).
    """
    words = page.get_text("words")
    if skip_rects:
        words = [w for w in words if not _word_in_rects(w, skip_rects)]
    if skip_line_ids:
        words = [w for w in words if (w[5], w[6]) not in skip_line_ids]
    if not words and not tables:
        return []
    gutters = _detect_gutters(words, page.rect.width)

    # The smallest line_no of each block (i.e. that block's first line)
    block_first_line = {}
    for w in words:
        block_no = w[5]
        line_no = w[6]
        if block_no not in block_first_line or line_no < block_first_line[block_no]:
            block_first_line[block_no] = line_no

    # Sort by (y0, x0) so words on the same line are adjacent
    words.sort(key=lambda w: (round(w[1], 1), w[0]))

    # Cluster into lines by y0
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

    # Within each line, split into columns by through-white columns (gutters); join words in x order within a column
    lines = []  # (line top y, line text, is_para_start, formatted markdown, visual metadata, column index)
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
    for bbox, table_md in (tables or []):
        col_idx = _bbox_col_index(bbox[0], bbox[2], gutters)
        lines.append((bbox[1], "", False, table_md, None, col_idx))
    # Two-column documents sort by "column first" (cross/left/right), avoiding left/right column lines
    # interleaving by y causing a left-column heading and right-column body continuation to be wrongly joined;
    # single-column documents keep pure y ordering.
    if gutters:
        lines.sort(key=lambda item: (item[5], item[0]))
    else:
        lines.sort(key=lambda item: item[0])
    return [(text, is_start, md, meta) for _y, text, is_start, md, meta, _ci in lines]


def _col_index(c, gutters) -> int:
    """Determine which column a line's words belong to: 0=cross-column (spans a gutter), 1=left, 2=right.

    Single-column (no gutter) is always 0. A cross-column line (title/author/abstract spanning the whole
    page) is when the line's x range covers any gutter center; otherwise decide by whether the line's
    x center is left/right of the first gutter.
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


def _bbox_col_index(x0, x1, gutters) -> int:
    """Determine which column a table bbox belongs to: 0=cross-column, 1=left, 2=right.

    Mirrors _col_index but accepts a horizontal extent (x0, x1) instead of a word list, so
    detected tables are placed in their real column instead of hard-coded column 0.
    """
    if not gutters:
        return 0
    for gx in gutters:
        if x0 < gx < x1:
            return 0
    cx = (x0 + x1) / 2
    return 1 if cx < gutters[0] else 2


def _word_in_rects(w, rects) -> bool:
    """Whether the word center point falls inside any rectangle (table region)."""
    cx = (w[0] + w[2]) / 2
    cy = (w[1] + w[3]) / 2
    for (x0, y0, x1, y1) in rects:
        if x0 <= cx <= x1 and y0 <= cy <= y1:
            return True
    return False


def _cross_page_repeated_line_ids(all_ids, page_count, min_ratio=0.8):
    """Recognize lines repeated across pages (watermark/footer), returning per-page (block_no, line_no) sets to filter.

    The signal is "the same line text repeats in enough pages", independent of text rotation, so both
    horizontal/vertical watermarks and footers are uniformly caught; normal body text would not repeat
    the same sentence on every page.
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


_MARGIN_WINDOW = 6  # header/footer candidate observation window: only count the first/last few lines of each page


def _norm_digits(text: str) -> str:
    """Replace consecutive digits with #, for cross-page comparison to auto-derive the page-number format."""
    return re.sub(r"\d+", "#", text)


def _collect_margin_patterns(candidate_windows, threshold):
    """Derive header/footer patterns from "per-page edge-window text".

    candidate_windows: one window per page (a list of that page's top/bottom few line texts).
    Two pattern kinds are derived, both requiring the cross-"page count" to reach threshold:
      - fixed: the original text repeats in enough pages (fixed text);
      - page : the original text varies but, after digit normalization, repeats across pages and contains # (page numbers, etc.).
    Does not rely on exact line-number correspondence, so it is compatible with odd/even mirroring,
    header line-count drift, and similar layouts.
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
    """Derive header/footer patterns: take each page's first/last _MARGIN_WINDOW line texts,
    derive fixed-text and page-number patterns by cross-page frequency, returning a pattern list
    (for matching/filtering by text).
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
    """A line is header/footer only if it falls in the header/footer window AND its text matches a derived pattern (AND relation)."""
    if li < _MARGIN_WINDOW and any(_match_margin_spec(spec, text) for spec in header_specs):
        return True
    from_bottom = plen - 1 - li
    if from_bottom < _MARGIN_WINDOW and any(_match_margin_spec(spec, text) for spec in footer_specs):
        return True
    return False


def _rect_overlap_ratio(a, b) -> float:
    """Overlap area of two bboxes / area of a, used to exclude image text boxes."""
    x0 = max(a[0], b[0])
    y0 = max(a[1], b[1])
    x1 = min(a[2], b[2])
    y1 = min(a[3], b[3])
    area = max(0.0, x1 - x0) * max(0.0, y1 - y0)
    total = abs((a[2] - a[0]) * (a[3] - a[1]))
    return area / total if total else 0.0


_X0_TOL = 3.0  # column left-edge alignment tolerance (pt), for column signatures across rows/pages


def _row_sig(cells) -> tuple:
    """Sorted unique left-edges (x0) of a row's non-empty cells, rounded to 0.1pt.

    Each row's non-empty cell x0 set is the row's column signature. A normal data row owns the full
    column grid; a merged title/header row (one value spanning several columns) yields a strict subset.
    """
    xs = []
    for c in cells:
        if c is not None:
            xs.append(round(c[0], 1))
    return tuple(sorted(set(xs)))


def _sig_subset(small, big) -> bool:
    """Whether every x0 in `small` matches some x0 in `big` within tolerance."""
    return all(any(abs(x - y) <= _X0_TOL for y in big) for x in small)


def _sig_eq(a, b) -> bool:
    """Whether two column signatures denote the same grid (same count, each x0 aligned within tolerance)."""
    return len(a) == len(b) and all(abs(x - y) <= _X0_TOL for x, y in zip(a, b))


def _align_row(cells, grid) -> list[str]:
    """Map a row's cells onto a fixed column grid by left-edge, concatenating cells that share a column."""
    out = [""] * len(grid)
    for c in cells:
        if c is None:
            continue
        x0, _x1, text = c
        if not text:
            continue
        idx = min(range(len(grid)), key=lambda j: abs(grid[j] - x0))
        if abs(grid[idx] - x0) > _X0_TOL:
            continue
        out[idx] = f"{out[idx]} {text}".strip() if out[idx] else text
    return out


def _split_table_rows(raw_rows):
    """Split one find_tables region into logical tables at column-boundary mutation points.

    find_tables often merges several logical tables on a page into one region and aligns every cell to a
    single global column grid; when the underlying columns change (e.g. an 8-column top-10 holder table
    followed by a 4-column unlimited-shares table) the shared grid drifts and produces empty columns.
    Each row's non-empty left-edges form a signature: a "grid" row owns its columns, while merged rows
    (a title spanning several columns) are subsets that attach to the nearest grid. Consecutive rows
    sharing a grid form one logical table, which is then rendered against that grid only.

    Returns a list of (grid_sig, rows); grid_sig is the sorted x0 tuple used to align the segment's cells.
    """
    n = len(raw_rows)
    if n == 0:
        return []
    sigs = [_row_sig(r) for r in raw_rows]
    # maximal signatures: a signature that is not a strict subset of a larger signature in the table
    maximal = []
    for s in sigs:
        if not s:
            continue
        if any(len(t) > len(s) and _sig_subset(s, t) for t in sigs):
            continue
        if s not in maximal:
            maximal.append(s)
    if not maximal:
        return []

    def owner(i):
        s = sigs[i]
        if not s:
            return None
        if s in maximal:
            return s
        # merged row: attach to the next grid superset (a title/header precedes its own data grid);
        # if none follows, attach to the previous grid superset.
        for j in range(i + 1, n):
            if sigs[j] in maximal and _sig_subset(s, sigs[j]):
                return sigs[j]
        for j in range(i - 1, -1, -1):
            if sigs[j] in maximal and _sig_subset(s, sigs[j]):
                return sigs[j]
        return s

    segments = []
    cur, cur_o = [], None
    for i in range(n):
        o = owner(i)
        if o is None:
            if cur_o is not None:
                cur.append(raw_rows[i])
            continue
        if cur_o is None or o == cur_o:
            cur.append(raw_rows[i])
            cur_o = o
        else:
            segments.append((cur_o, cur))
            cur, cur_o = [raw_rows[i]], o
    if cur:
        segments.append((cur_o, cur))
    return segments


def _flatten_subheaders(rows: list[list[str]]) -> list[list[str]]:
    """Fold a merged header + sub-header row pair into a single row.

    find_tables renders a merged header spanning N columns as 'value' + (N-1) empty cells, followed by
    a sub-header row filling those columns (e.g. the shareholding table's "质押、标记或冻结情况" spanning
    two columns with a "股份状态/数量" sub-header). Markdown pipes cannot express colspan, so fold each
    sub-header value into its parent header as 'parent-sub' and drop the sub-header row.

    Only a sub-header-shaped row triggers the fold: more than half of its cells are empty (a real data
    row rarely has a mostly-empty shape), which avoids merging ordinary data rows.
    """
    if len(rows) < 2:
        return rows
    out = []
    i = 0
    while i < len(rows):
        cur = list(rows[i])
        while i + 1 < len(rows):
            nxt = list(rows[i + 1])
            n = max(len(cur), len(nxt))
            cur = list(cur) + [""] * (n - len(cur))
            nxt = list(nxt) + [""] * (n - len(nxt))
            nonempty = [j for j in range(n) if nxt[j]]
            if not nonempty or len(nonempty) > n // 2:
                break
            # a parent header has at least as many named columns as the sub-header below it; a
            # single-value merged title (one non-empty cell + many empties) is not a parent header
            if len([j for j in range(n) if cur[j]]) < len(nonempty):
                break
            # every non-empty sub cell must sit in a gap (cur empty) or on a parent cell (cur non-empty)
            gaps = [j for j in nonempty if not cur[j]]
            if not gaps:
                break
            # map each gap column to the nearest non-empty parent to its left
            parent_map = {}
            ok = True
            for j in gaps:
                parent = None
                for k in range(j - 1, -1, -1):
                    if cur[k]:
                        parent = k
                        break
                if parent is None:
                    ok = False
                    break
                parent_map[j] = parent
            if not ok:
                break
            parent_text = {p: cur[p] for p in set(parent_map.values())}
            for j, parent in parent_map.items():
                cur[j] = f"{parent_text[parent]}-{nxt[j]}"
            for p, txt in parent_text.items():
                if nxt[p]:
                    cur[p] = f"{txt}-{nxt[p]}"
            i += 1
        out.append(cur)
        i += 1
    return out


def _region_is_figure(drawings, bbox) -> bool:
    """Whether a find_tables() region is a figure (diagram/plot) rather than a real table.

    A real table only has horizontal/vertical grid lines; a figure contains connecting lines/axes,
    i.e. bezier curves or non-axis-aligned line segments. A single diagonal header cell (1~2 diagonal
    lines) is still a table, hence the >= 3 diagonal-segment threshold.
    """
    diag = 0
    for d in drawings:
        dr = d["rect"]
        if not (dr[2] > bbox[0] and dr[0] < bbox[2] and dr[3] > bbox[1] and dr[1] < bbox[3]):
            continue
        for it in d["items"]:
            if it[0] == "c":
                return True
            if it[0] == "l":
                p1, p2 = it[1], it[2]
                if abs(p2.x - p1.x) >= 0.5 and abs(p2.y - p1.y) >= 0.5:
                    diag += 1
                    if diag >= 3:
                        return True
    return False


def _detect_tables(page) -> list[dict]:
    """Visual table detection: PyMuPDF find_tables() locates table regions, then rows are split into
    logical tables and rendered per table via cell bbox clip.

    Returns a list of {'bbox': (x0,y0,x1,y1), 'md': str, 'grid_sig': tuple}, one per logical table.
    find_tables relies on grid lines/background color to distinguish cells (borderless visual tables
    are only partially recognized, a known limitation). Cells are read by clipping the page text to each
    cell bbox (not tb.extract(), whose global column alignment drifts when a page merges tables of
    different column counts). Merged logical tables are split at column-boundary mutation points, so a
    continuation that does not reprint its header stays a data-only table (matching the previous page's
    grid signature) and a 4-column table is not rendered on an 8-column grid.
    """
    finder = None
    # Plain-text-page pre-check: very few vector graphics (path<=6 and no rectangle) cannot form a table grid,
    # so skip the expensive find_tables() directly (it applies a matrix transform to every character
    # internally, which is the main cost). The threshold comes from benchmark-document statistics:
    # plain-text pages have path<=6 and rect=0, table pages have path>=8.
    drawings = page.get_drawings()
    if not (len(drawings) <= 6 and not any(it[0] == "re" for d in drawings for it in d["items"])):
        finder = page.find_tables()
    tables = []
    if finder is None or not finder.tables:
        return tables
    img_rects = [i["bbox"] for i in page.get_image_info()]
    for tb in finder.tables:
        # Image text box: treat as an image (not a table) when the image covers most of the table region
        if any(_rect_overlap_ratio(tb.bbox, r) > 0.1 for r in img_rects):
            continue
        # Figure region (diagram/plot): its connecting lines/curves are not a table grid, skip it
        if _region_is_figure(drawings, tb.bbox):
            continue
        raw_rows = []
        for row in tb.rows:
            cells = []
            for c in row.cells:
                if c is None:
                    cells.append(None)
                else:
                    text = page.get_text("text", clip=(c[0], c[1], c[2], c[3])).strip()
                    cells.append((c[0], c[2], text))
            raw_rows.append(cells)
        if len(raw_rows) < 2:
            continue
        for grid_sig, seg in _split_table_rows(raw_rows):
            rows = [_align_row(r, grid_sig) for r in seg]
            if not any(c for row in rows for c in row):
                continue
            # Frame-style graphic: a too-low non-empty row ratio means there is only a frame with no data
            nonempty_rows = sum(1 for row in rows if any(c for c in row))
            if nonempty_rows < len(rows) / 2:
                continue
            rows = _flatten_subheaders(rows)
            md = _table_to_md(rows)
            if md:
                bbox = tb.bbox
                tables.append({'bbox': (bbox[0], bbox[1], bbox[2], bbox[3]), 'md': md, 'grid_sig': grid_sig})
    return tables


def _table_header(md: str) -> str:
    """First pipe row of a markdown table (the header row)."""
    return md.split("\n", 1)[0] if md else ""


def _strip_table_header(md: str) -> str:
    """Drop the header row and its separator line from a markdown table."""
    lines = md.split("\n")
    if len(lines) <= 2:
        return md
    return "\n".join(lines[2:])


def _strip_table_separator(md: str) -> str:
    """Drop the markdown header separator line only, keeping the header row.

    Used for a table continuation that does not reprint its header: the first line is a plain title
    (not the column names), so we keep it and only remove the `|---|` separator so the rows join the
    previous page's table without an extra header.
    """
    lines = md.split("\n")
    if len(lines) >= 2:
        second = lines[1].replace(" ", "")
        if second and set(second) <= {'|', '-', ':'}:
            return "\n".join([lines[0], *lines[2:]])
    return md


_SKIP = -1  # level placeholder for the main-title paragraph: already output as the document H1, so skip it during body rendering

# Paper-structure-specific words: standing alone on a line they are headings (abstract/acknowledgements/references etc.), not excluded as author lines
_PAPER_STRUCT_HEADINGS = {
    "abstract", "acknowledgements", "acknowledgment", "acknowledgments",
    "references", "appendix", "contents", "table of contents",
}


def _pdf_headings(lines, paras, levels, file_path):
    """Recognize the document main title, exclude author lines, and promote unnumbered visual headings.

    Paper-style PDF headings often have nothing to do with "numbering signatures" and need visual-feature
    supplements:
      1. consecutive "bold + font size clearly larger than body" paragraph-start lines at the document head -> main title (H1);
      2. bold short lines with an @-email line nearby -> author line, not a heading;
      3. bold, font size matching top-level numbered chapters, non-sentence-form paragraph-start lines -> unnumbered chapter headings.

    Returns (title, new_levels):
      title       the main-title text recognized in the document, or None if absent (fall back to file name);
      new_levels  one-to-one with paras; the main-title paragraph is marked _SKIP, unnumbered chapters are
                  marked with the corresponding level, the rest keep their original levels.
    """
    _, body_size = _body_baseline(paras)

    # 1. Level of bold top-level numbered chapters (num:0:*), used as the level for unnumbered headings
    top_level = None
    for (_text, sig, meta), lv in zip(paras, levels):
        if lv is None or not sig or not sig.startswith('num:0:'):
            continue
        if not isinstance(meta, dict) or not meta.get('bold'):
            continue
        if top_level is None:
            top_level = lv

    # 2. Main title: the first consecutive group of "bold + font size clearly larger than body" paragraph-start lines at the document head.
    #    First build a paragraph-start-line (lines index) -> paras index mapping, to skip the corresponding paragraph later.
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

    # 3. Author line: a bold short line with an @ email line nearby (within 2 paragraphs before/after)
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

    # 4. Promote unnumbered chapter headings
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

    # Mark main-title paragraphs to skip (not output again during body rendering)
    for i in title_para:
        new_levels[i] = _SKIP

    return title, new_levels


@register(".pdf")
def convert(file_path: Path, **options) -> str:
    """Extract PDF text via PyMuPDF, recognize numbered headings, output Markdown with #.

    PDF has no auto-numbering/heading styles, so headings rely on numbering signatures (第X章/第X条/Article N);
    rebuild visual lines by coordinates (restoring lines split by scattered alignment), auto-derive
    header/page-number fixed formats and filter them; scanned files (no text layer) raise an error
    suggesting OCR.
    """
    try:
        import pymupdf
    except ImportError:
        raise ImportError("pymupdf is not installed; run: pip install pymupdf")

    doc = pymupdf.open(str(file_path))
    try:
        page_count = doc.page_count
        # First pass: one extraction produces cross-page repeated-line ids, vertical-line ids, and span rich-text info
        page_data = [_collect_page_text(page) for page in doc]
        all_line_ids = [d[0] for d in page_data]
        skip_ids_by_page = _cross_page_repeated_line_ids(all_line_ids, page_count)
        vertical_ids_by_page = [d[1] for d in page_data]
        spans_by_page = [d[2] for d in page_data]
        # Second pass: rebuild visual lines, removing cross-page repeated watermark/footer words and vertical rotated annotations
        lines_by_page = []
        prev_last = None  # (grid_sig, header) of the previous page's last logical table, for continuation dedup
        for pno, page in enumerate(doc):
            tables = _detect_tables(page)  # [{'bbox', 'md', 'grid_sig'}]
            rects = [tb['bbox'] for tb in tables]
            table_blocks = []
            for idx, tb in enumerate(tables):
                md = tb['md']
                header = _table_header(md)
                # Only the first table of a page can continue the previous page's last table; a
                # matching column signature means they are the same logical table split across pages.
                if idx == 0 and prev_last is not None and _sig_eq(tb['grid_sig'], prev_last[0]):
                    if header == prev_last[1]:
                        md = _strip_table_header(md)      # reprinted header: drop the duplicate column row
                    else:
                        md = _strip_table_separator(md)   # no reprinted header: keep title, drop separator
                table_blocks.append((tb['bbox'], md))
            if tables:
                prev_last = (tables[-1]['grid_sig'], _table_header(tables[-1]['md']))
            lines_by_page.append(
                list(_rebuild_lines(page, spans_by_page[pno], skip_rects=rects, tables=table_blocks,
                                    skip_line_ids=skip_ids_by_page[pno] | vertical_ids_by_page[pno]))
            )
    finally:
        doc.close()

    # Scanned-file detection: almost no text layer (table text is counted, avoiding false positives for pure-table PDFs)
    if sum(len(text or md) for page in lines_by_page for text, _, md, _ in page) < 20:
        raise RuntimeError(f"{file_path.name} has no text layer (possibly a scanned document); OCR is required")

    # Auto-derive header/footer fixed formats, filter by "position + format" AND relation
    header_specs, footer_specs = _detect_margin_lines(lines_by_page, page_count)
    lines = []
    for page_lines in lines_by_page:
        plen = len(page_lines)
        for li, (text, is_start, md_text, meta) in enumerate(page_lines):
            if _is_margin_line(li, plen, text, header_specs, footer_specs):
                continue
            lines.append((text, is_start, md_text, meta))

    # Two-pass scan to recognize numbered headings: first merge "paragraph-start line + following
    # continuation lines" into a full paragraph, so sentence-form judgment is based on full text
    # (consistent with docx/txt); output is still per line, with levels one-to-one with paragraph-start lines.
    paras = []  # (full paragraph text, signature, visual metadata)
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