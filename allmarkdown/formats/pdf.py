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
    ContentBlock, _HEADING_EVIDENCE_MIN, _body_baseline, _build_doc_title,
    _build_heading_levels, _has_heading_number_prefix, _has_inline_emphasis,
    _has_structural_heading_role, _heading_evidence, _is_annex_boundary,
    _DocStats, _is_number_only_heading_label, _is_sentence_form, _numbering_signature,
    _render_content_blocks, _table_to_md,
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
    bold_chars = italic_chars = total_chars = 0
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
        n = len(w[4])
        total_chars += n
        if fmt[0]:
            bold_chars += n
        if fmt[1]:
            italic_chars += n
        if group and fmt != group_fmt:
            parts.append(_wrap(" ".join(group), *group_fmt))
            group = []
        group.append(w[4])
        group_fmt = fmt
    if group:
        parts.append(_wrap(" ".join(group), *group_fmt))
    # Emphasis is a property of the whole line, not of its first word: legal headings are often
    # "number + emphasized title" ("7. **Application to devices in Classes IIa**") or
    # "number + italic title" ("12.8. *Protection against ...*"), where the numbering label itself
    # is set upright. Judging by the first word alone would classify every such heading as plain
    # body text. A line counts as bold/italic only when most of its characters are, so an inline
    # emphasized phrase inside a body paragraph does not turn the paragraph into a heading.
    if meta is not None and total_chars:
        if bold_chars / total_chars >= 0.6:
            meta['bold'] = True
        if italic_chars / total_chars >= 0.6:
            meta['italic'] = True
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
    # A column layout has one gutter per column break, so at most two for the three-column
    # case this reader orders. Table grids also leave through-white column gaps, but a table
    # is a single block: ordering it column-first separates the cells of every row, so a page
    # with more gaps than a column layout can have is read as one column (pure y order).
    if len(gutters) > 2:
        return []
    return gutters


def _rebuild_lines(page, spans, y_threshold=8.0,
                   skip_rects=None, tables=None, skip_line_ids=None, figure_rects=None) -> list[ContentBlock]:
    """Rebuild visual lines per page: cluster by y coordinate first, then split into columns by x gaps within each line.

    Replaces PyMuPDF get_text("text") line splitting, solving "one visual line split into multiple lines
    due to scattered alignment (large gap between number and title)", and supports two-column documents.

    Returns ordered ``ContentBlock`` line records. Text lines carry paragraph/visual metadata;
    detected tables are atomic rendered blocks. A text line's ``is_paragraph_start`` means the visual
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
    figure_rects: bbox list of graphic blocks; a line lying fully inside one is figure content
        (diagram labels, chart axes) and is flagged in its metadata so it never becomes a heading.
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

    # Cluster into lines by y0. The group is anchored on its first word instead of the
    # previous word: neighbouring y values are chained (a word 5pt below the last one joins,
    # then one 5pt below that, ...), which in a two-column page accumulates into one group
    # spanning several lines of both columns and interleaves their words.
    ygroups = []
    cur, anchor = [], None
    for w in words:
        y = w[1]
        if anchor is None:
            cur = [w]
            anchor = y
        elif y - anchor <= y_threshold:
            cur.append(w)
        else:
            ygroups.append(cur)
            cur = [w]
            anchor = y
    if cur:
        ygroups.append(cur)

    # Within each line, split into columns by through-white columns (gutters); join words in x order within a column
    lines = []  # (line top y, kind, line text, is_para_start, markdown, metadata, column index)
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
            if figure_rects and meta is not None:
                lb = (c[0][0], min(w[1] for w in c), c[-1][2], max(w[3] for w in c))
                # A line belongs to a graphic region when it mostly lies inside it. Requiring full
                # containment misses the labels a figure is annotated with -- axis ticks, legend
                # entries and point labels sit just outside the strokes the region was measured
                # from -- while a long body line that merely crosses an embedded image covers only
                # a small fraction of its own area and is left as prose.
                if _line_inside_rect(lb, figure_rects):
                    meta['figure'] = True
            first_w = c[0]
            is_para_start = first_w[6] == block_first_line.get(first_w[5], first_w[6])
            col_idx = _col_index(c, gutters)
            if meta is not None:
                # Geometry is kept on the line so the heading evidence table can measure vertical
                # spacing and centring per paragraph instead of re-extracting page coordinates.
                meta['y0'] = min(w[1] for w in c)
                meta['y1'] = max(w[3] for w in c)
                meta['x0'] = c[0][0]
                meta['x1'] = c[-1][2]
                meta['page'] = page.number
                meta['col'] = col_idx
                meta['page_w'] = page.rect.width
                if col_idx == 1:
                    meta['col_x0'], meta['col_x1'] = 0.0, gutters[0]
                elif col_idx == 2:
                    meta['col_x0'], meta['col_x1'] = gutters[-1], page.rect.width
                else:
                    meta['col_x0'], meta['col_x1'] = 0.0, page.rect.width
            lines.append((top_y, "text", line, is_para_start, md_line, meta, col_idx))
    for bbox, table_md in (tables or []):
        col_idx = _bbox_col_index(bbox[0], bbox[2], gutters)
        lines.append((bbox[1], "rendered", "", False, table_md, {"bbox": bbox}, col_idx))
    # Two-column documents sort by "column first" (cross/left/right), avoiding left/right column lines
    # interleaving by y causing a left-column heading and right-column body continuation to be wrongly joined;
    # single-column documents keep pure y ordering.
    if gutters:
        lines.sort(key=lambda item: (item[6], item[0]))
    else:
        lines.sort(key=lambda item: item[0])
    return [
        ContentBlock(
            kind=kind, text=text, is_paragraph_start=is_start, markdown=md,
            metadata=meta or {},
        )
        for _y, kind, text, is_start, md, meta, _ci in lines
    ]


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
    text_pages = [[block.text for block in page if block.kind == "text"] for page in lines_by_page]
    top_windows = [page[:_MARGIN_WINDOW] for page in text_pages]
    bottom_windows = [page[-_MARGIN_WINDOW:] for page in text_pages]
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


_NUMERIC_SEG_RE = re.compile(r"^\$?-?[\d,]+(?:\.\d+)?%?$")


def _is_numeric_segment(text: str) -> bool:
    """Whether one text line inside a cell is a single number (allowing $ , . % decorations)."""
    return bool(_NUMERIC_SEG_RE.match(text.strip().replace(" ", "").replace("\u00a0", "")))


def _expand_stacked_rows(rows: list[list[str]]) -> list[list[str]]:
    """Recover row boundaries lost when the printed rule grid is coarser than the data records.

    A find_tables cell can hold several stacked text lines because the PDF draws a horizontal rule
    only every N records (e.g. one rule per three tax-table rows). Those lines are independent
    records, not wrapped text: they form a rectangular block whose numeric columns hold a number in
    every segment. A row is expanded only when that block shape holds, so wrapped prose and
    column-label rows (e.g. "$0 -" / "9,999", whose first segment is not a number) stay intact.
    The first row is the header and is never split.
    """
    if len(rows) < 2:
        return rows
    out = [rows[0]]
    for row in rows[1:]:
        segs = [cell.split("\n") for cell in row]
        counts = [len(s) for s in segs if len(s) > 1]
        n = counts[0] if counts and all(c == counts[0] for c in counts) else 0
        if n < 2:
            out.append(row)
            continue
        numeric_cols = sum(
            1 for s in segs
            if len(s) == n and all(x.strip() for x in s)
            and all(_is_numeric_segment(x) for x in s)
        )
        if numeric_cols < 2:
            out.append(row)
            continue
        for k in range(n):
            out.append([s[k].strip() if k < len(s) else "" for s in segs])
    return out


_FIGURE_MIN_AREA = 20000.0  # pt^2: smallest graphic block treated as a non-text region
_FIGURE_MAX_PAGE_RATIO = 0.45  # a cluster larger than this is page furniture, not a figure
_FIGURE_JOIN_PAD = 4.0  # pt: strokes of one figure are drawn separately, so neighbours this close join
_GRID_MIN_X = 3  # distinct vertical rule positions before a cluster reads as a table grid
_GRID_MIN_Y = 3  # distinct horizontal rule positions before a cluster reads as a table grid


def _rects_close(a, b, pad) -> bool:
    """Whether two (x0, y0, x1, y1) boxes touch or lie within `pad` of each other.

    PyMuPDF's Rect.intersects reports False for degenerate boxes, and figure strokes are exactly
    that (a rule has zero height, a tick has zero width), so the overlap test is done numerically.
    """
    return not (a[2] + pad <= b[0] or b[2] + pad <= a[0]
                or a[3] + pad <= b[1] or b[3] + pad <= a[1])


def _stroke_geom(item):
    """Return (bbox, vertical rule positions, horizontal rule positions, curved) for one drawing item."""
    if item[0] == "l":
        p1, p2 = item[1], item[2]
        box = (min(p1.x, p2.x), min(p1.y, p2.y), max(p1.x, p2.x), max(p1.y, p2.y))
        if abs(p2.y - p1.y) < 0.5:
            return box, (), (round(p1.y),), False
        if abs(p2.x - p1.x) < 0.5:
            return box, (round(p1.x),), (), False
        return box, (), (), True
    if item[0] == "re":
        r = item[1]
        return (r[0], r[1], r[2], r[3]), (round(r[0]), round(r[2])), (round(r[1]), round(r[3])), False
    pts = [p for p in item[1:] if hasattr(p, "x")]
    if not pts:
        return None, (), (), False
    box = (min(p.x for p in pts), min(p.y for p in pts),
           max(p.x for p in pts), max(p.y for p in pts))
    return box, (), (), True


def _line_inside_rect(box, rects, ratio=0.6) -> bool:
    """Whether a text-line box lies mostly inside one of the graphic-region boxes.

    Measured as the share of the line's own area that overlaps the region. A label placed on the
    axis of a plot overlaps the region's strokes almost entirely, whereas a body line running past
    a figure only clips it at one end.
    """
    lw, lh = box[2] - box[0], box[3] - box[1]
    if lw <= 0 or lh <= 0:
        return False
    area = lw * lh
    for r in rects:
        ox = min(box[2], r[2]) - max(box[0], r[0])
        oy = min(box[3], r[3]) - max(box[1], r[1])
        if ox > 0 and oy > 0 and (ox * oy) / area >= ratio:
            return True
    return False


def _detect_figure_rects(page, drawings=None, image_info=None) -> list:
    """Bboxes of graphic regions whose text is not body prose: table grids and figures.

    A grid-drawn table and a borderless diagram are both built from many small strokes, so
    find_tables misses them and their text ("3x3 max pool, stride 2") used to be read as a heading.
    Strokes are clustered by proximity and a cluster is kept only when it reads as a graphic region:
    an image, a curve/diagonal stroke (plot line, diagram arrow), or a rule lattice (at least three
    distinct vertical and three distinct horizontal rule positions). A box drawn around a paragraph
    only has the two border positions in each direction, so boxed body text is left alone and keeps
    its headings.
    """
    if drawings is None:
        drawings = page.get_drawings()
    if image_info is None:
        image_info = page.get_image_info()
    strokes = []
    for d in drawings:
        for item in d.get("items", ()):
            box, vx, hy, curved = _stroke_geom(item)
            if box is not None and (box[2] > box[0] or box[3] > box[1]):
                strokes.append((box, vx, hy, curved))
    for info in image_info:
        b = info["bbox"]
        strokes.append(((b[0], b[1], b[2], b[3]), (), (), True))
    if not strokes:
        return []

    pad = _FIGURE_JOIN_PAD
    clusters = []  # [x0, y0, x1, y1, vertical positions, horizontal positions, curved flag]
    for box, vx, hy, curved in strokes:
        for c in clusters:
            if _rects_close(c, box, pad):
                c[0] = min(c[0], box[0])
                c[1] = min(c[1], box[1])
                c[2] = max(c[2], box[2])
                c[3] = max(c[3], box[3])
                c[4].update(vx)
                c[5].update(hy)
                c[6] = c[6] or curved
                break
        else:
            clusters.append([box[0], box[1], box[2], box[3], set(vx), set(hy), curved])
    # Clusters merged in one pass can still touch each other; merge until stable.
    while True:
        joined = False
        out = []
        for c in clusters:
            for o in out:
                if _rects_close(o, c, pad):
                    o[0] = min(o[0], c[0])
                    o[1] = min(o[1], c[1])
                    o[2] = max(o[2], c[2])
                    o[3] = max(o[3], c[3])
                    o[4] |= c[4]
                    o[5] |= c[5]
                    o[6] = o[6] or c[6]
                    joined = True
                    break
            else:
                out.append(c)
        clusters = out
        if not joined:
            break

    page_area = page.rect.width * page.rect.height
    regions = []
    for c in clusters:
        area = (c[2] - c[0]) * (c[3] - c[1])
        if area < _FIGURE_MIN_AREA or area > page_area * _FIGURE_MAX_PAGE_RATIO:
            continue
        lattice = len(c[4]) >= _GRID_MIN_X and len(c[5]) >= _GRID_MIN_Y
        if c[6] or lattice:
            regions.append((c[0], c[1], c[2], c[3]))
    return regions


def _region_is_figure(drawings, bbox) -> bool:
    """Whether a find_tables() region is a figure (diagram/plot) rather than a real table.

    A real table only has horizontal/vertical grid lines; a figure contains connecting lines/axes.
    The signal is scale-invariant ink, not mere existence: a checkmark or arrow glyph drawn inside a
    table cell is small relative to the region, while chart curves/axes span it. Only drawings that
    are >=5% of the region's area and >=60% inside it count; the region is a figure when one such
    drawing covers half the region, three do, or three long diagonals do. A single diagonal header
    cell stays a table.
    """
    bw, bh = bbox[2] - bbox[0], bbox[3] - bbox[1]
    if bw <= 0 or bh <= 0:
        return False
    area = bw * bh
    ink_area = big = diag = 0
    for d in drawings:
        dr = d["rect"]
        inter_w = max(0.0, min(dr[2], bbox[2]) - max(dr[0], bbox[0]))
        inter_h = max(0.0, min(dr[3], bbox[3]) - max(dr[1], bbox[1]))
        d_area = max(0.0, dr[2] - dr[0]) * max(0.0, dr[3] - dr[1])
        if d_area < area * 0.05 or inter_w * inter_h < d_area * 0.6:
            continue
        if any(it[0] == "c" for it in d["items"]):
            big += 1
            ink_area += d_area
            continue
        for it in d["items"]:
            if it[0] == "l":
                p1, p2 = it[1], it[2]
                if abs(p2.x - p1.x) >= 0.5 and abs(p2.y - p1.y) >= 0.5:
                    # Glyph strokes inside cells are short; only a diagonal spanning a real part of
                    # the region (chart trend line / axis) counts.
                    span = max(abs(p2.x - p1.x) / bw, abs(p2.y - p1.y) / bh)
                    if span >= 0.15:
                        diag += 1
    return ink_area >= area * 0.5 or big >= 3 or diag >= 3


def _has_parallel_table_rules(drawings, page_rect, *, horizontal: bool) -> bool:
    """Whether sparse page drawings contain two overlapping long rules on one axis.

    This is only a cheap gate before ``find_tables``. It deliberately recognizes partial
    grids such as academic tables with horizontal rules but no vertical borders; the table
    finder still decides whether the lines and aligned text form an actual table.
    """
    page_span = page_rect.width if horizontal else page_rect.height
    min_span = max(24.0, page_span * 0.08)
    rules = []
    for drawing in drawings:
        for item in drawing.get("items", ()):
            if item[0] != "l":
                continue
            p1, p2 = item[1], item[2]
            dx, dy = abs(p2.x - p1.x), abs(p2.y - p1.y)
            if horizontal and dy <= 1.5 and dx >= 3.0:
                rules.append((round((p1.y + p2.y) / 2, 1), min(p1.x, p2.x), max(p1.x, p2.x)))
            elif not horizontal and dx <= 1.5 and dy >= 3.0:
                rules.append((round((p1.x + p2.x) / 2, 1), min(p1.y, p2.y), max(p1.y, p2.y)))

    # PDF generators may split one visible rule into several adjacent path segments.
    # Cluster those segments by position and compare their merged horizontal/vertical spans.
    rule_rows = []
    for position, start, end in sorted(rules):
        if rule_rows and abs(position - rule_rows[-1][0]) <= 2.0:
            rule_rows[-1][1].append((start, end))
        else:
            rule_rows.append([position, [(start, end)]])

    def _merge_intervals(intervals):
        merged = []
        for start, end in sorted(intervals):
            if merged and start <= merged[-1][1] + 2.0:
                merged[-1] = (merged[-1][0], max(merged[-1][1], end))
            else:
                merged.append((start, end))
        return merged

    for idx, (position, intervals) in enumerate(rule_rows):
        intervals = _merge_intervals(intervals)
        for other_position, other_intervals in rule_rows[idx + 1:]:
            if abs(position - other_position) <= 2.0:
                continue
            overlap = sum(
                max(0.0, min(end, other_end) - max(start, other_start))
                for start, end in intervals
                for other_start, other_end in _merge_intervals(other_intervals)
            )
            if overlap >= min_span:
                return True
    return False


def _long_horizontal_rule_ys(drawings, page_width, min_ratio=0.40):
    """Y-positions (merged within 2pt) of horizontal rules spanning >= min_ratio of the page width.

    Long full-width rules frame the body of a horizontal-rule-only table; borderless vertical columns
    inside that frame are then recovered from word alignment. Short decoration rules (underlines,
    partial header rules) are excluded so they do not widen the frame.
    """
    min_span = page_width * min_ratio
    raw = []
    for d in drawings:
        for it in d.get("items", ()):
            if it[0] != "l":
                continue
            p1, p2 = it[1], it[2]
            if abs(p2.y - p1.y) <= 1.5 and abs(p2.x - p1.x) >= min_span:
                raw.append(round((p1.y + p2.y) / 2, 1))
    if not raw:
        return []
    raw.sort()
    merged = []
    for pos in raw:
        if merged and pos - merged[-1] <= 2.0:
            continue
        merged.append(pos)
    return merged


def _render_rows_as_tables(raw_rows, bbox, drawings, img_rects) -> list[dict]:
    """Render raw_rows into table dicts, sharing one pipeline across both table sources.

    raw_rows is a list of rows; each cell is (x0, x1, text) or None. The same column-signature
    splitting, cell alignment, sub-header folding, and false-positive gates apply to find_tables
    output and to the borderless fallback, so the two paths cannot drift apart.
    """
    out = []
    if len(raw_rows) < 2:
        return out
    # Image text box: treat as an image (not a table) when the image covers most of the table region
    if any(_rect_overlap_ratio(bbox, r) > 0.1 for r in img_rects):
        return out
    # Figure region (diagram/plot): its connecting lines/curves are not a table grid, skip it
    if _region_is_figure(drawings, bbox):
        return out
    for grid_sig, seg in _split_table_rows(raw_rows):
        rows = [_align_row(r, grid_sig) for r in seg]
        if not any(c for row in rows for c in row):
            continue
        # Frame-style graphic: a too-low non-empty row ratio means there is only a frame with no data
        nonempty_rows = sum(1 for row in rows if any(c for c in row))
        if nonempty_rows < len(rows) / 2:
            continue
        # Boxed prose: a frame drawn around a paragraph yields one wide cell per line, so most
        # rows hold a single non-empty cell. A real table has at least two populated columns in
        # most of its rows (key/value tables included); a lone single-column table would fail
        # here too, but layout alone cannot tell it apart from framed text.
        multi_cell_rows = sum(1 for row in rows if sum(1 for c in row if c) >= 2)
        if multi_cell_rows < nonempty_rows / 2:
            continue
        rows = _flatten_subheaders(rows)
        rows = _expand_stacked_rows(rows)
        md = _table_to_md(rows)
        if md:
            out.append({'bbox': (bbox[0], bbox[1], bbox[2], bbox[3]), 'md': md, 'grid_sig': grid_sig})
    return out


_NUM_CELL_RE = re.compile(r"^\(?[-+]?[\$€£¥]?-?[\d,]*\.?\d+[)%]?[*†‡]?$")  # one numeric cell


def _is_numeric_cell(text: str) -> bool:
    """A table cell holding a single number, including currency, percent and accounting formats."""
    s = text.replace("\u00a0", " ").strip()
    s = re.sub(r"(?<=[\$€£¥(])\s+", "", s)   # "$ 1,234" -> "$1,234"
    s = re.sub(r"\s+(?=[)%*†‡])", "", s)      # "1,234 %" -> "1,234%"
    return bool(_NUM_CELL_RE.match(s))


def _cluster_xs(xs, tol):
    """Cluster 1-D coordinates into centers with single-linkage tolerance `tol` (running mean)."""
    xs = sorted(set(round(x, 1) for x in xs))
    out = []
    for x in xs:
        if out and x - out[-1] <= tol:
            k = len(out)
            out[-1] = (out[-1] * k + x) / (k + 1)
        else:
            out.append(x)
    return [round(c, 1) for c in out]


def _align_words(ws, anchors, axis):
    """Place a line's words on a column grid by their left (axis=0) or right (axis=2) edge."""
    out = [""] * len(anchors)
    for w in ws:
        idx = min(range(len(anchors)), key=lambda j: abs(anchors[j] - w[axis]))
        if abs(anchors[idx] - w[axis]) > _X0_TOL:
            continue
        out[idx] = f"{out[idx]} {w[4]}".strip() if out[idx] else w[4]
    return out


def _numeric_column_anchors(lines, total_lines):
    """Find numeric data columns and the edge (left/right) they align on.

    Numbers are left-aligned in some tables and right-aligned in others; clustering only the left
    edge splits one right-aligned column into several (shorter and longer values start at different
    x). Both edges are evaluated and the one yielding more numeric columns wins, ties keeping the
    left edge so existing left-aligned tables are unaffected.
    """
    best_axis, best_cols = 0, []
    for axis in (0, 2):
        count = {}
        for ws in lines:
            for x in set(round(w[axis], 1) for w in ws):
                count[x] = count.get(x, 0) + 1
        cols = _cluster_xs([x for x, c in count.items() if c >= 2], _X0_TOL)
        if len(cols) < 2:
            continue
        aligned = [_align_words(ws, cols, axis) for ws in lines]
        numeric = []
        for j in range(1, len(cols)):  # the leftmost stable column stays the label/row-number anchor
            vals = [row[j] for row in aligned if row[j]]
            if (vals and len(vals) / total_lines >= 0.25
                    and sum(1 for v in vals if _is_numeric_cell(v)) / len(vals) >= 0.55):
                numeric.append(cols[j])
        if len(numeric) > len(best_cols):
            best_axis, best_cols = axis, numeric
    return best_axis, best_cols


def _detect_borderless_tables(page, drawings, image_info=None, frame=None) -> list[dict]:
    """Fallback: detect horizontal-rule-framed tables whose vertical columns are text-aligned only.

    find_tables(use_layout=False) cannot see these because it needs vertical line segments to form
    cells. Here the column grid is recovered from the words themselves: columns that repeat across
    many rows are stable data columns, the leftmost stable column is the label/row-number anchor, and
    every word left of the first data column is folded into the label cell. Rows are word y-clusters
    inside the long horizontal-rule frame; wrapped/indented label continuations are merged back into
    their logical row. The whole frame renders as one table (not one fragment per row signature).

    `frame` (y_top, y_bottom) reuses the same reconstruction inside a region already localized by
    another detector (a find_tables cell grid that is coarser than the text rows); when it is None
    the frame is derived from the page's long horizontal rules.

    Conservative gates keep ordinary prose pages unaffected: this only runs when find_tables found
    nothing, the page has parallel long horizontal rules, and the recovered grid has at least one
    numeric data column with most rows holding two or more populated cells.
    """
    if frame is None:
        if not _has_parallel_table_rules(drawings, page.rect, horizontal=True):
            return []
        long_ys = _long_horizontal_rule_ys(drawings, page.rect.width)
        if len(long_ys) < 2:
            return []
        y_top, y_bottom = long_ys[0], long_ys[-1]
    else:
        y_top, y_bottom = frame
    if y_bottom - y_top < 20.0:
        return []
    words = page.get_text("words")
    in_region = [w for w in words if y_top <= (w[1] + w[3]) / 2 <= y_bottom]
    if len(in_region) < 6:
        return []
    img_rects = [i["bbox"] for i in (image_info or page.get_image_info())]
    # Cluster words into text lines by y-center (single linkage, 3.5pt); table rows are
    # typographically separated (>= ~6pt), so this groups one line without merging adjacent rows.
    in_region.sort(key=lambda w: (w[1] + w[3]) / 2)
    row_clusters = []
    for w in in_region:
        cy = (w[1] + w[3]) / 2
        if row_clusters and cy - row_clusters[-1][0] <= 3.5:
            ws = row_clusters[-1][1]
            ws.append(w)
            row_clusters[-1][0] = (row_clusters[-1][0] * (len(ws) - 1) + cy) / len(ws)
        else:
            row_clusters.append([cy, [w]])
    raw_lines = [sorted(ws, key=lambda w: w[0]) for _cy, ws in row_clusters]
    if len(raw_lines) < 3:
        return []
    n = len(raw_lines)
    # Numeric data columns are the stable column anchors; the edge they align on (left or right)
    # is chosen by whichever yields more such columns, so both left- and right-aligned numbers work.
    axis, num_x = _numeric_column_anchors(raw_lines, n)
    if not num_x:
        return []
    num_x.sort()
    # Words left of the first numeric column's left boundary belong to the label column.
    first_col_left = min(
        w[0] for ws in raw_lines for w in ws if abs(w[axis] - num_x[0]) <= _X0_TOL
    )
    split_x = first_col_left - 6.0
    label_left = min(w[0] for w in in_region)
    grid_x = [label_left] + num_x     # col0 = label, col1.. = numeric data columns
    # Align every line to the final [label, numeric...] grid.
    final_rows = []
    line_first_x = []
    for ws in raw_lines:
        row = [""] * len(grid_x)
        for w in ws:
            if w[0] < split_x:
                row[0] = f"{row[0]} {w[4]}".strip() if row[0] else w[4]
            else:
                idx = min(range(1, len(grid_x)), key=lambda j: abs(grid_x[j] - w[axis]))
                row[idx] = f"{row[idx]} {w[4]}".strip() if row[idx] else w[4]
        final_rows.append(row)
        line_first_x.append(ws[0][0] if ws else 1e9)
    # Keep lines that look like table rows: >=2 populated cells, at least one in a numeric column
    # (title/prose lines with no numbers are excluded and stay as body text).
    keep = [i for i, row in enumerate(final_rows)
            if sum(1 for c in row if c) >= 2 and any(row[j] for j in range(1, len(row)))]
    if len(keep) < 2:
        return []
    # Merge wrapped/indented continuations: a line whose first word starts >12pt past the label anchor
    # (e.g. "development loans10 ..." after "16 Construction and land") is folded into the row above.
    merged = []
    for i in keep:
        if merged and line_first_x[i] - label_left > 12.0:
            prev = merged[-1]
            for j, c in enumerate(final_rows[i]):
                if c:
                    prev[j] = f"{prev[j]} {c}".strip() if prev[j] else c
        else:
            merged.append(list(final_rows[i]))
    nonempty = [r for r in merged if any(c for c in r)]
    if len(nonempty) < 2:
        return []
    if sum(1 for r in nonempty if sum(1 for c in r if c) >= 2) < len(nonempty) / 2:
        return []
    bbox = (label_left, y_top, max(w[2] for w in in_region), y_bottom)
    if any(_rect_overlap_ratio(bbox, r) > 0.1 for r in img_rects) or _region_is_figure(drawings, bbox):
        return []
    md = _table_to_md(_expand_stacked_rows(nonempty))
    if not md:
        return []
    # grid_sig carries the column x-positions so a continuation on the next page can dedup its header.
    return [{'bbox': bbox, 'md': md, 'grid_sig': tuple(grid_x)}]


def _md_cell_count(tables) -> int:
    """Populated cells across rendered tables (header separator line excluded)."""
    return sum(
        1 for t in tables
        for line in t["md"].split("\n")[2:]
        for cell in line.strip().strip("|").split("|") if cell.strip()
    )


def _render_finder_tables(page, finder, drawings, image_info, img_rects) -> list[dict]:
    """Render every find_tables() region, refining coarser rule grids from the text rows."""
    tables = []
    for tb in (finder.tables if finder else []):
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
        rendered = _render_rows_as_tables(raw_rows, tb.bbox, drawings, img_rects)
        # Row-grid refinement: a cell holding several text lines while the table has few rows means
        # the printed rules are coarser than the data records (one rule per N rows). Rebuild rows and
        # columns from the words inside the same bbox, and keep the reconstruction only when it
        # recovers more populated cells; ordinary wrapped-text tables fail the line-count signal or
        # the reconstruction's numeric-column gate and stay on the original path.
        cell_lines = [len(c[2].split("\n")) for row in raw_rows for c in row if c and c[2]]
        # Only a gross mismatch qualifies: few rule rows holding many text lines each. Moderate
        # wrapping (a normal table with multi-line cells) stays on the finder grid.
        if (cell_lines and len(raw_rows) <= 4
                and sum(cell_lines) >= 8 * len(raw_rows)
                and max(cell_lines) >= 4):
            refined = _detect_borderless_tables(
                page, drawings, image_info, frame=(tb.bbox[1], tb.bbox[3]))
            if refined and _md_cell_count(refined) > _md_cell_count(rendered):
                rendered = refined
        tables.extend(rendered)
    return tables


def _detect_tables(page, drawings=None, image_info=None) -> list[dict]:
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
    # Skip the expensive table finder on sparse text pages only when the drawings also lack
    # plausible table rules. A small number of long parallel rules is enough to identify a
    # partial grid, including horizontal-rule-only tables with text-aligned columns.
    # use_layout=False: disable pymupdf 2.x's ONNX layout analyzer (BoxRFDGNN / TableGridExtractorV2 /
    # ImageFeatureExtractorV1), which adds ~200–500 ms per page with negligible improvement on
    # standard bordered tables. Borderless tables that would need the model are recovered by the
    # cheap word-alignment fallback _detect_borderless_tables() when find_tables finds nothing.
    if drawings is None:
        drawings = page.get_drawings()
    sparse_without_rects = len(drawings) <= 6 and not any(
        it[0] == "re" for d in drawings for it in d.get("items", ())
    )
    if not sparse_without_rects:
        finder = page.find_tables(use_layout=False)
    else:
        horizontal_rules = _has_parallel_table_rules(drawings, page.rect, horizontal=True)
        vertical_rules = _has_parallel_table_rules(drawings, page.rect, horizontal=False)
        if horizontal_rules and not vertical_rules:
            finder = page.find_tables(vertical_strategy="text", horizontal_strategy="lines", use_layout=False)
        elif vertical_rules and not horizontal_rules:
            finder = page.find_tables(vertical_strategy="lines", horizontal_strategy="text", use_layout=False)
        elif horizontal_rules or vertical_rules:
            finder = page.find_tables(use_layout=False)
    if image_info is None:
        image_info = page.get_image_info()
    img_rects = [i["bbox"] for i in image_info]
    tables = _render_finder_tables(page, finder, drawings, image_info, img_rects)
    # find_tables() found no region at all: try the cheap borderless reconstruction. Escalating to
    # the complementary finder strategies was measured separately and rejected: on this corpus it
    # returned no table the refinement path had not already recovered, while turning prose pages
    # with rules into false tables (census/1040es text-F1 regressions) and adding ~3s.
    if _md_cell_count(tables) == 0 and (finder is None or not finder.tables):
        tables = _detect_borderless_tables(page, drawings, image_info)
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

_SENTENCE_END = '.?!:;\u3002\uFF1F\uFF01\uFF1A'
# Words that may continue a wrapped heading line ("... of the Council", "... for BERT"); a
# following paragraph line that starts with one of them is title continuation, not a new sentence.
# Longest emphasized run still read as an inline heading rather than a wrapped heading fragment.
_INLINE_HEAD_MAX_CHARS = 40

_TITLE_CONNECTORS = {
    'a', 'an', 'and', 'as', 'at', 'by', 'for', 'from', 'in', 'into', 'of', 'on', 'or',
    'the', 'to', 'with', 'without', 'via', 'per', 'under', 'over', 'between', 'within',
}

# EU consolidated acts mark inserted/replaced text with editorial markers (BLACK RIGHT TRIANGLE,
# then a revision code, closed by BLACK LEFT TRIANGLE); they are not content and are stripped
# before heading/title recognition.
_EU_MARKER_RE = re.compile("[\u25B2\u25BA\u25BC\u25C4][A-Za-z0-9]*")


def _starts_sentence(text: str) -> bool:
    """Whether a line opens a new sentence instead of continuing a wrapped heading."""
    words = text.split()
    if len(words) < 4 or not text.rstrip().endswith('.'):
        return False
    return words[0].strip('.,:;()[]').lower() not in _TITLE_CONNECTORS


def _is_unfinished_line(text: str) -> bool:
    """Whether a line visibly breaks mid-phrase and is therefore continued on the next line.

    A wrapped heading line ends at the column edge, which shows up as an incomplete phrase:
    it stops on a connector ("... of the Council", "... for BERT"), on a hyphenated word, or
    inside an open bracket ("... (Full quality assurance"). A complete short phrase ("This is
    bold text", "Abstract") ends a heading and must not absorb the next emphasized line, which
    is how two independent emphasized headings stay apart.
    """
    t = text.strip()
    if not t:
        return False
    if t.endswith(('-', '\u2010', '\u00ad', '/', ',')):
        return True
    if t.count('(') > t.count(')') or t.count('[') > t.count(']'):
        return True
    last = t.split()[-1].strip('.,:;()[]"\'').lower()
    return last in _TITLE_CONNECTORS


_LEAD_EMPHASIS_RE = re.compile(r"^(\*\*\*|\*\*|\*)(?=\S)(.+?)(\*\*\*|\*\*|\*)")


_PARA_TERMINALS = ('.', ':', ';', '?', '!', '。', '：', '；', '？', '！')
_PARA_CLOSERS = '"\')]】”）』'


def _continues_paragraph(prev_text: str, text: str) -> bool:
    """Whether a line starting with ``text`` continues the sentence the previous line broke off.

    A PDF block is a layout unit, not a paragraph: a wrapped sentence is routinely cut into two
    blocks (a cover date line, the right column, the next page), which would read as two
    paragraphs. A line that starts in lower case after a line that stops without sentence
    punctuation is the visible sign of such a cut; a new paragraph opens with a capital.
    """
    if not text[:1].islower():
        return False
    prev = prev_text.rstrip().rstrip(_PARA_CLOSERS)
    return bool(prev) and not prev.endswith(_PARA_TERMINALS)


def _split_leading_emphasis(text: str, md_text: str):
    """Split a line that opens with an emphasized run from the body text that follows it.

    A heading and the first sentence of its paragraph are frequently set on one line
    ("Acknowledgements We are grateful to ..."), so the emphasis run alone marks the heading
    boundary. Returns (head, rest) when the line opens with an emphasized run and text follows,
    otherwise (None, None); the caller decides from the content whether it is a real heading.
    """
    m = _LEAD_EMPHASIS_RE.match(md_text.strip())
    if not m:
        return None, None
    head = m.group(2).strip()
    if not head or len(head) >= len(text):
        return None, None
    rest = text[len(head):].strip()
    if not rest:
        return None, None
    return head, rest


def _is_heading_remainder(head: str, rest: str) -> bool:
    """Whether an emphasized head plus trailing text is "heading + body sentence" rather than one phrase.

    The head must be a short phrase without sentence-final punctuation, and the remainder must read
    as running text (enough words, not opening on a title connector) so a heading whose own phrase
    wraps onto the next line is not mistaken for a heading plus body. A closing period is required
    only for a short remainder: two-column PDFs interleave columns, so a merged body paragraph
    often ends on a broken fragment and demanding a period there would swallow the heading back
    into the body.
    """
    if not head or len(head) > _INLINE_HEAD_MAX_CHARS or head.endswith(tuple(_SENTENCE_END)):
        return False
    # A bare numbering label ("Article 89", "12.9.") is not a heading on its own: its title follows
    # it and belongs to the heading, so the line must stay whole instead of being cut after the label.
    if _is_number_only_heading_label(head):
        return False
    words = rest.split()
    if len(words) < 4 or words[0].strip('.,:;()[]').lower() in _TITLE_CONNECTORS:
        return False
    return rest.rstrip().endswith('.') or len(rest) >= 60


def _merge_bold_block_lines(lines):
    """Merge consecutive same-size bold paragraph-start lines into one line.

    A paper heading that wraps across lines (an appendix title, or a chapter title broken at
    the column edge) is extracted as several paragraph starts with identical bold formatting.
    Treating them separately splits one heading into several and shifts the level of the
    following content, so the whole run is merged into a single line (and a single paragraph).
    Only adjacent lines are merged and the previous text must look unfinished (no sentence-final
    punctuation), so two independent headings separated by body text are never merged.
    """
    merged = []
    prev = None
    for line in lines:
        if line.kind != "text" or not line.text.strip():
            # Render-only content is a hard boundary between source text lines.
            merged.append(line)
            prev = None
            continue
        text = line.text
        is_start = line.is_paragraph_start
        md_text = line.markdown
        meta = line.metadata
        previous = merged[prev] if prev is not None else None
        if prev is not None and is_start and _has_inline_emphasis(meta) \
                and previous.kind == "text" \
                and (_has_inline_emphasis(previous.metadata)
                     or _is_number_only_heading_label(previous.text)):
            p_size = previous.metadata.get('size')
            size = meta.get('size')
            p_text = previous.text.rstrip()
            # A pure numbering label ("CHAPTER I", "Article 12") is complete by definition and
            # always takes its title from the next emphasized line; only a real text line has to
            # look unfinished before it may absorb the next line.
            prev_is_label = _is_number_only_heading_label(p_text)
            # A numbering label and its title are often typeset at different sizes (small-caps
            # "CHAPTER I" over a larger "General provisions"), so a label line is exempt from the
            # same-size test; a wrapped text line is not, because only identical typography
            # continues one heading across the column edge.
            same_size = bool(p_size and size and abs(p_size - size) <= max(0.3, p_size * 0.05))
            if ((prev_is_label or same_size)
                    and len(p_text) < 100 and len(p_text) + len(text) < 200
                    and not _has_heading_number_prefix(text.strip())
                    and not _starts_sentence(text)
                    and (prev_is_label or _is_unfinished_line(p_text)
                         or text.strip().startswith('('))):
                previous.text += ' ' + text
                previous.markdown += ' ' + md_text
                prev_meta = previous.metadata if isinstance(previous.metadata, dict) else {}
                new_meta = meta if isinstance(meta, dict) else {}
                merged_meta = dict(new_meta if not _has_inline_emphasis(prev_meta) else prev_meta)
                # A merged heading spans both source lines, so its vertical extent must cover the
                # first line's top and the last line's bottom; otherwise the gap measured above
                # the heading would be taken from the wrong line.
                for key, pick in (('y0', min), ('y1', max)):
                    a, b = prev_meta.get(key), new_meta.get(key)
                    if a is not None and b is not None:
                        merged_meta[key] = pick(a, b)
                    elif merged_meta.get(key) is None and b is not None:
                        merged_meta[key] = b
                previous.metadata = merged_meta
                continue
        merged.append(line)
        prev = len(merged) - 1 if ((is_start and _has_inline_emphasis(meta))
                                   or _is_number_only_heading_label(text)) else None
    return merged


_WORD_RE = re.compile(r"[A-Za-z\u00c0-\u024f\ufb00-\ufb06][A-Za-z\u00c0-\u024f\ufb00-\ufb06'-]*")
_LIGATURE_TRANS = str.maketrans({'ﬀ': 'ff', 'ﬁ': 'fi', 'ﬂ': 'fl',
                                 'ﬃ': 'ffi', 'ﬄ': 'ffl', 'ﬅ': 'st', 'ﬆ': 'st'})

# Cues for a hyphen that a line break happened to land on. A break splits one word far more
# often than it lands on a hyphen the author typed, so a hyphen is kept only when both halves
# read as a compound: the continuation is a whole word of the document and the stem is a prefix
# or a whole word that is not a function word. That keeps "high-level", "re-issued" and
# "task-specific" while still joining "re-" + "sult" and "in-" + "directly".
_HYPHEN_PREFIXES = frozenset(
    'anti bi co cross dis hyper inter macro micro mis multi non over post pre pseudo quasi '
    're self semi sub tri ultra un under well'.split())
_HYPHEN_FUNCTION_WORDS = frozenset(
    'a an and are as at be been being but by do does did for from had has have he her his i if '
    'in is it its no not of on or she so than that the their them then there these they this '
    'those to was we were what when which who will with you your'.split())


def _hyphen_tail(text):
    """Return (prefix, stem) when the text ends on a hyphenated word ("…x rep-").

    None when the text does not end on a hyphen, or when the hyphen follows a space: a lone
    "-" is a dash or an empty form field, not a broken word. The stem is scanned by
    ``str.isalnum`` rather than a character range so that typographic ligatures ("eﬃ") and
    digit stems ("P.L. 119-") are covered too.
    """
    stripped = text.rstrip()
    if not stripped.endswith('-'):
        return None
    i = len(stripped) - 1
    while i > 0 and stripped[i - 1].isalnum():
        i -= 1
    if i == len(stripped) - 1:
        return None
    return stripped[:i], stripped[i:-1]


def _word_head(text):
    """Return the leading alphanumeric run of the text, or None when it starts on punctuation."""
    i = 0
    while i < len(text) and text[i].isalnum():
        i += 1
    return text[:i] or None


def _norm_word(text):
    """Lower-case the text and fold typographic ligatures ("ﬁne" -> "fine") for lookup.

    A ligature inside a word ("speciﬁc", "ﬁne-tuning") otherwise splits the token in two and
    hides the word from the inventory, which is what a compound decision is read from.
    """
    return text.translate(_LIGATURE_TRANS).lower()


def _rejoin_hyphenated_lines(lines):
    """Rejoin a word that a line break split with a hyphen ("rep-" + "resentation").

    A PDF hyphenates a word that does not fit at the column edge, leaving the two halves as
    separate tokens: the sentence no longer reads verbatim and the reading-order chain stops
    at the hyphen. Whether the hyphen is a soft break or a real one ("token-free",
    "German-English", "1e-4") is decided by the document's own word inventory: the joined
    spelling wins when it occurs elsewhere, the hyphenated one when only that occurs. With
    neither spelling in the document, the halves decide: a capitalised, numeric, hyphenated
    or mid-compound continuation, or a whole word after a prefix or a full word, is a
    compound (kept); a lower-case tail after a function word or a short fragment is a soft
    break (dropped).

    The previous line is the one immediately before in reading order, so a word hyphenated
    at the bottom of one column and continued at the top of the next is still rejoined; only
    a figure label, which is placed by drawing region instead of text flow, is left alone.
    """
    words = set()
    prev_text = None
    for line in lines:
        if line.kind != "text":
            prev_text = None
            continue
        # The head of a line that continues a hyphenated word is that word's tail ("summa-" +
        # "tion"), and the trailing "-" token is its stem: neither is a word of its own, and
        # counting them is what makes such a break look like an author's compound.
        continued = prev_text is not None and _hyphen_tail(prev_text) is not None
        for index, token in enumerate(_WORD_RE.findall(line.text)):
            if token.endswith('-') or (index == 0 and continued):
                continue
            word = _norm_word(token)
            words.add(word)
            # A component of a hyphenated compound ("ﬁne" of "ﬁne-tuning") is a whole word too.
            words.update(part for part in word.split('-') if part)
        prev_text = line.text

    merged = []
    for line in lines:
        prev = merged[-1] if merged else None
        prev_meta = prev.metadata if prev is not None and isinstance(prev.metadata, dict) else {}
        meta = line.metadata if isinstance(line.metadata, dict) else {}
        if (prev is not None and prev.kind == "text" and line.kind == "text"
                and not prev_meta.get('figure') and not meta.get('figure')):
            split = _hyphen_tail(prev.text)
            part = _word_head(line.text)
            if split and part:
                stem = split[1]
                joined = _norm_word(stem + part)
                hyphenated = _norm_word(stem + '-' + part)
                if part[0].isdigit():
                    keep = True
                elif joined in words:
                    keep = False
                elif hyphenated in words:
                    keep = True
                else:
                    # Neither spelling occurs elsewhere in the document. A hyphen is kept when the
                    # continuation reads as a compound: capitalised or numeric ("Deeply-Supervised",
                    # "34-layer"), itself hyphenated ("English-" + "to-German"), reached mid-compound
                    # ("end-" + "to-end"), or a whole word of the document that follows a prefix or
                    # a whole word ("high-level", "re-issued", "task-specific"). After a function
                    # word or a fragment that is no word of its own it is the tail of one word
                    # instead ("re-" + "sult", "in-" + "directly", "al-" + "ready", "summa-" +
                    # "tion").
                    rest = line.text[len(part):]
                    stem_word = _norm_word(stem)
                    part_word = _norm_word(part)
                    stem_known = (stem_word in words
                                  or (stem_word in _HYPHEN_PREFIXES
                                      and stem_word not in _HYPHEN_FUNCTION_WORDS))
                    keep = (part[0].isupper() or part[0].isdigit() or stem[0].isdigit()
                            or (rest[:1] == '-' and rest[1:2].isalnum())
                            or split[0].rstrip().endswith('-')
                            or (stem_known and part_word in words))
                core = split[0] + (stem if keep else '')
                prev.text = core + line.text.strip()
                md = prev.markdown.rstrip()
                marks = md[len(md.rstrip('*')):]
                core_md = md.rstrip('*')
                if core_md.endswith('-'):
                    core_md = core_md if keep else core_md[:-1]
                    prev.markdown = core_md + line.markdown.strip() + marks
                else:
                    prev.markdown = md + line.markdown.strip()
                # The rejoin spans both source lines, so its vertical/horizontal extent must
                # cover the first line's top and the last line's bottom for the gap measured
                # before the following line to stay correct.
                for key, pick in (('y1', max), ('x1', max)):
                    a, b = prev_meta.get(key), meta.get(key)
                    if a is not None and b is not None:
                        prev_meta[key] = pick(a, b)
                continue
        merged.append(line)
    return merged


def _layout_context(lines):
    """Measure the document-level baselines the heading evidence table compares against.

    Returns body_font (dominant running-text font) plus stats, a _DocStats over the text lines,
    i.e. the document's own distributions of line length, line gap, line width, centring residual
    and font-size rank. It also annotates each line's metadata in place with the vertical gap before it and
    with the measured left/right bounds of the column it sits in: the gap only counts between two
    adjacent text lines of the same column and page, so a gap broken by a table or a figure is not
    mistaken for paragraph spacing, and the column bounds are measured from the running text
    rather than guessed from the page size.
    """
    from statistics import median

    text_lines = [line for line in lines
                  if line.kind == "text" and isinstance(line.metadata, dict)
                  and line.metadata.get('y0') is not None]
    body_font, _body_size = _body_baseline(
        [(line.text, None, line.metadata) for line in text_lines])

    prev = None
    for line in lines:
        if line.kind != "text" or not isinstance(line.metadata, dict) \
                or line.metadata.get('y0') is None:
            prev = None
            continue
        m = line.metadata
        if prev is not None and prev.get('page') == m.get('page') and prev.get('col') == m.get('col'):
            gap = m['y0'] - prev['y1']
            if gap > 0:
                m['gap_before'] = gap
        prev = m

    # Measured text-column bounds replace the page/gutter guess: the median left edge and right
    # edge of the running text are the column a centred heading is centred within.
    by_col = defaultdict(list)
    for m in (line.metadata for line in text_lines):
        by_col[m.get('col')].append(m)
    for col, metas in by_col.items():
        xs0 = [m['x0'] for m in metas if m.get('x0') is not None]
        xs1 = [m['x1'] for m in metas if m.get('x1') is not None]
        if xs0 and xs1:
            left, right = median(xs0), median(xs1)
            if right > left:
                for m in metas:
                    m['col_x0'], m['col_x1'] = left, right
    return {
        'body_font': body_font,
        'stats': _DocStats.from_paras([(line.text, None, line.metadata) for line in text_lines]),
    }


def _pdf_headings(lines, paras, levels, file_path, para_start, ctx=None):
    """Recognize the document main title, exclude author lines, and promote unnumbered visual headings.

    Paper-style PDF headings often have nothing to do with "numbering signatures" and need visual-feature
    supplements:
      1. consecutive paragraph-start lines set in a font size rank above the body at the
         document head -> main title (H1);
      2. bold short lines with an @-email line nearby -> author line, not a heading;
      3. bold, font size matching top-level numbered chapters, non-sentence-form paragraph-start lines -> unnumbered chapter headings.

    Returns (title, new_levels):
      title       the main-title text recognized in the document, or None if absent (fall back to file name);
      new_levels  one-to-one with paras; the main-title paragraph is marked _SKIP, unnumbered chapters are
                  marked with the corresponding level, the rest keep their original levels.

    para_start maps a paragraph-start line index to its paragraph index, as assembled by the caller; it is
    the only mapping consistent with paras, since paragraph starts that continue a sentence are folded.
    """
    # Body text baseline for title detection is measured on the body region only: annexes are
    # separate regions with their own typography (EU acts set annexes smaller than the main text),
    # so letting them into the statistics would make the running text size drift to the annex size.
    body_end = next((i for i, (text, sig, _m) in enumerate(paras) if _is_annex_boundary(text, sig)), len(paras))
    stats = _DocStats.from_paras(paras[:body_end])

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
    #    The line -> paragraph mapping is the caller's assembly: a paragraph-start line that continues
    #    the previous sentence was folded into it, so recounting paragraph starts here would shift every
    #    following index and mark the wrong paragraph as the title.
    line_para = para_start

    # Cover pages may open with a banner that is not the title ("Withdrawn NIST Technical Series
    # Publication"), so every consecutive large-font group among the leading paragraph starts
    # is a title candidate. "Large" is a typographic rank, not a ratio, so a 13.5pt title over 12pt
    # body qualifies in a document that only ever uses two sizes.
    #
    # The scan stops at the first full-length plain line after a candidate has been seen: that is
    # running text, and nothing past it is cover matter. A long line before any candidate does not
    # stop the scan, because cover pages routinely open with a notice or an attribution.
    #
    # A run only continues while the next line is not set smaller than the run so far. A title is
    # set at its largest size; a smaller emphasized line under it is the author line or a section
    # label, not more title. That keeps "Attention Is All You Need" from absorbing the author
    # list, while a series label set *below* the title ("NIST Special Publication 800-63-3" over
    # "Digital Identity Guidelines") still belongs to the same title block.
    title_runs = []
    run = None
    seen = 0
    # Bold is the document's emphasis channel whenever it uses one at all; only a document set
    # entirely without a bold face grades its headings by size alone, and only then may a rank
    # above the body stand in for the missing bold.
    uses_bold = any(isinstance(m, dict) and m.get('bold') for _t, _s, m in paras[:body_end])
    for li in sorted(line_para):
        seen += 1
        if seen > 20:
            break
        text, meta = lines[li].text, lines[li].metadata
        s = meta.get('size') if isinstance(meta, dict) else None
        clean = re.sub(r"\*{1,2}", "", text).strip()
        bold = isinstance(meta, dict) and bool(meta.get('bold'))
        # A structural label ("第一章 概述", "Article 5") is a chapter/article heading, never the
        # document title, so it cannot open a title block.
        sig = _numbering_signature(clean)
        # A title is the most emphasized text at the head of the document. Bold is the usual form
        # of that emphasis, but a document that grades its headings by size alone (no bold face
        # anywhere) still has a title: a rank above the body is itself the emphasis. Requiring
        # bold unconditionally rejected exactly those titles and fell back to the file name.
        if (sig and sig.startswith('struct:')) or not (s and stats.is_larger(s) and (bold or not uses_bold)):
            run = None
            if title_runs and stats.is_long(clean):
                break
            continue
        rank = stats.size_rank(s) or 0
        if run is not None and rank < run['rank']:
            run = None
        if run is None:
            run = {'parts': [], 'paras': [], 'size': 0.0, 'rank': rank, 'first': li}
            title_runs.append(run)
        run['parts'].append(clean)
        run['paras'].append(line_para[li])
        run['size'] = max(run['size'], s)
        run['rank'] = max(run['rank'], rank)
    title_parts = []
    title_para = set()
    if title_runs:
        # Highest rank first, then the block that carries the most text, then the earliest: a cover
        # banner set below the title loses on rank even when it is longer, and a reprinted title
        # loses to the first printing.
        best = max(title_runs, key=lambda r: (r['rank'], sum(len(p) for p in r['parts']), -r['first']))
        title_parts = best['parts']
        title_para = set(best['paras'])
    title = " ".join(title_parts).strip() if title_parts else None

    # Cover matter above the main title (notice banners, dates, URLs, series labels) is not body
    # content, and a reprinted cover page repeats the title text: neither may become a heading.
    if title and title_para:
        first_title_para = min(title_para)
        for i in range(first_title_para):
            levels[i] = None
        tparts = [p.strip() for p in (title_parts or [title]) if p.strip()]
        for i in range(first_title_para, min(len(paras), first_title_para + 20)):
            flat = re.sub(r"\s+", " ", paras[i][0]).strip()
            if flat and flat in tparts:
                title_para.add(i)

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
        if stats.is_long(text) or _is_sentence_form(text):
            continue
        if _has_structural_heading_role(text, "paper_header"):
            continue
        lo = max(0, i - 1)
        hi = min(n, i + 2)
        if any('@' in paras[j][0] for j in range(lo, hi)):
            author_para.add(i)

    # 4. Promote unnumbered headings by accumulated layout evidence (see _heading_evidence).
    #    Unnumbered lines have no numbering signature to lean on, so the decision rests on how the
    #    line is typeset: a font step above the body, emphasis, extra vertical space, centring, a
    #    short line that ends without sentence punctuation. Weak signals alone never qualify, and
    #    a document whose headings are all plain body-size text still gets promoted as long as the
    #    spacing/centring evidence is there -- the earlier "bold top-level chapter required" gate
    #    excluded exactly those documents.
    new_levels = list(levels)
    cover_para = set(range(min(title_para))) if title_para else set()
    base_ctx = dict(ctx or {})
    # Every signal is measured inside the region that sets the line: an annex is typeset in its
    # own font size (EU acts set annexes at 8.5pt under a 9.6pt body), so a document-wide
    # baseline would report the body text as "larger than body" whenever the annexes carry more
    # characters than the body does.
    bounds = [i for i, (text, sig, _m) in enumerate(paras) if _is_annex_boundary(text, sig)]
    region_starts = [0] + bounds
    region_stats = []
    for a, start in enumerate(region_starts):
        end = bounds[a] if a < len(bounds) else len(paras)
        region_stats.append(_DocStats.from_paras(paras[start:end]))
    for i, (text, sig, meta) in enumerate(paras):
        if i in title_para or i in author_para or i in cover_para:
            continue
        if sig is not None or new_levels[i] is not None:
            continue
        m = meta if isinstance(meta, dict) else {}
        item_ctx = dict(base_ctx)
        item_ctx['single_line'] = bool(m.get('single_line'))
        region = max(a for a, start in enumerate(region_starts) if start <= i)
        item_ctx['stats'] = region_stats[region]
        score, _signals = _heading_evidence(text, sig, meta, item_ctx)
        if score < _HEADING_EVIDENCE_MIN:
            continue
        new_levels[i] = top_level if top_level is not None else 1

    # Text inside a graphic block is figure content (diagram labels, chart ticks), not structure
    for i, (_text, _sig, meta) in enumerate(paras):
        if isinstance(meta, dict) and meta.get('figure'):
            new_levels[i] = None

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
            # Both detectors use the same page geometry. Read it once and share it instead
            # of querying PyMuPDF independently for tables and figure regions.
            drawings = page.get_drawings()
            image_info = page.get_image_info()
            tables = _detect_tables(page, drawings, image_info)  # [{'bbox', 'md', 'grid_sig'}]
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
                                    skip_line_ids=skip_ids_by_page[pno] | vertical_ids_by_page[pno],
                                    figure_rects=_detect_figure_rects(page, drawings, image_info)))
            )
    finally:
        doc.close()

    # Scanned-file detection: almost no text layer (table text is counted, avoiding false positives for pure-table PDFs)
    if sum(len(block.text or block.markdown)
           for page in lines_by_page for block in page) < 20:
        raise RuntimeError(f"{file_path.name} has no text layer (possibly a scanned document); OCR is required")

    # Auto-derive header/footer fixed formats, filter by "position + format" AND relation
    header_specs, footer_specs = _detect_margin_lines(lines_by_page, page_count)
    lines = []
    for page_lines in lines_by_page:
        plen = len(page_lines)
        for li, block in enumerate(page_lines):
            if block.kind == "text" and _is_margin_line(
                    li, plen, block.text, header_specs, footer_specs):
                continue
            lines.append(block)

    # Strip EU editorial insert/delete markers before any recognition step; a marker-only
    # line disappears and its successor inherits the paragraph start.
    cleaned = []
    carry_start = False
    for block in lines:
        t0 = _EU_MARKER_RE.sub('', block.text).strip()
        md0 = _EU_MARKER_RE.sub('', block.markdown).strip()
        if not t0:
            if md0:
                # Preserve render-only blocks even though they have no semantic text line.
                cleaned.append(ContentBlock(
                    kind="rendered", markdown=md0, metadata=block.metadata,
                ))
                carry_start = False
            else:
                # Marker-only text lines have no output payload; carry their paragraph start
                # to the next text line after removing the editorial marker.
                carry_start = carry_start or block.is_paragraph_start
            continue
        cleaned.append(ContentBlock(
            kind="text", text=t0, markdown=md0,
            is_paragraph_start=block.is_paragraph_start or carry_start,
            metadata=block.metadata,
        ))
        carry_start = False
    lines = cleaned

    # Merge a heading that wraps across lines into one logical line before paragraph building
    lines = _merge_bold_block_lines(lines)
    # Rejoin words the line break hyphenated, so the paragraph text reads as it was typeset
    lines = _rejoin_hyphenated_lines(lines)
    ctx = _layout_context(lines)

    # Two-pass scan to recognize numbered headings: first merge "paragraph-start line + following
    # continuation lines" into a full paragraph, so sentence-form judgment is based on full text
    # (consistent with docx/txt). The heading is then rendered with the full paragraph text, so a
    # heading whose tail lands on the next line is emitted whole instead of truncated.
    paras = []  # {'lines': line indices, 'text': full paragraph text, 'sig': signature, 'meta': visual metadata}
    cur = None
    for li, line in enumerate(lines):
        if line.kind != "text":
            # A render-only item is atomic content, not a continuation of the surrounding
            # paragraph. Keep it out of heading inference and close the current paragraph.
            cur = None
            continue
        clean = re.sub(r"\*{1,2}", "", line.text).strip()
        if not clean:
            # A line that renders to nothing (a stray emphasis marker over a bullet glyph) carries
            # no text, so it neither starts nor ends a paragraph: keep the current one open.
            continue
        if clean == file_path.stem:
            continue
        if line.is_paragraph_start:
            prev = lines[cur['lines'][-1]] if cur is not None else None
            prev_meta = prev.metadata if prev is not None else None
            prev_text = re.sub(r"\*{1,2}", "", prev.text).strip() if prev is not None else ""
            # A block boundary inside a sentence is a layout artifact, not a paragraph break:
            # keep it in the current paragraph unless the line is emphasized (that is a heading
            # or label opening a block of its own) or is set in another font size.
            if (prev is not None
                    and not (isinstance(prev_meta, dict) and prev_meta.get('bold'))
                    and (not isinstance(prev_meta, dict) or not isinstance(line.metadata, dict)
                         or prev_meta.get('size') == line.metadata.get('size'))
                    and _continues_paragraph(prev_text, clean)):
                cur['text'] = cur['text'] + " " + clean
                cur['lines'].append(li)
                continue
            cur = {'lines': [li], 'text': clean, 'sig': None, 'meta': line.metadata}
            paras.append(cur)
        elif cur is not None:
            cur['text'] = cur['text'] + " " + clean
            cur['lines'].append(li)
    # A bold heading line can share a PDF block with the body sentence below it ("Executive Summary"
    # + italic "This section is informative."), which would make the heading read as a sentence. An
    # emphasized first line followed by non-emphasized text is therefore split off as its own heading
    # paragraph, and the remainder stays body text.
    split_paras = []
    for para in paras:
        ls = para['lines']
        m0 = lines[ls[0]].metadata
        head, rest = _split_leading_emphasis(para['text'], lines[ls[0]].markdown)
        if head is not None and _has_inline_emphasis(m0) \
                and _is_heading_remainder(head, rest):
            split_paras.append({'lines': [ls[0]], 'text': head, 'sig': None,
                                'meta': {**m0, 'bold': True, 'italic': False}})
            split_paras.append({'lines': ls[0:1] + ls[1:], 'text': rest, 'sig': None,
                                'meta': {**m0, 'bold': False, 'italic': False}})
            continue
        if len(ls) >= 2:
            m1 = lines[ls[1]].metadata
            head = re.sub(r"\*{1,2}", "", lines[ls[0]].text).strip()
            rest = " ".join(re.sub(r"\*{1,2}", "", lines[k].text).strip() for k in ls[1:])
            if (_has_inline_emphasis(m0)
                    and _is_heading_remainder(head, rest)):
                split_paras.append({'lines': [ls[0]], 'text': head, 'sig': None, 'meta': m0})
                split_paras.append({
                    'lines': ls[1:],
                    'text': rest,
                    'sig': None,
                    'meta': m1,
                })
                continue
        split_paras.append(para)
    paras = split_paras

    for para in paras:
        para['sig'] = _numbering_signature(para['text'])
        if isinstance(para['meta'], dict):
            para['meta']['single_line'] = len(para['lines']) == 1
    para_tuples = [(para['text'], para['sig'], para['meta']) for para in paras]
    levels = _build_heading_levels(para_tuples)

    # A leading-emphasis split yields a head paragraph and a body paragraph that share the same
    # first line. Keep the head (lowest index) as the paragraph-start owner, otherwise the heading
    # text is treated as body and the whole line is emitted as plain text.
    para_start = {}
    for pi, para in enumerate(paras):
        para_start.setdefault(para['lines'][0], pi)
    title, levels = _pdf_headings(lines, para_tuples, levels, file_path, para_start, ctx)

    # Continuation lines resolve to the paragraph they belong to; a body paragraph split off the
    # head paragraph shares its first line, so only its tail lines are mapped here.
    line_owner = {li: pi for pi, para in enumerate(paras) for li in para['lines'][1:]}
    heading_tail = {li for pi, para in enumerate(paras) if levels[pi] is not None
                    for li in para['lines'][1:]}

    out = [ContentBlock(kind="markdown", markdown=_build_doc_title(title, file_path))]
    # A PDF paragraph is a block: its wrapped lines belong to the same block and are joined by a
    # soft line break, while the boundary between paragraphs is a block boundary. Emitting one
    # block per line instead would make every wrapped line its own paragraph. A line that visibly
    # continues the previous sentence (lower case after a line that stops without punctuation) is
    # part of that block too, whichever paragraph the split step filed it under.
    pending = None  # [paragraph index, markdown of the lines gathered so far, plain text of the last line]

    def _flush():
        nonlocal pending
        if pending is not None:
            out.append(ContentBlock(kind="markdown", markdown="\n".join(pending[1])))
            pending = None

    for li, line in enumerate(lines):
        if line.kind != "text":
            _flush()
            out.append(ContentBlock(kind="rendered", markdown=line.markdown,
                                    metadata=line.metadata))
            continue
        clean = re.sub(r"\*{1,2}", "", line.text).strip()
        if not clean or clean == file_path.stem or li in heading_tail:
            continue
        pi = para_start.get(li)
        if pi is None:
            pi = line_owner.get(li)
        if pi is None:
            _flush()
            out.append(ContentBlock(kind="markdown", markdown=line.markdown))
            continue
        level = levels[pi]
        if level == _SKIP:
            _flush()
            continue
        if level is not None:
            _flush()
            out.append(ContentBlock(kind="heading", text=paras[pi]['text'], level=level))
            continue
        if pending is not None and (pending[0] == pi or _continues_paragraph(pending[2], clean)):
            pending[1].append(line.markdown)
            pending[2] = clean
        else:
            _flush()
            pending = [pi, [line.markdown], clean]
    _flush()

    return _render_content_blocks(out)
