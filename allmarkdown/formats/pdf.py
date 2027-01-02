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


class _LayoutNode:
    """One atomic page-layout item: a text fragment (words sharing a visual line) or a rendered table."""

    __slots__ = ("x0", "y0", "x1", "y1", "kind", "words", "bbox", "md")

    def __init__(self, words=None, kind="text", bbox=None, md=None):
        self.kind = kind
        self.words = words or []
        self.md = md or ""
        if words:
            self.x0 = min(w[0] for w in words)
            self.y0 = min(w[1] for w in words)
            self.x1 = max(w[2] for w in words)
            self.y1 = max(w[3] for w in words)
        else:
            self.x0, self.y0, self.x1, self.y1 = bbox
        self.bbox = (self.x0, self.y0, self.x1, self.y1)


def _projection_gaps(intervals, min_gap):
    """Whitespace gaps between merged 1-D intervals, keeping gaps at least min_gap wide."""
    if not intervals:
        return []
    merged = []
    for a, b in sorted(intervals):
        if not merged or a > merged[-1][1] + 1e-6:
            merged.append([a, b])
        elif b > merged[-1][1]:
            merged[-1][1] = b
    return [
        (merged[i][1], merged[i + 1][0])
        for i in range(len(merged) - 1)
        if merged[i + 1][0] - merged[i][1] >= min_gap
    ]


def _node_text_stats(nodes):
    """Approximate word/character/multi-word-fragment counts for layout validation."""
    words = chars = multi = 0
    for n in nodes:
        if n.kind == "table":
            parts = n.md.split()
            words += len(parts)
            chars += len(n.md)
            if len(parts) >= 2:
                multi += 1
        else:
            words += len(n.words)
            chars += sum(len(w[4]) for w in n.words)
            if len(n.words) >= 2:
                multi += 1
    return words, chars, multi


def _node_row_count(nodes, line_h):
    """Number of visually distinct text rows in a layout subset."""
    centers = sorted((n.y0 + n.y1) / 2 for n in nodes if n.kind == "text")
    if not centers:
        return len(nodes)
    tol = max(2.0, line_h * 0.3)
    rows = []
    for cy in centers:
        if rows and abs(cy - rows[-1]) <= tol:
            continue
        rows.append(cy)
    return len(rows)


def _vertical_layout_cuts(nodes, page_width, line_h):
    """Valid side-by-side text-column cuts over a node region, widest gap first.

    A cut is accepted only when both sides carry multiple text rows overlapping in y, with real
    widths and text on each side. This rejects the false "gutter" a sparse single-column page
    leaves between staggered short blocks, and excludes leader-dot / field-value alignments.
    """
    if len(nodes) < 4:
        return []
    min_gap = max(5.0, line_h * 0.5)
    cuts = []
    for gx0, gx1 in _projection_gaps([(n.x0, n.x1) for n in nodes], min_gap):
        left = [n for n in nodes if n.x1 <= gx0 + 0.5]
        right = [n for n in nodes if n.x0 >= gx1 - 0.5]
        if len(left) < 2 or len(right) < 2:
            continue
        ly0 = min(n.y0 for n in left)
        ly1 = max(n.y1 for n in left)
        ry0 = min(n.y0 for n in right)
        ry1 = max(n.y1 for n in right)
        lh = ly1 - ly0
        rh = ry1 - ry0
        if lh < 1.2 * line_h or rh < 1.2 * line_h:
            continue
        ov = min(ly1, ry1) - max(ly0, ry0)
        if ov < line_h or ov < 0.45 * min(lh, rh):
            continue
        if _node_row_count(left, line_h) < 2 or _node_row_count(right, line_h) < 2:
            continue
        lw = gx0 - min(n.x0 for n in left)
        rw = max(n.x1 for n in right) - gx1
        if lw < page_width * 0.10 or rw < page_width * 0.10:
            continue
        lwds, lchars, lmulti = _node_text_stats(left)
        rwds, rchars, rmulti = _node_text_stats(right)
        if lwds < 4 or rwds < 4 or lchars < 25 or rchars < 25:
            continue
        if lmulti < 1 or rmulti < 1:
            continue
        cuts.append((gx1 - gx0, (gx0 + gx1) / 2, gx0, gx1, left, right))
    cuts.sort(key=lambda c: (-c[0], c[1]))
    return cuts


def _column_bands(nodes, page_width, line_h):
    """Group nodes into y-strips and return validated columnar bands as strip index ranges.

    Nodes are grouped into strips of y-overlapping rows. Consecutive strips whose x-gaps share a
    common gutter interval are chained into a candidate band, and only those candidates are
    validated by ``_vertical_layout_cuts``. This replaces the earlier recursive predicate that
    enumerated every horizontal subset of the region: on ordinary single-column pages a stray
    wide word gap armed the side-by-side probe and the subset search then ran tens of thousands
    of cut probes per page.
    """
    if len(nodes) < 4:
        return [], []
    min_gap = max(5.0, line_h * 0.5)
    strips = []  # [y0, y1, nodes] maximal y-overlapping runs
    for n in sorted(nodes, key=lambda n: n.y0):
        if strips and n.y0 <= strips[-1][1] + 0.5:
            strips[-1][1] = max(strips[-1][1], n.y1)
            strips[-1][2].append(n)
        else:
            strips.append([n.y0, n.y1, [n]])
    strip_gaps = [
        _projection_gaps([(n.x0, n.x1) for n in sn], min_gap)
        for _y0, _y1, sn in strips
    ]

    runs = []    # [start, end, (gutter_x0, gutter_x1)]
    active = []  # runs still extendable from the previous strip
    for i, gaps in enumerate(strip_gaps):
        nxt = []
        for g in gaps:
            best = None  # (shared width, run, intersected gutter)
            for r in active:
                lo, hi = max(r[2][0], g[0]), min(r[2][1], g[1])
                if hi - lo > 0.0 and (best is None or hi - lo > best[0]):
                    best = (hi - lo, r, (lo, hi))
            if best is None:
                run = [i, i, g]
                runs.append(run)
            else:
                run = best[1]
                run[1] = i
                run[2] = best[2]
            nxt.append(run)
        active = nxt

    bands = []
    for start, end, _gutter in runs:
        band_nodes = [n for k in range(start, end + 1) for n in strips[k][2]]
        if _vertical_layout_cuts(band_nodes, page_width, line_h):
            bands.append((start, end))
    return strips, bands


def _layout_partition(nodes, page_width, line_h, bounds, leaves):
    """Recursive XY-cut over fragments/tables, appending leaf (nodes, x-bounds) in reading order.

    Vertical cuts win whenever a region has real side-by-side columns; horizontal cuts are only
    taken at the widest vertical gap that leaves a columnar band entirely on one side, so ordinary
    paragraph spacing in a column never breaks its reading flow and full-width blocks stay
    separated from the bands around them.
    """
    if len(nodes) <= 1:
        if nodes:
            leaves.append((nodes, bounds))
        return
    cuts = _vertical_layout_cuts(nodes, page_width, line_h)
    if cuts:
        _, _gx, _gx0, _gx1, left, right = cuts[0]
        lb = (min(n.x0 for n in left), max(n.x1 for n in left))
        rb = (min(n.x0 for n in right), max(n.x1 for n in right))
        _layout_partition(left, page_width, line_h, lb, leaves)
        _layout_partition(right, page_width, line_h, rb, leaves)
        return
    strips, bands = _column_bands(nodes, page_width, line_h)
    if not bands:
        leaves.append((nodes, bounds))
        return
    min_hgap = max(0.2, line_h * 0.02)
    gaps = [
        (strips[k + 1][0] - strips[k][1], k)
        for k in range(len(strips) - 1)
        if strips[k + 1][0] - strips[k][1] >= min_hgap
    ]
    if not gaps:
        leaves.append((nodes, bounds))
        return
    min_band_end = min(end for _start, end in bands)
    max_band_start = max(start for start, _end in bands)
    for _width, k in sorted(gaps, key=lambda g: (-g[0], g[1])):
        if min_band_end <= k or max_band_start >= k + 1:
            top = [n for j in range(0, k + 1) for n in strips[j][2]]
            bot = [n for j in range(k + 1, len(strips)) for n in strips[j][2]]
            _layout_partition(top, page_width, line_h, bounds, leaves)
            _layout_partition(bot, page_width, line_h, bounds, leaves)
            return
    leaves.append((nodes, bounds))


def _rebuild_lines(page, spans, y_threshold=8.0,
                   skip_rects=None, tables=None, skip_line_ids=None, figure_rects=None,
                   words=None) -> list[ContentBlock]:
    """Rebuild visual lines per page and order them by recursive XY-cut of the page layout.

    Words are first grouped into visual-line fragments and tables into atomic nodes, then the page
    is partitioned into column/band regions: real side-by-side column gutters split first (left to
    right), and full-width blocks split horizontal bands so mixed layouts (a wide title/worksheet
    over local two- or three-column text, or full-width figures between column bands) read in the
    visually correct order. Leaves are rebuilt into lines and rendered blocks in y order.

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
    words: this page's get_text("words") result when the caller already extracted it (shared with
        table detection to avoid a second extraction pass per page).
    """
    if words is None:
        words = page.get_text("words")
    else:
        words = list(words)
    if skip_rects:
        words = [w for w in words if not _word_in_rects(w, skip_rects)]
    if skip_line_ids:
        words = [w for w in words if (w[5], w[6]) not in skip_line_ids]
    if not words and not tables:
        return []

    # Tight-leading pages (forms often set 12pt lines at ~8pt pitch) break the fixed 8pt line
    # threshold, merging two adjacent text lines into one y-group. Scale the threshold with the
    # measured word height so lines separate while words on one baseline (including superscripts) stay.
    word_heights = [w[3] - w[1] for w in words if w[3] > w[1]]
    word_h = _median(word_heights) if word_heights else 10.0
    y_thr = min(y_threshold, max(2.5, word_h * 0.75))
    frag_gap = max(5.0, word_h * 0.6)

    # The smallest line_no of each block (i.e. that block's first line)
    block_first_line = {}
    for w in words:
        block_no = w[5]
        line_no = w[6]
        if block_no not in block_first_line or line_no < block_first_line[block_no]:
            block_first_line[block_no] = line_no

    # Sort by (y0, x0) so words on the same visual line are adjacent.
    words.sort(key=lambda w: (round(w[1], 1), w[0]))
    ygroups = []
    cur, anchor = [], None
    for w in words:
        y = w[1]
        if anchor is None:
            cur = [w]
            anchor = y
        elif y - anchor <= y_thr:
            cur.append(w)
        else:
            ygroups.append(cur)
            cur = [w]
            anchor = y
    if cur:
        ygroups.append(cur)

    # Split every visual line into fragments at large horizontal gaps; fragments on one line are
    # rejoined inside a leaf, while fragments separated into columns by the layout tree follow
    # their own column's reading order. Leader dots ("....." between a label and its page/line
    # reference) are punctuation gaps, not column gutters: keep the whole leader-connected span
    # in one fragment so dot runs and right-aligned references never masquerade as a column.
    def _is_leader_word(text):
        stripped = text.strip()
        return bool(stripped) and all(ch in ".\u2026\u00b7" for ch in stripped)

    nodes = []
    for g in ygroups:
        g.sort(key=lambda w: w[0])
        fc = []
        last_x1 = None
        for w in g:
            gap = w[0] - last_x1 if last_x1 is not None else 0.0
            leader_join = fc and (_is_leader_word(w[4]) or _is_leader_word(fc[-1][4]))
            if fc and gap >= frag_gap and not leader_join:
                nodes.append(_LayoutNode(words=fc))
                fc = [w]
            else:
                fc.append(w)
            last_x1 = w[2]
        if fc:
            nodes.append(_LayoutNode(words=fc))
    for bbox, table_md in (tables or []):
        nodes.append(_LayoutNode(kind="table", bbox=bbox, md=table_md))

    page_w = page.rect.width
    line_h = word_h or 10.0
    if nodes:
        root_bounds = (min(n.x0 for n in nodes), max(n.x1 for n in nodes))
    else:
        root_bounds = (0.0, page_w)
    leaves = []
    _layout_partition(nodes, page_w, line_h, root_bounds, leaves)

    lines = []  # (leaf_index, top y, kind, text, is_para_start, markdown, metadata)
    for leaf_idx, (leaf_nodes, bounds) in enumerate(leaves):
        frags = [n for n in leaf_nodes if n.kind == "text"]
        tables_in_leaf = [n for n in leaf_nodes if n.kind == "table"]
        frags.sort(key=lambda n: (round(n.y0, 1), n.x0))
        leaf_entries = []
        lcur, lanchor = [], None
        line_groups = []
        for n in frags:
            y = n.y0
            if lanchor is None:
                lcur = [n]
                lanchor = y
            elif y - lanchor <= y_thr:
                lcur.append(n)
            else:
                line_groups.append(lcur)
                lcur = [n]
                lanchor = y
        if lcur:
            line_groups.append(lcur)
        for group in line_groups:
            c = sorted((w for n in group for w in n.words), key=lambda w: (w[0], w[1]))
            if not c:
                continue
            top_y = min(w[1] for w in c)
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
            if meta is not None:
                # Geometry is kept on the line so the heading evidence table can measure vertical
                # spacing and centring per paragraph instead of re-extracting page coordinates.
                meta['y0'] = min(w[1] for w in c)
                meta['y1'] = max(w[3] for w in c)
                meta['x0'] = c[0][0]
                meta['x1'] = c[-1][2]
                meta['page'] = page.number
                meta['col'] = leaf_idx
                meta['page_w'] = page_w
                meta['col_x0'], meta['col_x1'] = bounds
            leaf_entries.append((top_y, "text", line, is_para_start, md_line, meta))
        for n in tables_in_leaf:
            leaf_entries.append((n.y0, "rendered", "", False, n.md, {"bbox": n.bbox}))
        leaf_entries.sort(key=lambda item: item[0])
        for top_y, kind, text, is_start, md, meta in leaf_entries:
            lines.append((leaf_idx, top_y, kind, text, is_start, md, meta))
    return [
        ContentBlock(
            kind=kind, text=text, is_paragraph_start=is_start, markdown=md,
            metadata=meta or {},
        )
        for _leaf, _y, kind, text, is_start, md, meta in lines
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


_X0_TOL = 3.0  # column alignment tolerance (pt), for column signatures across rows/pages


def _row_sig(cells) -> tuple:
    """Sorted unique horizontal cell centers of a row's non-empty cells, rounded to 0.1pt.

    Cell centers (rather than left edges) stay stable when find_tables emits both a merged cell and
    its covered sub-cells or places a cell on an outer border that includes a narrow spacer column:
    both boxes are centered on the same table column. A normal data row owns the full column grid;
    a merged title/header row (one value spanning several columns) yields a strict subset.
    """
    xs = []
    for c in cells:
        if c is not None and c[2].strip():
            xs.append(round((c[0] + c[1]) / 2, 1))
    return tuple(sorted(set(xs)))


def _cell_maps_to_grid(cell, grid) -> bool:
    """Whether a cell's horizontal interval covers at least one column anchor in `grid`."""
    x0, x1, _text = cell
    return any(x0 - _X0_TOL <= g <= x1 + _X0_TOL for g in grid)


def _row_maps_to_grid(row, grid) -> bool:
    """Whether every non-empty cell of a row maps onto some column anchor of `grid`."""
    cells = [c for c in row if c is not None and c[2].strip()]
    return bool(cells) and all(_cell_maps_to_grid(c, grid) for c in cells)


def _sig_subset(small, big) -> bool:
    """Whether every x0 in `small` matches some x0 in `big` within tolerance."""
    return all(any(abs(x - y) <= _X0_TOL for y in big) for x in small)


def _align_row(cells, grid) -> list[str]:
    """Map a row's cells onto fixed column centers, concatenating cells sharing a column.

    Cells align by their horizontal center, which is stable for merged cells and their narrower
    sub-cells. A spanning cell whose center falls between columns falls back to the leftmost grid
    anchor covered by its span.
    """
    out = [""] * len(grid)
    for c in cells:
        if c is None:
            continue
        x0, x1, text = c
        if not text.strip():
            continue
        center = (x0 + x1) / 2
        idx = min(range(len(grid)), key=lambda j: abs(grid[j] - center))
        if abs(grid[idx] - center) > _X0_TOL + 1.0:
            covered = [j for j, gc in enumerate(grid) if x0 - _X0_TOL <= gc <= x1 + _X0_TOL]
            if not covered:
                continue
            idx = covered[0]
        out[idx] = f"{out[idx]} {text}".strip() if out[idx] else text
    return out


def _drop_nested_cells(row):
    """Remove duplicate cells created by a merged cell overlapping its own sub-cells.

    find_tables emits both the spanning merged cell and the narrower cells it covers (same text)
    for a colspan; keeping both duplicates text and creates phantom columns in the grid signature.
    Keep the narrower inner cell (it sits on the regular column grid) and drop the outer container.
    """
    valid = [
        i for i, c in enumerate(row)
        if c is not None and c[2].strip() and c[1] - c[0] > 1.0
    ]
    drop = set()
    for a in valid:
        ca = row[a]
        wa = ca[1] - ca[0]
        for b in valid:
            if a == b:
                continue
            cb = row[b]
            wb = cb[1] - cb[0]
            if wb > wa + 0.5 and cb[0] <= ca[0] + 0.5 and cb[1] >= ca[1] - 0.5:
                drop.add(b)
            elif (abs(wa - wb) <= 0.5 and abs(ca[0] - cb[0]) <= 0.5
                  and abs(ca[1] - cb[1]) <= 0.5 and a < b):
                drop.add(b)
    if not drop:
        return row
    return [None if i in drop else c for i, c in enumerate(row)]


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

    def row_cells(row):
        return [c for c in row if c is not None and c[2].strip() and c[1] - c[0] > 1.0]

    def spans_grid(row, grid_cells):
        """Whether every cell in row is a contiguous union of columns from grid_cells."""
        cells = row_cells(row)
        if not cells or len(grid_cells) <= len(cells):
            return False
        gx0 = [c[0] for c in grid_cells]
        gx1 = [c[1] for c in grid_cells]

        def has_boundary(value, edges):
            return any(abs(value - edge) <= _X0_TOL for edge in edges)

        for c in cells:
            if not has_boundary(c[0], gx0) or not has_boundary(c[1], gx1):
                return False
        return True

    counts = Counter(s for s in sigs if s)
    # A candidate grid is a row with at least two cells that is not itself a merged row over a
    # wider grid (a merged cell's edges coincide with column boundaries of the grid it spans).
    unique_sigs = [s for s in counts if len(s) >= 2]
    rep_cells = {}
    for s, row in zip(sigs, raw_rows):
        if s in counts and s not in rep_cells and len(s) >= 2:
            rep_cells[s] = row_cells(row)
    filtered_sigs = [
        s for s in unique_sigs
        if not any(
            other != s and spans_grid(raw_rows[sigs.index(s)], rep_cells[other])
            for other in unique_sigs
        )
    ]
    # Maximal signatures: a signature that is not a strict subset of a larger signature in the
    # table. A signature seen once outside the main grids is usually a merged title/spanning row,
    # so repeated signatures define grids when any exist; fall back to all remaining signatures.
    grid_sigs = [s for s in filtered_sigs if counts[s] >= 2]
    if not grid_sigs:
        grid_sigs = filtered_sigs or list(counts)
    maximal = []
    for s in grid_sigs:
        if any(len(t) > len(s) and _sig_subset(s, t) for t in grid_sigs):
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
        # merged/subset row: attach to the next grid superset (a title/header precedes its own data
        # grid); if none follows, attach to the previous grid superset.
        for j in range(i + 1, n):
            if sigs[j] in maximal and _sig_subset(s, sigs[j]):
                return sigs[j]
        for j in range(i - 1, -1, -1):
            if sigs[j] in maximal and _sig_subset(s, sigs[j]):
                return sigs[j]
        # Spanning merged row: its cell centers need not match one column center, but each cell
        # interval covers one or more column anchors of the grid it belongs to.
        for j in range(i + 1, n):
            if sigs[j] in maximal and _row_maps_to_grid(raw_rows[i], sigs[j]):
                return sigs[j]
        for j in range(i - 1, -1, -1):
            if sigs[j] in maximal and _row_maps_to_grid(raw_rows[i], sigs[j]):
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
    in_header = True
    while i < len(rows):
        cur = list(rows[i])
        if in_header:
            folded = False
            while i + 1 < len(rows):
                nxt = list(rows[i + 1])
                n = max(len(cur), len(nxt))
                cur = list(cur) + [""] * (n - len(cur))
                nxt = list(nxt) + [""] * (n - len(nxt))
                nonempty = [j for j in range(n) if nxt[j]]
                if not nonempty:
                    break
                gaps = [j for j in nonempty if not cur[j]]
                if not gaps:
                    break
                cur_count = len([j for j in range(n) if cur[j]])
                # A parent header row must carry labels across a reasonable share of the table
                # width. Otherwise one title/footer cell spanning most columns would be copied
                # into every child column, duplicating long prose across the header.
                if cur_count * 3 < n:
                    break
                # Sparse-subheader shape: merged parent columns with fewer sub-labels underneath.
                sparse_subheader = (
                    len(nonempty) <= n // 2 and cur_count >= len(nonempty)
                )
                # Multi-level header: parent cells with empty gap columns followed by sub-labels
                # filling those gaps. Numeric sub-cells indicate a data row instead.
                multi_level_header = (
                    cur_count >= 2
                    and len(nonempty) < n
                    and not any(
                        all(
                            _is_numeric_segment(seg.strip()) or _is_numeric_cell(seg.strip())
                            for seg in nxt[j].split("\n") if seg.strip()
                        )
                        for j in nonempty
                    )
                )
                if not (sparse_subheader or multi_level_header):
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
                folded = True
            # A single spanning title row can precede the real column headers; otherwise the first
            # row that does not fold ends the leading header block, so data rows are never folded.
            cur_nonempty = [c for c in cur if c]
            if not folded and len(cur_nonempty) > 1:
                in_header = False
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
    return [rect for rect, _grid in _detect_graphic_regions(page, drawings, image_info)]


def _detect_graphic_regions(page, drawings=None, image_info=None) -> list:
    """Graphic regions with a flag telling a pure rule lattice (a table grid) from a figure.

    Some generators draw table rules as thin one-pixel images; those are rules, not pictures, so
    a thin axis-aligned image bar feeds the vertical/horizontal rule positions. A region is a table
    grid only when it is a lattice with no real curve/diagonal stroke (a chart with grid lines
    still has its plot curve and stays a figure).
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
        box = (b[0], b[1], b[2], b[3])
        w, h = box[2] - box[0], box[3] - box[1]
        if w <= 2.0 and h > 2.0:
            strokes.append((box, (round((box[0] + box[2]) / 2),), (), False))
        elif h <= 2.0 and w > 2.0:
            strokes.append((box, (), (round((box[1] + box[3]) / 2),), False))
        else:
            strokes.append((box, (), (), True))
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
            regions.append(((c[0], c[1], c[2], c[3]), lattice and not c[6]))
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


# Dotted leaders are runs of dots (". . . . .") or cells holding only dots; a trailing ellipsis
# placeholder ("is...", "is a(n) . . .") is content and must survive.
_DOT_LEADER_RE = re.compile(
    r"(?:\s+[\.\u2026\u00b7])+\s*$|[\.\u2026\u00b7]{3,}\s*$"
)
_DOT_ONLY_RE = re.compile(r"^(?:\s*[\.\u2026\u00b7]\s*)+$")
_DOT_RUN_RE = re.compile(r"(?:\.\s*){4,}|\.{4,}")


def _clean_table_rows(rows):
    """Strip trailing dotted leaders used for visual alignment from table cells.

    A table carrying leaders has dot-only cells or long dot runs; there a trailing " . . ." after a
    label is the tail of a leader and is stripped. Form labels that end in an ellipsis placeholder
    ("is a(n) . . .") live in tables without any leader cell, so their ellipsis is kept.
    """
    cells = [c.strip() for row in rows for c in row if isinstance(c, str) and c.strip()]
    if not any(_DOT_ONLY_RE.match(c) or _DOT_RUN_RE.search(c) for c in cells):
        return [list(row) for row in rows]
    return [
        [_DOT_LEADER_RE.sub("", c).strip() if isinstance(c, str) else c for c in row]
        for row in rows
    ]


def _render_rows_as_tables(raw_rows, bbox, drawings, img_rects) -> list[dict]:
    """Render raw_rows into table dicts, sharing one pipeline across both table sources.

    raw_rows is a list of rows; each cell is (x0, x1, text) or None. The same column-signature
    splitting, cell alignment, sub-header folding, and false-positive gates apply to find_tables
    output and to the borderless fallback, so the two paths cannot drift apart.
    """
    out = []
    if len(raw_rows) < 2:
        return out
    raw_rows = [
        _drop_nested_cells(row) if isinstance(row, list) else row
        for row in raw_rows
    ]
    # Image text box: treat as an image (not a table) when the image covers most of the table region
    if any(_rect_overlap_ratio(bbox, r) > 0.1 for r in img_rects):
        return out
    # Figure region (diagram/plot): its connecting lines/curves are not a table grid, skip it
    if _region_is_figure(drawings, bbox):
        return out
    for grid_sig, seg in _split_table_rows(raw_rows):
        # A one-row fragment is a header-only stub (e.g. a form field box split into its own
        # column signature); emitting a table with no data rows is noise.
        if len(seg) < 2:
            continue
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
        md = _table_to_md(_clean_table_rows(rows))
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


def _detect_borderless_tables(page, drawings, image_info=None, frame=None, words=None) -> list[dict]:
    """Fallback: detect horizontal-rule-framed tables whose vertical columns are text-aligned only.

    find_tables(use_layout=False) cannot see these because it needs vertical line segments to form
    cells. Here the column grid is recovered from the words themselves: wide horizontal gaps split
    a text line into cell-like chunks, the data rows are aligned onto stable column edges, and a
    wrapped / multi-level header is folded into one header row by assigning its chunks to the
    nearest data column. The whole frame renders as one table (not one fragment per row signature).

    `frame` (x0, y0, x1, y1) reuses the same reconstruction inside a region already localized by
    another detector (a find_tables cell grid that is coarser than the text rows); when it is None
    the frame is derived from the page's long horizontal rules.

    Conservative gates keep ordinary prose pages unaffected: this only runs when find_tables found
    nothing, the page has parallel long horizontal rules, and the recovered grid has at least one
    numeric data column with most rows holding two or more populated cells. Inside a frame the
    region is already known to be a table, so the numeric-column gate is not applied.
    """
    if frame is None:
        if not _has_parallel_table_rules(drawings, page.rect, horizontal=True):
            return []
        long_ys = _long_horizontal_rule_ys(drawings, page.rect.width)
        if len(long_ys) < 2:
            return []
        y_top, y_bottom = long_ys[0], long_ys[-1]
        x_left, x_right = 0.0, page.rect.width
    else:
        x_left, y_top, x_right, y_bottom = frame
    if y_bottom - y_top < 20.0:
        return []
    if words is None:
        words = page.get_text("words")
    in_region = [
        w for w in words
        if x_left <= (w[0] + w[2]) / 2 <= x_right
        and y_top <= (w[1] + w[3]) / 2 <= y_bottom
    ]
    if len(in_region) < 6:
        return []
    img_rects = _foreground_image_rects(image_info or page.get_image_info(), page.rect)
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
    line_h = _median([w[3] - w[1] for w in in_region]) or 10.0
    # Chunk splitting uses a gap just above normal word spacing so tightly packed numeric
    # columns (e.g. "amount + 12%" rendered as three adjacent columns) still separate, while
    # ordinary multi-word cell labels stay together.
    gap_threshold = max(4.0, line_h * 0.5)
    numeric_gap = max(3.0, line_h * 0.35)

    lines = []
    for ws in raw_lines:
        lines.append({
            "cy": sum((w[1] + w[3]) / 2 for w in ws) / len(ws),
            "y0": min(w[1] for w in ws),
            "y1": max(w[3] for w in ws),
            "x0": ws[0][0],
            "x1": max(w[2] for w in ws),
            "chunks": _split_line_chunks(ws, gap_threshold, numeric_gap),
        })
    if any(not ln["chunks"] for ln in lines):
        return []

    def _numeric_like(text):
        t = text.strip()
        if _is_numeric_cell(t) or t in ("-", "\u2013", "\u2014", "+"):
            return True
        m = re.fullmatch(r"(.+?)[A-Za-z]{1,2}", t)
        if m and any(ch.isdigit() for ch in m.group(1)):
            return _is_numeric_cell(m.group(1).strip())
        return False

    def _strong_numeric(text):
        """A number carrying decimal/thousands/percent/currency/sign or a dash placeholder."""
        t = text.strip()
        if t in ("-", "\u2013", "\u2014") or (t and set(t) == {"-"}):
            return True
        if not _numeric_like(t):
            return False
        if any(ch in t for ch in "$\u20ac\u00a3\u00a5%,"):
            return True
        if "." in t and any(ch.isdigit() for ch in t):
            return True
        return t[:1] in "+-" and any(ch.isdigit() for ch in t)

    def _align_lines(sel_lines):
        aligned = _align_chunk_rows([ln["chunks"] for ln in sel_lines])
        if not aligned:
            return None
        aligned_rows, grid_sig, kept_indices, _stats = aligned
        ncols = len(grid_sig)
        # Typical distance between consecutive text lines distinguishes a wrapped cell (same line
        # spacing as its row) from an isolated section/spanner row set off by extra vertical space.
        gaps = [
            sel_lines[i + 1]["cy"] - sel_lines[i]["cy"] for i in range(len(sel_lines) - 1)
            if sel_lines[i + 1]["cy"] > sel_lines[i]["cy"] + 0.5
        ]
        median_gap = _median(gaps) if gaps else 0.0
        # Re-assemble logical rows, re-inserting single-chunk lines that the column aligner skipped.
        kept_map = {li: row for li, row in zip(kept_indices, aligned_rows)}
        rows = []
        last_line = None
        for li, ln in enumerate(sel_lines):
            if li in kept_map:
                rows.append(list(kept_map[li]))
                last_line = li
                continue
            # A line that failed column alignment is usually a wrapped label continuation or a
            # single-cell section header. Wrapped text sits close to its row and starts inside the
            # label column; a section header is set off by extra vertical space or sits away from it.
            # A single-cell row (e.g. a year divider on the regular row grid) is spaced like its
            # neighbours, while a wrapped continuation is closer to its own row than to the next one.
            chunks = ln["chunks"]
            gap_prev = ln["cy"] - sel_lines[last_line]["cy"] if last_line is not None else None
            gap_next = (sel_lines[li + 1]["cy"] - ln["cy"]) if li + 1 < len(sel_lines) else None
            close_to_prev = gap_prev is not None and (
                median_gap <= 0 or gap_prev <= median_gap * 1.25
            )
            closer_than_next = gap_prev is not None and (
                gap_next is None or gap_prev < gap_next * 0.85
            )
            inside_wrap = (
                gap_prev is not None
                and gap_next is not None
                and gap_prev <= median_gap * 0.8
                and gap_next <= median_gap * 0.8
            )
            prev_close = close_to_prev and (closer_than_next or inside_wrap)
            in_label = ln["x1"] < max(grid_sig[0] + (grid_sig[1] - grid_sig[0]) * 0.5, ln["x1"] + 0.1)
            if rows and len(chunks) == 1 and prev_close and in_label:
                prev = rows[-1]
                prev[0] = f"{prev[0]} {chunks[0]['text']}".strip() if prev[0] else chunks[0]["text"]
            else:
                row = [""] * ncols
                row[0] = " ".join(c["text"] for c in chunks).strip()
                rows.append(row)
            last_line = li
        return rows, grid_sig

    def _render_run(run):
        # The first data row is the first line carrying a formatted numeric value (decimal,
        # currency, percent, thousands separator, sign or dash placeholder). Leading lines before
        # it are header material: they may wrap over several lines or be centered over their
        # columns, so aligning them as data would fragment the header into spurious columns/rows.
        body_start = None
        for i, ln in enumerate(run):
            ch = ln["chunks"]
            if len(ch) >= 2 and any(_strong_numeric(c["text"]) for c in ch):
                body_start = i
                break

        rows = None
        grid_sig = None
        if (body_start is not None and body_start >= 1
                and len(run) - body_start >= _TEXT_GRID_MIN_ROWS):
            # Long horizontal rules can bracket the column-header block (top rule, header row(s),
            # header separator rule). Text above the upper rule is page masthead/title, which must
            # not be folded into the column header; keep each preamble line as its own single-cell
            # row so its reading order is preserved.
            rule_ys = [
                y for y in _long_horizontal_rule_ys(drawings, page.rect.width)
                if run[0]["y0"] - 2.0 <= y <= run[-1]["y1"] + 2.0
            ]
            preamble_lines = []
            header_lines = run[:body_start]
            data_start = body_start
            above = sorted(y for y in rule_ys if y < run[body_start]["cy"] - 1.0)
            if len(above) >= 2:
                r_prev, r_last = above[-2], above[-1]
                header_idxs = [
                    i for i, ln in enumerate(run)
                    if r_prev < ln["cy"] < r_last
                ]
                data_idx = next((i for i, ln in enumerate(run) if ln["cy"] > r_last), None)
                if (header_idxs and data_idx is not None
                        and header_idxs[0] <= data_idx
                        and header_idxs[-1] + 1 == data_idx):
                    preamble_lines = run[:header_idxs[0]]
                    header_lines = run[header_idxs[0]:data_idx]
                    data_start = data_idx
            if len(run) - data_start >= _TEXT_GRID_MIN_ROWS:
                aligned = _align_lines(run[data_start:])
                if aligned:
                    data_rows, grid_sig = aligned
                    ncols = len(grid_sig)
                    preamble_rows = []
                    for ln in preamble_lines:
                        row = [""] * ncols
                        row[0] = " ".join(c["text"] for c in ln["chunks"]).strip()
                        preamble_rows.append(row)
                    # Fold all header lines into one logical header row: assign each header chunk
                    # to the nearest data-column anchor so wrapped/centered headers land in their
                    # column.
                    header = [""] * ncols
                    for ln in header_lines:
                        for ch in ln["chunks"]:
                            cx = (ch["x0"] + ch["x1"]) / 2
                            ci = min(range(ncols), key=lambda j: abs(grid_sig[j] - cx))
                            header[ci] = (
                                f"{header[ci]} {ch['text']}".strip() if header[ci] else ch["text"]
                            )
                    rows = preamble_rows + ([header] if header_lines else []) + data_rows
        if rows is None:
            aligned = _align_lines(run)
            if not aligned:
                return None
            rows, grid_sig = aligned
            ncols = len(grid_sig)
            # Fold a multi-line column header whose top-left cell is blank into one header row
            # (e.g. "July / 2025" over each data column).
            if len(rows) >= 2:
                head_end = 0
                while head_end < len(rows) and not rows[head_end][0]:
                    head_end += 1
                if head_end >= 2:
                    merged_head = list(rows[0])
                    for r in rows[1:head_end]:
                        for j in range(ncols):
                            if r[j]:
                                merged_head[j] = (
                                    f"{merged_head[j]} {r[j]}".strip() if merged_head[j] else r[j]
                                )
                    rows = [merged_head] + rows[head_end:]

        rows = [
            [c.strip() for c in row]
            for row in rows
        ]
        nonempty = [r for r in rows if any(c for c in r)]
        if len(nonempty) < 2:
            return None
        if sum(1 for r in nonempty if sum(1 for c in r if c) >= 2) < len(nonempty) / 2:
            return None
        # Require at least one stable numeric data column (the label column is column 0). This keeps
        # prose inside a horizontal rule frame from becoming a table.
        if frame is None:
            n = len(nonempty)
            has_numeric_col = False
            for j in range(1, len(grid_sig)):
                vals = [r[j] for r in nonempty if r[j]]
                if (len(vals) / n >= 0.25
                        and sum(1 for v in vals if _is_numeric_cell(v)) / len(vals) >= 0.55):
                    has_numeric_col = True
                    break
            if not has_numeric_col:
                return None
        bbox = (
            min(ln["x0"] for ln in run),
            run[0]["y0"],
            max(ln["x1"] for ln in run),
            run[-1]["y1"],
        )
        if any(_rect_overlap_ratio(bbox, r) > 0.1 for r in img_rects) or _region_is_figure(drawings, bbox):
            return None
        md = _table_to_md(_clean_table_rows(_expand_stacked_rows(_flatten_subheaders(nonempty))))
        if not md:
            return None
        # grid_sig carries the column x-positions so a continuation on the next page can dedup its header.
        return {'bbox': bbox, 'md': md, 'grid_sig': tuple(grid_sig)}

    # Large vertical gaps separate independent tables inside one ruled region (e.g. two booktabs
    # tables on the same page); render each contiguous run of lines as its own table.
    max_row_gap = max(22.0, line_h * 3.0)
    runs = []
    cur_run = []
    prev_cy = None
    for ln in lines:
        if cur_run and prev_cy is not None and ln["cy"] - prev_cy > max_row_gap:
            runs.append(cur_run)
            cur_run = []
        cur_run.append(ln)
        prev_cy = ln["cy"]
    if cur_run:
        runs.append(cur_run)
    tables = []
    for run in runs:
        if len(run) < _TEXT_GRID_MIN_ROWS:
            continue
        tbl = _render_run(run)
        if tbl:
            tables.append(tbl)
    return tables

_TEXT_GRID_GAP = 8.0       # pt: minimum horizontal gap that separates two text columns/cells
_TEXT_GRID_TOL = 5.0       # pt: edge-alignment tolerance when clustering column anchors
_TEXT_GRID_MIN_ROWS = 3    # fewer rows than this is indistinguishable from prose/furniture


def _median(values):
    if not values:
        return 0.0
    ordered = sorted(values)
    return ordered[len(ordered) // 2]


def _split_line_chunks(words, gap_threshold, numeric_gap=None):
    """Split one visual line's words into cell-like chunks at wide horizontal gaps.

    `numeric_gap` allows adjacent numeric tokens (two right-aligned columns packed closely) to split
    at a narrower gap without breaking ordinary multi-word cells or prose at the same threshold.
    """
    if not words:
        return []
    chunks = []
    cur = [words[0]]
    for w in words[1:]:
        gap = w[0] - cur[-1][2]
        split = gap >= gap_threshold
        if not split and numeric_gap is not None and gap >= numeric_gap:
            prev_text = cur[-1][4].strip(".,;:")
            next_text = w[4].strip(".,;:")
            split = _is_numeric_cell(prev_text) and _is_numeric_cell(next_text)
        if split:
            chunks.append(cur)
            cur = [w]
        else:
            cur.append(w)
    chunks.append(cur)
    out = []
    for ws in chunks:
        out.append({
            "x0": min(w[0] for w in ws),
            "x1": max(w[2] for w in ws),
            "text": " ".join(w[4] for w in ws).strip(),
        })
    return [c for c in out if c["text"]]


def _spans_other_column(ch, ci, columns):
    """Whether a chunk assigned to column ci reaches across another column's anchor."""
    return any(
        cj != ci
        and ch["x0"] + _TEXT_GRID_TOL < columns[cj]["pos"] < ch["x1"] - _TEXT_GRID_TOL
        for cj in range(len(columns))
    )


def _align_chunk_rows(rows):
    """Map per-line text chunks onto a shared column grid without requiring numeric cells.

    Columns are commonly left-aligned, right-aligned or centered, so stable x0, x1 and center
    positions are collected as candidates. Candidate anchors that co-occur in the same cells across
    many rows (e.g. the two edges of a fixed-width one-word column) are merged into one column;
    otherwise a spanning header could not mark both edges as a single column. A center anchor whose
    cells mostly also sit on an edge anchor belongs to that column (equal-width values in a left-
    or right-aligned column), so it is attached to it instead of forming a column of its own.
    """
    nrows = len(rows)
    if nrows < _TEXT_GRID_MIN_ROWS:
        return None
    # Sparse tables (e.g. form rows with only a couple of populated cells each) still have
    # stable column edges; requiring most rows would drop every anchor. Keep a genuine
    # column needs at least a quarter of the rows (min 2), while the prose gates in
    # _finalize_grid_tables reject multi-column body text.
    min_support = max(2, (nrows + 3) // 4)

    def _axis_value(ch, axis):
        if axis == 0:
            return ch["x0"]
        if axis == 2:
            return ch["x1"]
        return (ch["x0"] + ch["x1"]) / 2

    def _matches(ch, anchor):
        return abs(_axis_value(ch, anchor["axis"]) - anchor["pos"]) <= _TEXT_GRID_TOL

    def _edge_clusters(axis):
        entries = []
        for ri, row in enumerate(rows):
            for ch in row:
                entries.append((round(_axis_value(ch, axis), 1), ri))
        entries.sort()
        clusters = []
        for x, ri in entries:
            if clusters and x - clusters[-1][1] <= _TEXT_GRID_TOL:
                c = clusters[-1]
                c[0].append(x)
                c[1] = x
                c[2].add(ri)
            else:
                clusters.append([[x], x, {ri}])
        out = []
        for xs, _last, ris in clusters:
            if len(ris) >= min_support and max(xs) - min(xs) <= _TEXT_GRID_TOL * 3:
                out.append({"axis": axis, "pos": sum(xs) / len(xs)})
        return out

    edge_anchors = _edge_clusters(0) + _edge_clusters(2)
    anchors = edge_anchors + _edge_clusters(1)
    if len(anchors) < 2:
        return None

    parent = list(range(len(anchors)))

    def _find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def _union(i, j):
        ri, rj = _find(i), _find(j)
        if ri != rj:
            parent[rj] = ri

    # Same-position anchors from the different passes are the same column.
    for i in range(len(anchors)):
        for j in range(i + 1, len(anchors)):
            if abs(anchors[i]["pos"] - anchors[j]["pos"]) <= _TEXT_GRID_TOL:
                _union(i, j)

    # A center anchor whose cells mostly also sit on an edge anchor is that column's equal-width
    # values, not a column of its own: attach it to the edge anchor it co-occurs with most.
    for ai, a in enumerate(anchors):
        if a["axis"] != 1:
            continue
        matched = 0
        co = defaultdict(int)
        for row in rows:
            for ch in row:
                if not _matches(ch, a):
                    continue
                matched += 1
                for ei, e in enumerate(anchors):
                    if e["axis"] != 1 and _matches(ch, e):
                        co[ei] += 1
        if matched and co:
            best_e, best_n = max(co.items(), key=lambda kv: kv[1])
            if best_n * 2 >= matched:
                _union(ai, best_e)

    # A chunk matching both a left and a right anchor in most rows means those anchors are the
    # two edges of one column (fixed-width cell), not two adjacent columns.
    pair_rows = defaultdict(set)
    for ri, row in enumerate(rows):
        for ch in row:
            matched = [ai for ai, a in enumerate(anchors) if _matches(ch, a)]
            for i in range(len(matched)):
                for j in range(i + 1, len(matched)):
                    pair_rows[(matched[i], matched[j])].add(ri)
    for (i, j), ris in pair_rows.items():
        if len(ris) >= min_support:
            _union(i, j)

    comps = {}
    for ai, a in enumerate(anchors):
        comps.setdefault(_find(ai), []).append(a)
    columns = []
    for members in comps.values():
        columns.append({
            "members": members,
            "pos": sum(m["pos"] for m in members) / len(members),
        })
    columns.sort(key=lambda c: c["pos"])
    if len(columns) < 2:
        return None

    def _match_columns(ch):
        hits = []
        for ci, col in enumerate(columns):
            best = None
            for a in col["members"]:
                d = abs(_axis_value(ch, a["axis"]) - a["pos"])
                if d <= _TEXT_GRID_TOL and (best is None or d < best):
                    best = d
            if best is not None:
                hits.append((best, ci))
        return [ci for _d, ci in sorted(hits)]

    aligned = []
    kept_rows = []
    stats = {"matched": 0, "placed": 0, "overflow": 0}
    col_min_x0 = [float("inf")] * len(columns)
    col_max_x1 = [float("-inf")] * len(columns)
    for ri, row in enumerate(rows):
        out = [""] * len(columns)
        unassigned = []
        matched_chunks = 0
        for ch in row:
            hits = _match_columns(ch)
            if not hits:
                unassigned.append(ch)
                continue
            ci = hits[0]
            out[ci] = f"{out[ci]} {ch['text']}".strip() if out[ci] else ch["text"]
            matched_chunks += 1
            stats["matched"] += 1
            # A cell that runs across another column's anchor is a wide text fragment (a spanning
            # header, sentence or formula line), not a value sitting in its own column: it does
            # not define the column's horizontal band.
            if _spans_other_column(ch, ci, columns):
                stats["overflow"] += 1
            else:
                col_min_x0[ci] = min(col_min_x0[ci], ch["x0"])
                col_max_x1[ci] = max(col_max_x1[ci], ch["x1"])
        # A header row can be left-aligned while its numeric data columns are right-aligned.
        # Place leftover chunks into the nearest free column so the header stays over its column.
        if unassigned:
            empty_cols = [i for i, c in enumerate(out) if not c]
            for ch in sorted(unassigned, key=lambda c: c["x0"]):
                if not empty_cols:
                    break
                cx = (ch["x0"] + ch["x1"]) / 2
                ci = min(empty_cols, key=lambda i: abs(columns[i]["pos"] - cx))
                empty_cols.remove(ci)
                out[ci] = ch["text"]
                matched_chunks += 1
                stats["placed"] += 1
                if not _spans_other_column(ch, ci, columns):
                    col_min_x0[ci] = min(col_min_x0[ci], ch["x0"])
                    col_max_x1[ci] = max(col_max_x1[ci], ch["x1"])
        if matched_chunks >= 2:
            aligned.append(out)
            kept_rows.append(ri)
    if len(aligned) < _TEXT_GRID_MIN_ROWS or len(aligned) < (nrows * 3) // 5:
        return None

    # Drop columns that never received data; a stable edge with no assignments is noise.
    keep_cols = [j for j in range(len(columns))
                 if sum(1 for r in aligned if r[j]) >= 2]
    if len(keep_cols) < 2:
        return None
    # Real columns occupy disjoint horizontal bands; when cells of neighbouring columns overlap in
    # x across rows, the "grid" is a set of wide text fragments (display equations) aligned by
    # coincidence rather than a table.
    stats["col_pairs"] = len(keep_cols) - 1
    stats["overlap_pairs"] = sum(
        1 for j in range(len(keep_cols) - 1)
        if col_max_x1[keep_cols[j]] > col_min_x0[keep_cols[j + 1]] + _TEXT_GRID_TOL
    )
    aligned = [[r[j] for j in keep_cols] for r in aligned]
    grid_sig = tuple(round(columns[j]["pos"], 1) for j in keep_cols)
    return aligned, grid_sig, kept_rows, stats


def _group_row_bands(words, line_h):
    """Cluster words into logical table rows by vertical overlap of their text core.

    Rows are grouped by the top edge of each word's core band rather than by word center: math
    glyphs (∈, ∉, γ) and superscripts share a line's top edge but have different heights, and a
    label vertically centered against a wrapped cell overlaps both of its text lines. Body text
    lines are separated by more than the core height and start a new band.
    """
    core = line_h * 0.8
    ordered = sorted(words, key=lambda w: (w[1], w[0]))
    bands = []
    for w in ordered:
        if bands and w[1] < bands[-1]["core_end"]:
            b = bands[-1]
            b["words"].append(w)
            b["core_end"] = max(b["core_end"], w[1] + core)
            b["y1"] = max(b["y1"], w[3])
        else:
            bands.append({"y0": w[1], "y1": w[3], "core_end": w[1] + core, "words": [w]})
    return bands


def _band_chunks(band, gap_threshold, numeric_gap, line_h):
    """Split one row band into cells, joining wrapped cell lines top-to-bottom.

    Words are split into visual lines by top edge, each line into chunks at wide horizontal gaps,
    and chunks that share an x span across different lines of the same band belong to one cell.
    """
    ordered = sorted(band["words"], key=lambda w: (w[1], w[0]))
    sublines = []
    tol = line_h * 0.35
    for w in ordered:
        if sublines and w[1] - sublines[-1][0] <= tol:
            sublines[-1][1].append(w)
        else:
            sublines.append([w[1], [w]])
    cells = []
    for li, (_y0, ws) in enumerate(sublines):
        ws.sort(key=lambda w: w[0])
        for ch in _split_line_chunks(ws, gap_threshold, numeric_gap):
            target = None
            for cell in cells:
                if cell["line"] == li:
                    continue
                if min(ch["x1"], cell["x1"]) - max(ch["x0"], cell["x0"]) > 0:
                    target = cell
                    break
            if target is None:
                cells.append({"x0": ch["x0"], "x1": ch["x1"], "text": ch["text"], "line": li})
            else:
                target["x0"] = min(target["x0"], ch["x0"])
                target["x1"] = max(target["x1"], ch["x1"])
                target["text"] = f"{target['text']} {ch['text']}".strip()
                target["line"] = li
    cells.sort(key=lambda c: c["x0"])
    return cells


def _band_is_stretched(band, gap_threshold, line_h):
    """Whether the band's lines read as justified text: word gaps are stretched and uniform.

    Justified text spreads its extra space evenly over every inter-word gap, so a line splits into
    single-word chunks with near-identical wide gaps; a table keeps words together inside cells
    and its column gaps differ in width.
    """
    ordered = sorted(band["words"], key=lambda w: (w[1], w[0]))
    sublines = []
    tol = line_h * 0.35
    for w in ordered:
        if sublines and w[1] - sublines[-1][0] <= tol:
            sublines[-1][1].append(w)
        else:
            sublines.append([w[1], [w]])
    stretched = 0
    for _y0, ws in sublines:
        ws.sort(key=lambda w: w[0])
        gaps = [ws[i + 1][0] - ws[i][2] for i in range(len(ws) - 1)]
        if (len(gaps) >= 2 and min(gaps) >= gap_threshold
                and max(gaps) - min(gaps) <= max(1.0, min(gaps) * 0.1)):
            stretched += 1
    return stretched > 0 and stretched * 2 >= len(sublines)


def _extract_grid_candidates(words, line_h, gap_threshold, numeric_gap=None) -> list[dict]:
    """Group words into logical rows, split into cells, and align multi-row runs to a grid."""
    if not words:
        return []
    lines = []
    for band in _group_row_bands(words, line_h):
        chunks = _band_chunks(band, gap_threshold, numeric_gap, line_h)
        if not chunks:
            continue
        lines.append({
            "y0": band["y0"],
            "y1": band["y1"],
            "cy": (band["y0"] + band["y1"]) / 2,
            "x0": min(c["x0"] for c in chunks),
            "x1": max(c["x1"] for c in chunks),
            "chunks": chunks,
            "stretched": _band_is_stretched(band, gap_threshold, line_h),
        })

    # Row pitch scales with the font: a 24pt slide table has larger gaps than 11pt body text.
    max_row_gap = max(22.0, line_h * 3.0)
    prose_chars = max(40.0, line_h * 2.5)
    runs = []
    cur = []
    prev_y0 = None
    for line in lines:
        # Table cells are compact; a line with a long prose chunk breaks the run so body text
        # adjacent to a table is not merged into the candidate grid.
        line_is_prose = any(len(ch["text"]) > prose_chars for ch in line["chunks"])
        if len(line["chunks"]) < 2 or line_is_prose:
            if cur:
                runs.append(cur)
                cur = []
            prev_y0 = None
            continue
        if cur and prev_y0 is not None and line["y0"] - prev_y0 > max_row_gap:
            runs.append(cur)
            cur = []
        cur.append(line)
        prev_y0 = line["y0"]
    if cur:
        runs.append(cur)

    candidates = []
    for run in runs:
        if len(run) < _TEXT_GRID_MIN_ROWS:
            continue
        aligned = _align_chunk_rows([line["chunks"] for line in run])
        if not aligned:
            continue
        rows, grid_sig, kept, stats = aligned
        stats["lines"] = len(run)
        stats["stretched_lines"] = sum(1 for line in run if line["stretched"])
        bbox = (
            min(line["x0"] for line in run),
            min(line["y0"] for line in run),
            max(line["x1"] for line in run),
            max(line["y1"] for line in run),
        )
        candidates.append({
            "bbox": bbox,
            "rows": rows,
            "grid_sig": grid_sig,
            "row_ys": [run[ri]["cy"] for ri in kept],
            "stats": stats,
        })
    return candidates


def _merge_column_candidates(candidates) -> list[dict]:
    """Join table fragments found in adjacent page columns when their rows align.

    A full-width table crossing a page gutter is split by column-based detection; the halves share
    row baselines and can be stitched back column-wise. A real table beside body prose has no
    matching fragment on the prose side, so it stays separate.
    """
    merged = True
    items = [dict(c) for c in candidates]
    while merged:
        merged = False
        for i in range(len(items)):
            if merged:
                break
            a = items[i]
            for j in range(i + 1, len(items)):
                b = items[j]
                if a["bbox"][0] > b["bbox"][0]:
                    a, b = b, a
                ax0, ay0, ax1, ay1 = a["bbox"]
                bx0, by0, bx1, by1 = b["bbox"]
                if ax1 > bx0:
                    continue
                if len(a["row_ys"]) != len(b["row_ys"]):
                    continue
                if abs(ay0 - by0) > 8.0 or abs(ay1 - by1) > 8.0:
                    continue
                if any(abs(ya - yb) > 6.0 for ya, yb in zip(a["row_ys"], b["row_ys"])):
                    continue
                a["bbox"] = (min(ax0, bx0), min(ay0, by0), max(ax1, bx1), max(ay1, by1))
                a["rows"] = [ra + rb for ra, rb in zip(a["rows"], b["rows"])]
                a["grid_sig"] = tuple(a["grid_sig"]) + tuple(b["grid_sig"])
                a["row_ys"] = list(a["row_ys"])
                a_stats, b_stats = a.get("stats"), b.get("stats")
                if a_stats and b_stats:
                    a_stats["stretched_lines"] = (
                        a_stats.get("stretched_lines", 0) + b_stats.get("stretched_lines", 0)
                    )
                    a_stats["lines"] = max(a_stats.get("lines", 0), b_stats.get("lines", 0))
                items.pop(j)
                merged = True
                break
    items.sort(key=lambda c: (c["bbox"][1], c["bbox"][0]))
    return items


_BACKGROUND_IMAGE_RATIO = 0.5  # an image covering this share of the page is a backdrop, not a figure


def _foreground_image_rects(image_info, page_rect) -> list:
    """Image bboxes that can hide table content.

    Slides and posters place a full-page background image under real text; such a backdrop must
    not disqualify every table candidate on the page, so near-page images are ignored.
    """
    page_area = page_rect.width * page_rect.height
    out = []
    for info in image_info or []:
        b = info["bbox"]
        if (b[2] - b[0]) * (b[3] - b[1]) >= page_area * _BACKGROUND_IMAGE_RATIO:
            continue
        out.append(b)
    return out


def _finalize_grid_tables(candidates, drawings, img_rects, exclude_bboxes,
                          figure_rects, page_gutters) -> list[dict]:
    existing = list(exclude_bboxes or [])
    tables = []
    for cand in candidates:
        rows = cand["rows"]
        grid_sig = cand["grid_sig"]
        bbox = cand["bbox"]
        cells = [c for row in rows for c in row if c]
        if not cells:
            continue
        # Columns of a real table occupy disjoint horizontal bands. When half or more of the
        # neighbouring column pairs hold cells that overlap in x across rows, the "grid" is a set
        # of wide text fragments (display equations, chart labels) aligned by coincidence.
        stats = cand.get("stats") or {}
        col_pairs = stats.get("col_pairs", 0)
        if col_pairs and stats.get("overlap_pairs", 0) * 2 >= col_pairs:
            continue
        # Prose guard: two-column prose has stable column edges too, but its "cells" are long
        # sentence fragments. Tables normally keep cells short or carry numeric data.
        word_counts = [len(c.split()) for c in cells]
        char_median = _median([len(c) for c in cells])
        numeric_ratio = sum(1 for c in cells if _is_numeric_cell(c)) / len(cells)
        if _median(word_counts) > 6 and numeric_ratio < 0.25:
            continue
        if char_median > 14 and numeric_ratio < 0.10:
            continue
        # Justified body text stretches every inter-word gap, so its lines split into single-word
        # "columns" that line up by coincidence; a real table widens only the gaps between cells.
        if (stats.get("stretched_lines", 0) * 2 >= stats.get("lines", 0)
                and numeric_ratio < 0.15):
            continue
        if len(grid_sig) > 6 and numeric_ratio < 0.30:
            continue
        sentence_cells = sum(
            1 for c in cells
            if len(c.split()) >= 6 and re.search(r"[.!?。！？]$", c)
        )
        if sentence_cells > len(cells) * 0.25:
            continue
        # Table-of-contents leaders look like right-aligned two-column rows; do not turn them into tables.
        dot_cells = sum(1 for c in cells if re.search(r"(?:\.{3,}|…{2,}|·{3,})", c))
        if dot_cells >= max(2, len(cells) // 5):
            continue
        # Body text in a multi-column page also has stable column edges. When a candidate spans a
        # page gutter without any numeric data it is the column layout itself, not a table.
        if (page_gutters and numeric_ratio < 0.25
                and any(bbox[0] < gx < bbox[2] for gx in page_gutters)):
            continue
        if any(_rect_overlap_ratio(bbox, r) > 0.1 for r in figure_rects):
            continue
        if any(_rect_overlap_ratio(bbox, r) > 0.1 for r in img_rects):
            continue
        if any(_rect_overlap_ratio(bbox, r) > 0.1 for r in existing):
            continue
        if _region_is_figure(drawings, bbox):
            continue
        rows = _flatten_subheaders(rows)
        rows = _expand_stacked_rows(rows)
        md = _table_to_md(_clean_table_rows(rows))
        if not md:
            continue
        tables.append({"bbox": bbox, "md": md, "grid_sig": grid_sig, "stats": cand.get("stats")})
    return tables


def _grid_page_gutters(words, page_width) -> list[float]:
    """Page gutters worth partitioning for table detection.

    A sparse page (e.g. a lone table) can produce a spurious "gutter" inside its own columns, so
    partitioning is only used on dense multi-column pages with words on both sides.
    """
    if len(words) < 40:
        return []
    gutters = _detect_gutters(words, page_width)
    return [
        gx for gx in gutters
        if sum(1 for w in words if (w[0] + w[2]) / 2 < gx) >= 10
        and sum(1 for w in words if (w[0] + w[2]) / 2 >= gx) >= 10
    ]


def _detect_ruleless_tables(page, drawings, image_info=None, exclude_bboxes=None, words=None) -> list[dict]:
    """Detect borderless tables that have neither vertical nor horizontal rules.

    Runs as an additional candidate generator beside find_tables(), so a page can contain both a
    bordered table and a ruleless table. On multi-column pages, text is partitioned at page gutter
    columns first so a table beside body prose is not mixed with the neighbouring column; a
    full-width table is stitched back from aligned fragments across the gutter.
    """
    if image_info is None:
        image_info = page.get_image_info()
    if words is None:
        words = page.get_text("words")
    if not words:
        return []
    page_gutters = _grid_page_gutters(words, page.rect.width)
    regions = _detect_graphic_regions(page, drawings, image_info)
    # A pure rule lattice (even one drawn with image rules) is a table grid candidate; only real
    # figures (curves/diagonals) are excluded from the word stream and from candidate rejection.
    figure_rects = [r for r, is_grid in regions if not is_grid]
    img_rects = _foreground_image_rects(image_info, page.rect)
    if exclude_bboxes:
        words = [w for w in words if not _word_in_rects(w, exclude_bboxes)]
    if figure_rects:
        words = [w for w in words if not _word_in_rects(w, figure_rects)]
    if not words:
        return []
    line_h = _median([w[3] - w[1] for w in words]) or 10.0
    gap_threshold = max(_TEXT_GRID_GAP, line_h * 0.6)
    numeric_gap = max(3.0, line_h * 0.35)

    if page_gutters:
        bounds = [0.0] + sorted(page_gutters) + [page.rect.width + 1.0]
        region_candidates = []
        for lo, hi in zip(bounds, bounds[1:]):
            region_words = [
                w for w in words if lo <= (w[0] + w[2]) / 2 < hi
            ]
            region_candidates.extend(
                _extract_grid_candidates(region_words, line_h, gap_threshold, numeric_gap)
            )
        merged = _merge_column_candidates(region_candidates)
        unsplit = _extract_grid_candidates(words, line_h, gap_threshold, numeric_gap)
        candidates = list(merged)
        for cand in unsplit:
            overlaps = any(
                max(_rect_overlap_ratio(cand["bbox"], m["bbox"]),
                    _rect_overlap_ratio(m["bbox"], cand["bbox"])) > 0.1
                for m in merged
            )
            if not overlaps:
                candidates.append(cand)
    else:
        candidates = _extract_grid_candidates(words, line_h, gap_threshold, numeric_gap)

    return _finalize_grid_tables(
        candidates, drawings, img_rects, exclude_bboxes, figure_rects, page_gutters
    )


def _md_cell_count(tables) -> int:
    """Populated cells across rendered tables (header separator line excluded)."""
    return sum(
        1 for t in tables
        for line in t["md"].split("\n")[2:]
        for cell in line.strip().strip("|").split("|") if cell.strip()
    )


def _spanning_rule_ys(drawings, x0, x1, min_ratio=0.6) -> list[float]:
    """y positions of horizontal rules covering most of the [x0, x1] span."""
    span = x1 - x0
    if span <= 0:
        return []
    out = []
    for d in drawings:
        for it in d.get("items", ()):
            if it[0] != "l":
                continue
            p1, p2 = it[1], it[2]
            if abs(p2.y - p1.y) > 1.5:
                continue
            rx0, rx1 = min(p1.x, p2.x), max(p1.x, p2.x)
            if min(rx1, x1) - max(rx0, x0) >= span * min_ratio:
                out.append(round((p1.y + p2.y) / 2, 1))
    return sorted(set(out))


def _render_finder_tables(page, finder, drawings, image_info, img_rects, words=None) -> list[dict]:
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
        # recovers more populated cells; ordinary wrapped-text tables fail the line-count signal and
        # stay on the original path.
        cell_lines = [len(c[2].split("\n")) for row in raw_rows for c in row if c and c[2]]
        # Only a gross mismatch qualifies: few rule rows holding many text lines each. Moderate
        # wrapping (a normal table with multi-line cells) stays on the finder grid.
        if (cell_lines and len(raw_rows) <= 4
                and sum(cell_lines) >= 8 * len(raw_rows)
                and max(cell_lines) >= 4):
            if words is None:
                words = page.get_text("words")
            # The finder grid can cover only the ruled part of a table (a borderless label column
            # lies outside it), so the frame spans the finder bbox's column band on multi-column
            # pages and the whole page width otherwise.
            x_left, x_right = 0.0, page.rect.width
            for gx in sorted(_grid_page_gutters(words, page.rect.width)):
                if (tb.bbox[0] + tb.bbox[2]) / 2 < gx:
                    x_right = gx
                    break
                x_left = gx
            frame = (x_left, tb.bbox[1], x_right, tb.bbox[3])
            # A booktabs header row between the top rule and the header separator can fall outside
            # the finder bbox when its vertical rule is drawn as a separate short segment; extend
            # the frame up to the rule that brackets that one- or two-line header band.
            line_h = _median([w[3] - w[1] for w in words]) or 10.0
            for y_rule in _spanning_rule_ys(drawings, frame[0], frame[2]):
                if not (frame[1] - 3.0 * line_h <= y_rule < frame[1] - 1.0):
                    continue
                band_cys = {
                    round((w[1] + w[3]) / 2)
                    for w in words
                    if frame[0] <= (w[0] + w[2]) / 2 <= frame[2]
                    and y_rule < (w[1] + w[3]) / 2 < frame[1] - 1.0
                }
                if 1 <= len(band_cys) <= 2:
                    frame = (frame[0], y_rule, frame[2], frame[3])
                    break
            refined = _detect_borderless_tables(page, drawings, image_info, frame=frame, words=words)
            if refined and _md_cell_count(refined) > _md_cell_count(rendered):
                rendered = refined
        tables.extend(rendered)
    return tables


def _detect_tables(page, drawings=None, image_info=None, words=None) -> list[dict]:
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
    img_rects = _foreground_image_rects(image_info, page.rect)
    tables = _render_finder_tables(page, finder, drawings, image_info, img_rects, words=words)
    # find_tables() found no region at all: try the cheap borderless reconstruction. Escalating to
    # the complementary finder strategies was measured separately and rejected: on this corpus it
    # returned no table the refinement path had not already recovered, while turning prose pages
    # with rules into false tables (census/1040es text-F1 regressions) and adding ~3s.
    if _md_cell_count(tables) == 0 and (finder is None or not finder.tables):
        tables = _detect_borderless_tables(page, drawings, image_info, words=words)
    # Also recover truly ruleless text-grid tables (and a borderless table sharing a page with a
    # ruled one) that find_tables cannot see. Existing table regions are excluded to avoid dupes.
    existing_bboxes = [tb["bbox"] for tb in tables]
    ruleless = _detect_ruleless_tables(page, drawings, image_info, existing_bboxes, words=words)
    if ruleless:
        tables = sorted(tables + ruleless, key=lambda tb: (tb["bbox"][1], tb["bbox"][0]))
    return tables


def _table_header(md: str) -> str:
    """First pipe row of a markdown table (the header row)."""
    return md.split("\n", 1)[0] if md else ""


def _table_header_cells(md: str) -> tuple[str, ...]:
    """Normalized header cells of a rendered markdown table, for header-repeat matching."""
    line = _table_header(md).strip()
    if not line.startswith("|"):
        return ()
    cells = line.strip("|").split("|")
    return tuple(" ".join(c.split()) for c in cells)


def _sig_compatible(a, b, tol=16.0) -> bool:
    """Whether two column signatures describe the same table grid, allowing small margin drift."""
    return (
        len(a) == len(b)
        and len(a) >= 2
        and all(abs(x - y) <= tol for x, y in zip(a, b))
    )


def _continuation_rows(md: str, prev_header: tuple[str, ...]) -> list[str] | None:
    """Rows of a continuation table to append to the previous page's table.

    A reprinted header is dropped; without one, the first row is data and only the markdown
    separator line is removed so the data row becomes a body row of the merged table.
    """
    lines = md.split("\n")
    if len(lines) < 2:
        return None
    sep = lines[1].replace(" ", "")
    if not sep or set(sep) - {'|', '-', ':'}:
        return None
    if _table_header_cells(md) == prev_header:
        return lines[2:]
    return [lines[0], *lines[2:]]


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

    # Lines rebuilt by the layout tree already carry their column-region bounds; only fill in
    # measured running-text bounds for callers whose lines did not provide them.
    by_col = defaultdict(list)
    for m in (line.metadata for line in text_lines):
        if m.get('col_x0') is None or m.get('col_x1') is None:
            by_col[m.get('col')].append(m)
    for _col, metas in by_col.items():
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
        # State of the last logical table rendered on the previous page, for continuation merging:
        # {'grid_sig', 'header', 'bbox', 'page_h', 'block'}.
        prev_last = None
        for pno, page in enumerate(doc):
            # Both detectors use the same page geometry. Read it once and share it instead
            # of querying PyMuPDF independently for tables and figure regions.
            drawings = page.get_drawings()
            image_info = page.get_image_info()
            # Extract the page's words once: table detection and line rebuild both consume them
            # (each used to call page.get_text("words") again, doubling extraction cost).
            words = page.get_text("words")
            tables = _detect_tables(page, drawings, image_info, words=words)  # [{'bbox', 'md', 'grid_sig'}]
            rects = [tb['bbox'] for tb in tables]
            table_blocks = []
            merged_first = False
            continued_sig = None
            for idx, tb in enumerate(tables):
                md = tb['md']
                # Only the first table of a page can continue the previous page's last table. A
                # matching column grid plus either a reprinted header or a page-edge break marks a
                # single logical table split across pages. Append its rows to the previous table
                # block instead of emitting a separate, malformed table with a data row as header.
                if idx == 0 and prev_last is not None and _sig_compatible(
                        tb['grid_sig'], prev_last['grid_sig']):
                    cur_top = tb['bbox'][1] <= page.rect.height * 0.35
                    prev_bottom = prev_last['bbox'][3] >= prev_last['page_h'] * 0.65
                    if cur_top and prev_bottom:
                        rows = _continuation_rows(md, prev_last['header'])
                        if rows is not None and prev_last.get('block') is not None:
                            extra = "\n".join(rows).strip("\n")
                            if extra:
                                block = prev_last['block']
                                block.markdown = block.markdown.rstrip("\n") + "\n" + extra
                            merged_first = True
                            continued_sig = tb['grid_sig']
                            continue
                table_blocks.append((tb['bbox'], md))
            page_blocks = list(_rebuild_lines(
                page, spans_by_page[pno], skip_rects=rects, tables=table_blocks,
                skip_line_ids=skip_ids_by_page[pno] | vertical_ids_by_page[pno],
                figure_rects=_detect_figure_rects(page, drawings, image_info),
                words=words))
            lines_by_page.append(page_blocks)
            if tables:
                last_tb = tables[-1]
                if merged_first and len(tables) == 1:
                    # The page's only table continued the previous one; keep that block live so a
                    # third page can continue the same table again.
                    prev_last['grid_sig'] = continued_sig
                    prev_last['bbox'] = last_tb['bbox']
                    prev_last['page_h'] = page.rect.height
                else:
                    block = next(
                        (b for b in reversed(page_blocks)
                         if b.kind == 'rendered' and b.metadata.get('bbox') == last_tb['bbox']),
                        None,
                    )
                    if block is not None:
                        prev_last = {
                            'grid_sig': last_tb['grid_sig'],
                            'header': _table_header_cells(last_tb['md']),
                            'bbox': last_tb['bbox'],
                            'page_h': page.rect.height,
                            'block': block,
                        }
                    else:
                        prev_last = None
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
