"""Shared cross-format utilities: numbering-signature detection, heading-level inference, Markdown tables and TOC generation."""

import re
import string
from collections import Counter

# Chinese structural words (第X词) and English structural words (Part/Chapter/... N), used to detect textual structural numbering.
# Note: "部分" must precede "部" so that "第X部分" is not truncated by the shorter "部".
_STRUCT_CN_WORDS = "部分|篇|编|卷|集|部|章|节|条|款|项|目|则"
_STRUCT_EN_WORDS = "Part|Chapter|Section|Article|Clause|Item|Subparagraph|Annex|Appendix"

_STRUCT_RE = re.compile(
    r'^(?:第[零一二三四五六七八九十百千\d]+(' + _STRUCT_CN_WORDS + r')|'
    r'(' + _STRUCT_EN_WORDS + r')\s+[A-Z0-9]+\b)',
    re.IGNORECASE
)

# Chinese annex/appendix numbering (附录A/附录一/附件1/附件 A/附件 一 etc.), mapped to the struct:annex level.
# Chinese 附录/附件 is not a 第X附录 structure, so it cannot reuse _STRUCT_RE and must be detected separately.
_CN_ANNEX_RE = re.compile(r'^(附录|附件)\s*([A-Za-z0-9０-９]+|[一二三四五六七八九十]+)')

# Strict Roman numerals (full-string validation), to avoid mistaking ordinary words like "Mix"/"Civil" for numbering
_ROMAN_RE = re.compile(
    r'M{0,4}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})',
    re.IGNORECASE
)

# Common date formats (dot/slash/hyphen separated, with a 4-digit year), to avoid being mistaken for numbered headings.
# Supports both European day-first (4.5.2016 / 25/8/1984) and year-first (2024.1.1) orders;
# the first or last segment must be a 4-digit year, to avoid hurting real decimal numbering like 1.2.3 / 1.2.11 (prefer false positives over misses).
_DATE_RE = re.compile(
    r'^(?:'
    r'[\d０-９]{1,2}[．.·/／\-][\d０-９]{1,2}[．.·/／\-][\d０-９]{4}'
    r'|'
    r'[\d０-９]{4}[．.·/／\-][\d０-９]{1,2}[．.·/／\-][\d０-９]{1,2}'
    r')$'
)

# Generic numbering-prefix regexes: Arabic/Chinese numeric numbering and letter/Roman numbering.
# Shared by _numbering_signature (signature detection) and _strip_number_prefix (prefix stripping)
# to avoid duplicating the same matching rule in two places and letting them drift apart.
_NUM_PREFIX_RE = re.compile(
    r'^([（(]?)([\d０-９]+(?:[．.·][\d０-９]+)*|[一二三四五六七八九十]+)([）)]?)([、．.])?\s*'
)
_LETTER_PREFIX_RE = re.compile(
    r'^([（(]?)([A-Za-z]+)([）)]?)([．.、])?\s*'
)
# Letter+number annex numbering (A.1/A.1.1/B.2): unlike pure-letter list items (A.), only annex regions participate in heading levels
_LETTER_NUM_RE = re.compile(r'^([A-Za-z])[．.·]([\d０-９]+(?:[．.·][\d０-９]+)*)')


def _dot_kind(ch: str) -> str:
    """Strict format of the decimal-numbering separator: half-width dot / full-width dot / middle dot.

    All three are recognized as a "dot" during per-item detection, but are strictly
    distinguished when heading levels are compared globally.
    """
    if ch == '．':
        return 'dotf'
    if ch == '·':
        return 'dotm'
    return 'dot'


def _numbering_signature(text: str):
    """Return a numbering signature describing the pattern, NOT a hardcoded level.

    Signatures:
      struct:<word>          -- textual structural numbering (第X章/第X条/Article N etc.), <word> is the actual structural word
      num:<dots>:<sep>       -- numeric numbering, <dots> is the dot count, <sep> strictly distinguishes separators:
                                dot(half-width dot)/dotf(full-width dot)/dotm(middle dot)/dun(enumeration comma)/space(space)
      enum:<kind>            -- enumeration numbering (（一）/一、/（1）/1)/a./I.), see implementation for <kind>
    Returns None if no numbering pattern recognized.
    """
    # A whole date string (e.g. 4.5.2016 / 25/8/1984 / 2024.1.1) returns None directly and does not participate in numbering detection
    if _DATE_RE.fullmatch(text.strip()):
        return None

    m = _STRUCT_RE.match(text)
    if m:
        word = m.group(1) or m.group(2)
        if word.isascii():
            word = word.lower()
        return f'struct:{word}'

    # Chinese annex/appendix numbering, at the same level as English Annex/Appendix
    if _CN_ANNEX_RE.match(text):
        return 'struct:annex'

    # Letter+number annex numbering (A.1/A.1.1/B.2): checked before pure-letter list items, to avoid being swallowed by enum:letter
    m = _LETTER_NUM_RE.match(text)
    if m:
        seg = m.group(2)
        dots = 1 + seg.count('.') + seg.count('．') + seg.count('·')
        return f'enum:letter_num:{dots}'

    # Letter/Roman numbering (a./A./(a)/a)/I./II. etc.), must carry parentheses or a separator, to avoid mistaking ordinary words
    m = _LETTER_PREFIX_RE.match(text)
    if m:
        ob, tok, cb, dl = m.groups()
        if ob or cb or dl:
            has_paren = bool(ob and cb) or bool(cb)
            if _ROMAN_RE.fullmatch(tok):
                return 'enum:roman_paren' if has_paren else 'enum:roman'
            if len(tok) == 1:
                return 'enum:letter_paren' if has_paren else 'enum:letter'

    # Arabic/Chinese numeric numbering (supports full-width digits, full/half-width/middle-dot separators, right parenthesis only)
    m = _NUM_PREFIX_RE.match(text)
    if m:
        ob = m.group(1)
        num = m.group(2)
        cb = m.group(3)
        dl = m.group(4)
        has_paren = bool(ob and cb) or bool(cb)

        if re.fullmatch(r'[一二三四五六七八九十]+', num):
            if has_paren or dl:
                return 'enum:cjk_paren' if has_paren else 'enum:cjk'
            return None  # a Chinese number without parentheses must be followed by an enumeration comma/dot, otherwise treat it as a wrapped-line start, not numbering

        # Decimal numbering: count by the actual middle/full-width/half-width dot, strictly distinguishing format
        dotchar = next((c for c in '．.·' if c in num), None)
        if dotchar is not None:
            return f'num:{num.count(dotchar)}:{_dot_kind(dotchar)}'

        if has_paren:
            return 'enum:arab_paren'

        if dl:
            # Separate enumeration comma from dot: an enumeration comma may be a list item, requiring further context judgment
            if dl == '、':
                return 'num:0:dun'
            return 'num:0:dotf' if dl == '．' else 'num:0:dot'

        # No parentheses or separator: a number directly followed by space/text (e.g. "0 核心结论" "1 产品描述").
        # Prefer false positives over misses: as long as the following text is not a quantifier/date continuation, treat it as numbering.
        rest = text[m.end():].strip()
        if _looks_like_heading_after_number(rest):
            return 'num:0:space'
        return None

    return None


_QUANTIFIER_CHARS = "年月日时分秒号页人次个只件家名位所种起度点"


def _looks_like_heading_after_number(rest: str) -> bool:
    """Whether the text after "number+space" looks like a heading: non-empty and not starting with a quantifier/date continuation character.

    Used to exclude body-text wrapped lines like "2024 年"/"3 个方面", avoiding treating the bare number as a heading number.
    """
    if not rest:
        return False
    if rest[0] in _QUANTIFIER_CHARS:
        return False
    return True


def _refine_sig(sig, prev_sig, next_sig):
    """Refine the signature using context, distinguishing "heading" from "list body".

    - Enumeration-comma numbering (1、) is the most ambiguous form in Chinese: consecutive
      enumeration commas are usually a list, while an isolated one (neither neighbor is an
      enumeration-comma item) is more likely a heading;
    - Other signatures are kept as-is (dot/space/structural numbering default to heading, prefer false positives over misses).
    Returns None to mean "not a heading".
    """
    if sig is None or not sig.endswith(':dun'):
        return sig
    # Numbering-continuity signal: if the previous or next is also an enumeration-comma item -> treat as a list item, not part of heading levels
    if (prev_sig is not None and prev_sig.endswith(':dun')) or \
       (next_sig is not None and next_sig.endswith(':dun')):
        return None
    return sig


_SENT_END_CHARS = "。！？!?.；;:："


def _is_sentence_form(text: str) -> bool:
    """Whether the text looks like a sentence: ends with a Chinese/English sentence-final punctuation (。！？!?.；;:：).

    Used for downgrading the deepest decimal numbering: several consecutive same-parent
    items ending with sentence-final punctuation are more likely list body than headings.
    """
    return bool(text) and text.rstrip()[-1] in _SENT_END_CHARS


def _normalize_font(font) -> str:
    """Normalize a font name: strip whitespace, lowercase, drop encoding suffixes like _GB2312, for cross-source comparison."""
    if not font:
        return ''
    f = font.strip().lower()
    f = re.sub(r'[_\-](gb2312|gbk|gb|big5)$', '', f)
    return f


def _strip_number_prefix(text: str) -> str:
    """Strip the leading numbering word (structural/numeric/letter numbering) and return the remaining body.

    Only used to check whether there is substantive content after the number; the matching
    scope stays consistent with _numbering_signature.
    """
    t = text.strip()
    m = _STRUCT_RE.match(t)
    if m:
        return t[m.end():].strip()
    m = _CN_ANNEX_RE.match(t)
    if m:
        return t[m.end():].strip()
    m = _NUM_PREFIX_RE.match(t)
    if m:
        return t[m.end():].strip()
    m = _LETTER_PREFIX_RE.match(t)
    if m:
        return t[m.end():].strip()
    return t


def _content_looks_like_body(text: str) -> bool:
    """Whether the content after the number looks more like body (a clause/full sentence) than a heading phrase."""
    rest = _strip_number_prefix(text)
    if not rest:
        return False  # the number stands alone on its line; body is in the next paragraph
    return _is_sentence_form(rest) or len(rest) >= 50


# If the remaining text after a struct number (Article/Section etc.) starts with these punctuation marks,
# the line is body text wrapped to a paragraph start (e.g. "Article 42;" "Article 51; and"), not a heading.
_SENT_PUNCT_START = set(string.punctuation + '。，；：！？、…—·「」『』（）《》〈〉【】')

# Starting with these conjunctions/relatives after the number is likewise a sentence continuation (e.g. "Article 9 or whether...").
_SENT_CONJUNCTIONS = {
    'or', 'and', 'but', 'nor', 'for', 'so', 'yet',
    'which', 'where', 'that', 'whether', 'unless', 'who', 'whom', 'whose',
    'when', 'while', 'because', 'since', 'though', 'although', 'whereas',
    'however', 'therefore', 'thus', 'hence', 'whereby', 'wherein', 'if',
}


def _is_sentence_continuation(text: str, sig) -> bool:
    """A struct number followed by punctuation or a conjunction -> treat as a body sentence continuation, not a heading.

    Uses generic punctuation/conjunction sets, not case-specific: if the remaining text
    after the number starts with any punctuation or conjunction, the "number" is actually
    a prefix split out of a sentence by line wrapping.
    """
    if not sig or not sig.startswith('struct:'):
        return False
    rest = _strip_number_prefix(text)
    if not rest:
        return False
    if rest[0] in _SENT_PUNCT_START:
        return True
    return rest.split()[0].lower() in _SENT_CONJUNCTIONS


def _refine_struct_continuation(paras, refined):
    """A struct number followed by punctuation/conjunction (sentence continuation) -> downgrade to body."""
    for i, (text, sig, _meta) in enumerate(paras):
        if refined[i] and _is_sentence_continuation(text, refined[i]):
            refined[i] = None


_DECIMAL_PREFIX_RE = re.compile(r'^([\d０-９]+(?:[．.·][\d０-９]+)+)')


def _decimal_prefix(text: str):
    """Return the complete decimal prefix at the start of the text (e.g. 3.3.1), or None if not a decimal number."""
    m = _DECIMAL_PREFIX_RE.match(text)
    return m.group(1) if m else None


def _decimal_parent(prefix: str) -> str:
    """Parent prefix of a decimal number (drop the last segment), e.g. 3.3.1 -> 3.3."""
    m = re.match(r'^(.*)[．.·][\d０-９]+$', prefix)
    return m.group(1) if m else prefix


def _refine_decimal_body(paras, refined):
    """Sentence-form downgrade for numeric numbering (prefer false positives over misses).

    - Space numbering (num:0:space, e.g. "0 核心结论"): a single sentence-form item is downgraded to body.
      A real "number+space" heading is a phrase and does not end with sentence-final
      punctuation; items ending with sentence-final punctuation are mostly
      references/dates/clause continuations and cannot be headings;
    - Decimal numbering (1.1/1.1.1, with dots): >=2 consecutive sentence-form items with the
      same parent are downgraded to body. Decimal numbering is grouped by strict format
      (dot/dotf/dotm); if a deeper level of that format exists within the region, the whole
      level is headings and only the deepest level participates in sentence-form downgrade
      (keeping format consistency within the region: e.g. 3.3 has no children, but when 4.1.1
      exists, 3.3 is still a heading). Single-level numbering (1., no dot) has no decimal
      hierarchy, does not participate here, and is decided uniformly by region visual/context.
    """
    n = len(paras)
    # Space numbering: a single sentence-form item is downgraded (a "number+space" reference/date continuation is isolated, with no sibling to connect)
    for i, (text, _, _meta) in enumerate(paras):
        if refined[i] == 'num:0:space' and _is_sentence_form(text):
            refined[i] = None

    max_dots = {}
    for _, sig, _meta in paras:
        if not sig or not sig.startswith('num:'):
            continue
        parts = sig.split(':')
        if len(parts) == 3 and parts[2] in ('dot', 'dotf', 'dotm'):
            max_dots[parts[2]] = max(max_dots.get(parts[2], 0), int(parts[1]))

    # Precompute for each deepest decimal item: format and parent prefix (only deepest-level entries participate in downgrade)
    kind = [None] * n
    parent = [None] * n
    for i, (text, sig, _meta) in enumerate(paras):
        r = refined[i]
        if not r or not r.startswith('num:'):
            continue
        parts = r.split(':')
        if len(parts) != 3 or parts[2] not in ('dot', 'dotf', 'dotm'):
            continue
        dots = int(parts[1])
        if dots < max_dots[parts[2]]:
            continue
        prefix = _decimal_prefix(text)
        if prefix:
            kind[i] = parts[2]
            parent[i] = _decimal_parent(prefix)

    for i in range(n):
        if kind[i] is None or not _is_sentence_form(paras[i][0]):
            continue
        prev = next((j for j in range(i - 1, -1, -1) if kind[j] == kind[i]), None)
        nxt = next((j for j in range(i + 1, n) if kind[j] == kind[i]), None)
        if (prev is not None and parent[prev] == parent[i] and _is_sentence_form(paras[prev][0])) or \
           (nxt is not None and parent[nxt] == parent[i] and _is_sentence_form(paras[nxt][0])):
            refined[i] = None


def _body_baseline(paras):
    """Compute the body baseline font/size: the most frequent (font, size) in the document.

    Body paragraphs (especially numbered clauses) usually far outnumber headings, so the
    mode is the body font; headings with a different font or bold are judged "emphasized"
    and kept. Returns (None, None) when there is no font/size information.
    """
    font_counter = Counter()
    size_counter = Counter()
    for _text, _sig, meta in paras:
        if not isinstance(meta, dict):
            continue
        font = _normalize_font(meta.get('font'))
        size = meta.get('size')
        if font:
            font_counter[font] += 1
        if size:
            size_counter[size] += 1
    body_font = font_counter.most_common(1)[0][0] if font_counter else None
    body_size = size_counter.most_common(1)[0][0] if size_counter else None
    return body_font, body_size


def _is_emphasized(meta, body_font, body_size):
    """Whether the paragraph is visually emphasized (heading style / bold / italic / font or size different from body).

    Returns True (emphasized -> heading), False (visually like body), None (no visual info, unknown).
    """
    if not isinstance(meta, dict):
        return None
    style = meta.get('style')
    bold = meta.get('bold')
    italic = meta.get('italic')
    font = _normalize_font(meta.get('font'))
    size = meta.get('size')
    if not (style or bold or italic or font or size):
        return None
    if style and 'heading' in str(style).lower():
        return True
    if bold or italic:
        return True
    # When not bold/italic, the size direction decides emphasis:
    # size smaller than body -> footnote/table/reference small text, not emphasized;
    # size abnormally larger than body (>1.5x) -> watermark/metadata large text, not emphasized.
    if size and body_size and size < body_size:
        return False
    if size and body_size and size > body_size * 1.5:
        return False
    if font and body_font and font != body_font:
        return True
    if size and body_size and size != body_size:
        return True
    return False


def _refine_by_visual(paras, refined):
    """Downgrade numbering signatures by visual + content signals.

    A heading is never smaller than body, so text clearly smaller than the body size (figure/plot
    annotation, footnote) is decisive on its own and is downgraded regardless of content. Otherwise
    only when "visually like body (not emphasized) AND content like body (clause/full sentence)" is
    the numbering signature downgraded to body:

    - Missing visual signal (no body baseline, or no metadata for the item) -> keep conservatively, avoid false hurt;
    - Visually emphasized (heading style / bold / italic / font or size different from body) -> real heading, keep;
    - Visually like body but short content (phrase-style heading, e.g. "第一章　总则") -> keep.

    This layer specifically catches struct:* (第X章/第X条/Article) numbering that is
    unconditionally recognized as headings, correcting clauses in body font on their own
    lines from being misclassified as headings.
    """
    body_font, body_size = _body_baseline(paras)
    if body_font is None and body_size is None:
        return
    for i, (text, _sig, meta) in enumerate(paras):
        if not refined[i]:
            continue
        # A heading is never smaller than body: clearly-smaller text (figure/plot annotation) is not a heading,
        # but bold/italic emphasis (e.g. an italic chapter title) can compensate for a smaller size.
        if (isinstance(meta, dict) and meta.get('size') and body_size and meta['size'] < body_size * 0.9
                and _is_emphasized(meta, body_font, body_size) is False):
            refined[i] = None
            continue
        if _is_emphasized(meta, body_font, body_size) is not False:
            continue  # visually emphasized or no info -> keep
        if _content_looks_like_body(text):
            refined[i] = None


_TOC_RE = re.compile(r'(?:[.．·…]{2,}|[-_]{2,}|\t|[ 　]{2,})[ 　]*[\d０-９]{1,4}\s*$')


def _is_annex_boundary(text, sig) -> bool:
    """Whether this is an annex top-level boundary: struct:annex/appendix with no substantive content after the number (pure-numbering line).

    A "mention" of an annex in body text (e.g. "Annex III coupled with:") still has content
    after the number and is not a boundary; a pure-numbering line ("ANNEX I"/"附录A"/"附件1")
    is the annex start.
    """
    if sig not in ('struct:annex', 'struct:appendix'):
        return False
    return _strip_number_prefix(text) == ''


def _refine_toc(paras, refined):
    """Filter out TOC entries: heading text + continuous dot leaders + trailing page number.

    A "title .... page-number" line on a TOC page is just a repeated listing of body
    headings; the body has the real heading lines, so drop the TOC listings here to avoid
    counting the TOC toward heading statistics.
    """
    for i, (text, _sig, _meta) in enumerate(paras):
        if refined[i] and _TOC_RE.search(text):
            refined[i] = None


# TOC-entry page-number stripping: trailing page number led by dot leaders or tab/spaces.
# Word auto-TOC right-aligns with tabs (no dot leaders); hand-written TOCs use dot leaders.
_TOC_PAGE_RE = re.compile(r'(?:[.．·…]{2,}|[-_]{2,}|\t|[ 　]{2,})[ 　]*[\d０-９]{1,4}\s*$')


def _strip_toc_page(text: str) -> str:
    """Strip the page-number part of a TOC entry (dot leaders or tab/spaces + trailing page digits)."""
    return _TOC_PAGE_RE.sub('', text).strip()


def _norm_heading(text: str) -> str:
    """Normalize a heading: strip the numbering prefix, remove all whitespace, lowercase, for matching TOC against body headings."""
    t = _strip_number_prefix(text)
    return re.sub(r'\s+', '', t).lower()


def _extract_toc_entries(paras):
    """Detect a hand-written TOC from paras (dot-leader + page-number entries) and resolve levels by indentation.

    Returns [(normalized title, level), ...]; fewer than 3 entries means no TOC, returns [].
    The indentation hint is meta['indent'] (txt=leading whitespace width, pdf=leading x coordinate, docx=left indent);
    distinct indent values are deduplicated, sorted ascending, and mapped to 1-based levels (shallowest=1).
    """
    idxs = [i for i, (text, _sig, _meta) in enumerate(paras) if _TOC_RE.search(text)]
    if len(idxs) < 3:
        return []
    vals = set()
    for i in idxs:
        meta = paras[i][2]
        if isinstance(meta, dict) and meta.get('indent') is not None:
            vals.add(round(meta.get('indent'), 1))
    rank = {v: k + 1 for k, v in enumerate(sorted(vals))}
    entries = []
    for i in idxs:
        title = _strip_toc_page(paras[i][0])
        if not title:
            continue
        meta = paras[i][2]
        v = meta.get('indent') if isinstance(meta, dict) else None
        level = rank.get(round(v, 1), 1) if v is not None else 1
        entries.append((_norm_heading(title), level))
    return entries


def _match_toc_level(body_text, toc_entries):
    """Match a body heading against TOC entries: equal -> prefix -> containment (tried in strict-to-loose order)."""
    b = _norm_heading(body_text)
    if not b:
        return None
    for t, level in toc_entries:
        if not t:
            continue
        if b == t:
            return level
        if len(t) >= 3 and (b.startswith(t) or t.startswith(b)):
            return level
        if len(t) >= 6 and (t in b or b in t):
            return level
    return None


def _apply_toc_levels(paras, levels, toc_entries):
    """TOC-based correction: if a body heading hits a TOC entry, override its level with the TOC level; otherwise keep the original."""
    if not toc_entries:
        return levels
    new_levels = list(levels)
    for i, lv in enumerate(new_levels):
        if lv is None:
            continue
        toc_lv = _match_toc_level(paras[i][0], toc_entries)
        if toc_lv is not None:
            new_levels[i] = toc_lv
    return new_levels


def _refine_region(paras):
    """Run the full refine chain independently within one region (body or an annex), returning per-item signatures.

    Region boundaries (annex top-level pure-numbering lines) are already split in advance by
    _build_heading_levels, so each step here (context refine / decimal downgrade / sentence
    continuation / visual downgrade / TOC filtering) only applies within the region, keeping
    body and annex numbering levels and body font baselines from interfering. Each step
    mutates refined in place.
    """
    n = len(paras)
    refined = []
    for i, (_text, sig, _meta) in enumerate(paras):
        prev_sig = paras[i - 1][1] if i > 0 else None
        next_sig = paras[i + 1][1] if i + 1 < n else None
        refined.append(_refine_sig(sig, prev_sig, next_sig))
    _refine_decimal_body(paras, refined)
    _refine_struct_continuation(paras, refined)
    _refine_by_visual(paras, refined)
    _refine_toc(paras, refined)
    return refined


def _build_heading_levels(paras, toc_entries=None):
    """Uniformly apply "region split + context refine + level inference" to a list of paragraph-start lines, returning per-item levels.

    paras: list of (text, sig, meta) in document order; text is the cleaned text, sig is the
    signature (may be None), meta is visual metadata (dict, may be None). When meta has no
    info, fall back to pure-text logic.
    Returns a list aligned with paras: level is the 1-based heading level, None means non-heading.

    First split by annex top-level boundaries; each region (body / each annex) independently
    runs the full refine chain and level inference, so body single-level numbering is unaffected
    by annex decimal numbering, body font baselines across regions do not interfere, and annex
    top-level headings are at the same level as body top-level headings (both start from level 1).

    When the document has its own TOC, TOC entries serve as the heading-level ground truth:
    toc_entries are externally parsed entries (e.g. a docx auto-TOC field), and hand-written
    TOCs inside paras are auto-detected by _extract_toc_entries; finally the TOC levels correct
    the body headings (hit=override, miss=keep).
    """
    n = len(paras)
    boundaries = [i for i, (text, sig, _meta) in enumerate(paras)
                  if _is_annex_boundary(text, sig)]
    starts = [0] + boundaries
    refined = [None] * n
    for a, start in enumerate(starts):
        end = boundaries[a] if a < len(boundaries) else n
        refined[start:end] = _refine_region(paras[start:end])

    # Infer levels independently per region (body / each annex); annex top-level headings are at the same level as body top-level headings
    levels = [None] * n
    for a, start in enumerate(starts):
        end = boundaries[a] if a < len(boundaries) else n
        sig_to_level = _infer_heading_levels([
            (paras[i][0], refined[i]) for i in range(start, end) if refined[i]
        ], is_annex_region=(a > 0))
        for i in range(start, end):
            r = refined[i]
            levels[i] = sig_to_level.get(r) if r else None

    # TOC as ground truth: merge hand-written TOC with external TOC entries (docx auto-TOC field) and correct body heading levels
    toc = _extract_toc_entries(paras)
    if toc_entries:
        toc = list(toc_entries) + toc
    if toc:
        levels = _apply_toc_levels(paras, levels, toc)
    return levels


_STRUCT_CN_RANK = {
    '部分': 0, '篇': 0, '编': 0, '卷': 0, '集': 0, '部': 0,
    '章': 1, '节': 2, '条': 3, '款': 4, '项': 4, '目': 4, '则': 4,
}
_STRUCT_EN_RANK = {
    'part': 0, 'chapter': 1, 'section': 2, 'article': 3,
    'clause': 4, 'item': 4, 'subparagraph': 4,
    'annex': 5, 'appendix': 5,
}


def _struct_rank(sig: str) -> tuple:
    """Semantic level key for structural words: Chinese ordered 篇>章>节>条>款, English ordered part>chapter>section>article."""
    word = sig.split(':', 1)[1]
    if word in _STRUCT_CN_RANK:
        return (0, _STRUCT_CN_RANK[word])
    if word in _STRUCT_EN_RANK:
        return (1, _STRUCT_EN_RANK[word])
    return (2, 0)


def _infer_heading_levels(numbered_items, is_annex_region=False):
    """Infer heading levels from document context.

    numbered_items: list of (text, sig) in document order (only items judged as headings).
    is_annex_region: whether this is an annex region (regions are already split by annex
        top-level boundaries). Only within an annex region are annex/appendix treated as
        top level (level 1), and letter-number numbering (A.1/A.1.1) is allowed.
    Returns dict sig -> level (1-based).

    Textual structural numbering (struct:<word>) is sorted by semantic level then assigned
    compressed levels (章>节>条, not by first-appearance order); numeric numbering
    (num:<dots>:<sep>) is assigned by "start offset + dot count", aligning the start offset
    to the minimum dot count; enumeration numbering (enum:<kind>) is downgraded to body when
    structural/numeric numbering exists, and only falls back to first-appearance ordering when
    there is no structural/numeric numbering.
    """
    seen = set()
    ordered = []
    for _, sig in numbered_items:
        if sig and sig not in seen:
            ordered.append(sig)
            seen.add(sig)

    struct_sigs = [s for s in ordered if s.startswith('struct:')]
    num_sigs = [s for s in ordered if s.startswith('num:')]
    letter_num_sigs = [s for s in ordered if s.startswith('enum:letter_num')]

    level_map = {}

    if struct_sigs or num_sigs:
        if is_annex_region:
            # Annex region: annex/appendix is top level, takes level 1 first, other structural words sort below it
            annex_sigs = [s for s in struct_sigs if s in ('struct:annex', 'struct:appendix')]
            other_struct = [s for s in struct_sigs if s not in ('struct:annex', 'struct:appendix')]
            next_level = 1
            for sig in annex_sigs:
                level_map[sig] = next_level
                next_level += 1
            for sig in sorted(other_struct, key=_struct_rank):
                level_map[sig] = next_level
                next_level += 1
        else:
            # Body region: sort struct words by semantic level, avoiding level inversion when 条 appears before 节
            struct_sigs = sorted(struct_sigs, key=_struct_rank)
            next_level = 1
            for sig in struct_sigs:
                level_map[sig] = next_level
                next_level += 1
        base = next_level

        # Align numeric numbering to base by the minimum dot count, avoiding overall shift when num:0 is absent (e.g. starting directly from 1.1)
        if num_sigs:
            min_dots = min(int(s.split(':')[1]) for s in num_sigs)
            for sig in num_sigs:
                level_map[sig] = base + (int(sig.split(':')[1]) - min_dots)

        # Annex region allows letter-number numbering (A.1/A.1.1); body list items (enum:*) are still downgraded
        if is_annex_region and letter_num_sigs:
            min_dots = min(int(s.split(':')[2]) for s in letter_num_sigs)
            for sig in letter_num_sigs:
                level_map[sig] = base + (int(sig.split(':')[2]) - min_dots)
    else:
        next_level = 1
        for sig in ordered:
            level_map[sig] = next_level
            next_level += 1

    return level_map


def _build_doc_title(candidate, file_path) -> str:
    """Unified main-title logic: use the in-document main title if present, otherwise fall back to the filename.

    candidate: candidate main-title text detected by each format (None if absent).
    file_path: source file path; the filename is used as the fallback main title.
    """
    title = (candidate or "").strip()
    return f"# {title}" if title else f"# {file_path.stem}"


def _table_to_md(rows) -> str:
    if not rows:
        return ""
    lines = []
    for i, row in enumerate(rows):
        cells = [c.replace("|", "\\|").replace("_", "\\_").replace("*", "\\*").replace("\n", "<br>").strip() for c in row]
        lines.append("| " + " | ".join(cells) + " |")
        if i == 0:
            lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
    return "\n".join(lines)


def _anchor_slug(text: str) -> str:
    """Generate a heading anchor per GitHub rules: lowercase, remove punctuation (keep Chinese characters), spaces to hyphens."""
    text = text.strip().lower()
    text = re.sub(r'[^\w\s-]', '', text)
    text = re.sub(r'\s+', '-', text)
    text = re.sub(r'-+', '-', text)
    return text.strip('-')


def _build_toc(md_text: str) -> str:
    """Extract headings at all levels from the markdown, generate a GitHub-anchored TOC, and insert it after the file title and before the body.

    Skip the first line (file title) and collect all following H1~H6 headings; duplicate-title anchors get -1/-2 suffixes in order.
    """
    lines = md_text.split("\n")
    heading_re = re.compile(r'^(#{1,6})[ \t]+(.*)$')

    title_idx = None
    for i, line in enumerate(lines):
        if heading_re.match(line):
            title_idx = i
            break
    if title_idx is None:
        return md_text

    headings = []
    used = {}
    for i in range(title_idx + 1, len(lines)):
        m = heading_re.match(lines[i])
        if not m:
            continue
        level = len(m.group(1))
        title = re.sub(r'\*{1,2}', '', m.group(2)).strip()
        if not title:
            continue
        slug = _anchor_slug(title)
        if slug in used:
            used[slug] += 1
            slug = f"{slug}-{used[slug]}"
        else:
            used[slug] = 0
        headings.append((level, title, slug))

    if not headings:
        return md_text

    min_level = min(h[0] for h in headings)
    toc = ["## 目录", ""]
    for level, title, slug in headings:
        indent = "  " * (level - min_level)
        display = title.replace('[', '\\[').replace(']', '\\]')
        toc.append(f"{indent}- [{display}](#{slug})")

    head = lines[:title_idx + 1]
    tail = lines[title_idx + 1:]
    while tail and not tail[0].strip():
        tail = tail[1:]

    return "\n".join(head + [""] + toc + [""] + tail)