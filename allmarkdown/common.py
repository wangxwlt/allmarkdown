"""Shared cross-format utilities: numbering-signature detection, heading-level inference, Markdown tables and TOC generation."""

import re
import string
from collections import Counter
from dataclasses import dataclass, field
from typing import Any


@dataclass(slots=True)
class ContentBlock:
    """Ordered source/render block shared by format adapters.

    Source adapters may retain their native object in ``source``. Text inference only
    consumes paragraph/text-line blocks; rendered blocks such as tables stay atomic.
    Output adapters use ``kind='heading'`` with a relative level, or provide Markdown.
    """

    kind: str
    text: str = ""
    markdown: str = ""
    level: int | None = None
    is_paragraph_start: bool = False
    metadata: dict = field(default_factory=dict)
    source: Any = None


# Shared names with format-specific roles. Keeping the words in one registry prevents
# standalone-heading, peer-level, paper-header, and title-candidate lists from drifting.
_STRUCTURAL_HEADING_ROLES = {
    "preface": {"standalone", "peer", "title_exclusion"},
    "glossary": {"standalone", "peer", "title_exclusion"},
    "references": {"standalone", "peer", "paper_header", "title_exclusion"},
    "contents": {"standalone", "peer", "toc_container", "title_exclusion"},
    "index": {"standalone", "peer", "title_exclusion"},
    "abstract": {"standalone", "peer", "paper_header", "title_exclusion"},
    "appendices": {"standalone", "peer"},
    "acknowledgments": {"standalone", "peer", "paper_header"},
    "acknowledgements": {"standalone", "peer", "paper_header"},
    "acknowledgment": {"paper_header"},
    "appendix": {"paper_header"},
    "table of contents": {"standalone", "peer", "paper_header", "toc_container", "title_exclusion"},
    "author's addresses": {"standalone", "peer"},
}


def _structural_heading_key(text: str, role: str, *, uppercase_only: bool = False,
                            terminal_punctuation: bool = False) -> str | None:
    raw = " ".join((text or "").strip().split())
    if terminal_punctuation:
        raw = raw.rstrip(".:").rstrip()
    if not raw or (uppercase_only and raw != raw.upper()):
        return None
    key = raw.casefold()
    return key if role in _STRUCTURAL_HEADING_ROLES.get(key, ()) else None


def _has_structural_heading_role(text: str, role: str, *, uppercase_only: bool = False,
                                 terminal_punctuation: bool = False) -> bool:
    return _structural_heading_key(
        text, role, uppercase_only=uppercase_only,
        terminal_punctuation=terminal_punctuation,
    ) is not None

# Chinese structural words (第X词) and English structural words (Part/Chapter/... N), used to detect textual structural numbering.
# Note: "部分" must precede "部" so that "第X部分" is not truncated by the shorter "部".
_STRUCT_CN_WORDS = "部分|篇|编|卷|集|部|章|节|条|款|项|目|则"
_STRUCT_EN_WORDS = "Part|Chapter|Section|Article|Clause|Item|Subparagraph"
_STRUCT_EN_ANNEX = "Annex|Appendix"

_STRUCT_RE = re.compile(
    r'^(?:第[零一二三四五六七八九十百千\d]+(' + _STRUCT_CN_WORDS + r')'
    r'|(' + _STRUCT_EN_WORDS + r')'
    r'[ \t]+(?:[0-9]+[A-Za-z]?(?:[．.·][0-9]+)*|[IVXLCDM]+|[A-Z])(?=[\s,;:.。、）)\]／/]|$)'
    r'|(' + _STRUCT_EN_ANNEX + r')(?:[ \t]+(?:[A-Z0-9]+|[IVXLCDM]+))?(?=[ \t:,;.。]|$)'
    r')',
    re.IGNORECASE,
)

_STRUCTURAL_LABEL_ONLY_RE = re.compile(
    r"^(?:article|section|chapter|part|annex|appendix|clause|item|schedule|title|rule)"
    r"(?:[ \t]+(?:[0-9]+[a-z]?|[ivxlcdm]+|[a-z]))?$",
    re.IGNORECASE,
)
_SIMPLE_NUMBER_LABEL_RE = re.compile(
    r"^(?:[0-9０-９]+(?:[．.·][0-9０-９]+)*(?:[.、．])?|"
    r"[A-Z][.、．]|[IVXLCDM]+[.、．])$",
    re.IGNORECASE,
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
# A heading may be introduced by a bare label with no separating punctuation, i.e. the label token
# is followed only by whitespace: a single capital letter ("A Additional Details for BERT"), an
# uppercase Roman numeral ("I GENERAL REQUIREMENTS"), a Chinese numeral ("一 总则") or an Arabic
# number ("1 Introduction"). The label family decides which numbering family the heading joins;
# whether the line really is a heading is then decided by the shared pipeline (layout guard,
# visual emphasis, sentence form, region level inference), not by the label shape alone.
_BARE_LABEL_RE = re.compile(r'^([A-Za-z]+|[\d０-９]+|[一二三四五六七八九十]+)[ \t\u3000]+([^ \t\u3000].*)$')
_BARE_LABEL_MAX_CHARS = 90
_BARE_LABEL_MAX_WORDS = 14
_ROMAN_LETTERS = set('IVXLCDM')
# CJK range check for "is this tail a Chinese/Japanese/Korean title"
_CJK_RE = re.compile(r'[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7af]')
# Mid-sentence punctuation: a Chinese title phrase carries none of these
_CJK_INNER_PUNCT = set('，。；：！？、…（）')

# Words allowed to stay lowercase inside a bare-label title ("A Additional Details for BERT");
# any other lowercase word means the line is prose ("A TCP connection progresses ...").
_BARE_LABEL_CONNECTORS = {
    'a', 'an', 'and', 'as', 'at', 'by', 'for', 'from', 'in', 'into', 'of', 'on', 'or',
    'the', 'to', 'with', 'without', 'via', 'per',
}


def _is_title_phrase(tail: str) -> bool:
    """Whether the text after a bare label reads as a title phrase rather than prose.

    One shared test for every label family (letter / Roman / Chinese numeral), so the same
    combined rules apply everywhere: short, not a sentence, at least one capitalized word, no
    lowercase word other than a short connector, and never opening with a connector ("for
    BERT" continues a wrapped heading instead of starting a new one). CJK titles carry no
    letter case, so they are judged by length and by the absence of clause punctuation.
    """
    tail = tail.strip()
    if not tail or len(tail) > _BARE_LABEL_MAX_CHARS:
        return False
    if _is_sentence_form(tail):
        return False
    if _CJK_RE.search(tail):
        return (len(tail) <= 40
                and tail[0] not in _QUANTIFIER_CHARS
                and not any(ch in _CJK_INNER_PUNCT for ch in tail))
    words = tail.split()
    if not words or len(words) > _BARE_LABEL_MAX_WORDS:
        return False
    if words[0].strip('.,:;()[]"\'').lower() in _BARE_LABEL_CONNECTORS:
        return False
    has_capital = False
    for word in words:
        core = word.strip('.,:;()[]\u2013\u2014-')
        if not core:
            continue
        if core.isupper() or core[:1].isupper():
            has_capital = True
            continue
        if core.lower() in _BARE_LABEL_CONNECTORS:
            continue
        return False
    return has_capital


def _bare_label_heading(text: str):
    """Numbering signature for a "bare label + title phrase" heading, or None.

    A single capital letter joins the letter-section family (structural, unlike a letter
    list item "A."), an uppercase Roman numeral joins the Roman family, and a Chinese
    numeral joins the numeric family; a multi-letter label only counts when it is a Roman
    numeral, so ordinary words ("Table of Contents") are never read as labels.
    """
    m = _BARE_LABEL_RE.match(text.strip())
    if not m:
        return None
    label, tail = m.group(1), m.group(2)
    if not _is_title_phrase(tail):
        return None
    if label.isascii() and label.isalpha():
        if len(label) == 1:
            return 'enum:roman' if label in _ROMAN_LETTERS else 'enum:letter_head'
        if label.isupper() and _ROMAN_RE.fullmatch(label):
            return 'enum:roman'
        return None
    if _CJK_RE.search(label):
        return 'num:0:space'
    return None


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
        word = m.group(1) or m.group(2) or m.group(3)
        if word.isascii():
            word = word.lower()
        return f'struct:{word}'

    # Chinese annex/appendix numbering, at the same level as English Annex/Appendix
    if _CN_ANNEX_RE.match(text):
        return 'struct:annex'

    # Standalone uppercase structural words are peers of top-level numbered sections.
    standalone = _structural_heading_key(
        text, "standalone", uppercase_only=True, terminal_punctuation=True
    )
    if standalone:
        return f'struct:{standalone}'

    # Bare-label heading ("A Additional Details", "I GENERAL REQUIREMENTS", "一 总则"), checked
    # before letter list items so the label is not swallowed as an enumeration marker
    bare_sig = _bare_label_heading(text)
    if bare_sig and not _is_sentence_form(text):
        return bare_sig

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
            # A single letter is a letter-section label ("C. ImageNet Localization"), not a Roman
            # numeral: one-character Roman numerals are indistinguishable from letters, and outline
            # numbering writes Roman numerals with two or more characters ("II."), so reading "C."
            # as Roman C would put sibling appendix sections in different families.
            if len(tok) > 1 and _ROMAN_RE.fullmatch(tok):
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
            # A Chinese numeral with no separator is numbering only when a title phrase follows
            # ("一 总则"); otherwise it is a wrapped body line ("一 般情况下 ...").
            if _is_title_phrase(text[m.end():]):
                return 'num:0:space'
            return None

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


def _has_heading_number_prefix(text: str) -> bool:
    """Whether a line starts with a numbering/structural token used by heading inference."""
    return _numbering_signature((text or "").strip()) is not None


def _is_number_only_heading_label(text: str) -> bool:
    """Whether a line contains only a shared numbering token or structural label."""
    t = (text or "").strip()
    if not t:
        return False
    if _STRUCTURAL_LABEL_ONLY_RE.fullmatch(t) or _SIMPLE_NUMBER_LABEL_RE.fullmatch(t):
        return True
    return _has_heading_number_prefix(t) and not _strip_number_prefix(t)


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


def _is_sentence_continuation(text: str, sig, meta=None) -> bool:
    """A struct number followed by punctuation or a conjunction -> treat as a body sentence continuation, not a heading.

    Uses generic punctuation/conjunction sets, not case-specific: if the remaining text
    after the number starts with any punctuation or conjunction, the "number" is actually
    a prefix split out of a sentence by line wrapping.

    Annex/appendix titles are the one exception: "Appendix for ...", "Annex to ..." are
    ordinary title forms, so an emphasized (bold) annex/appendix line is kept as a heading.
    """
    if not sig or not sig.startswith('struct:'):
        return False
    if sig in ('struct:annex', 'struct:appendix'):
        if isinstance(meta, dict) and meta.get('bold'):
            return False
        rest_annex = _strip_number_prefix(text)
        if rest_annex[:1] in (':', '\uFF1A', '-', '\u2013', '\u2014'):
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
        if refined[i] and _is_sentence_continuation(text, refined[i], _meta):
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
    """Compute the body baseline font/size: the (font, size) that carries the most text.

    Weighting by character volume instead of paragraph count keeps the baseline on the
    typography that actually sets the running text. Paragraph count is easily skewed: short
    labels, table cells, list markers and footnote lines are many but tiny, so they can
    outvote the body even though almost none of the document is set that way. Character
    volume is dominated by real body text by definition, so the body size stays correct even
    when a document ends with long annexes set slightly smaller than the main text (EU acts:
    main text 9.6pt, annexes 8.5pt) instead of drifting to the annex size.

    Returns (None, None) when there is no font/size information.
    """
    font_weight = Counter()
    size_weight = Counter()
    for text, _sig, meta in paras:
        if not isinstance(meta, dict):
            continue
        weight = max(len(text), 1)
        font = _normalize_font(meta.get('font'))
        size = meta.get('size')
        if font:
            font_weight[font] += weight
        if size:
            size_weight[size] += weight
    body_font = font_weight.most_common(1)[0][0] if font_weight else None
    body_size = size_weight.most_common(1)[0][0] if size_weight else None
    return body_font, body_size


def _quantile(values, q):
    """Linear-interpolated quantile of a numeric sample; None for an empty sample."""
    if not values:
        return None
    xs = sorted(values)
    if len(xs) == 1:
        return xs[0]
    pos = (len(xs) - 1) * q
    lo = int(pos)
    hi = min(lo + 1, len(xs) - 1)
    return xs[lo] + (xs[hi] - xs[lo]) * (pos - lo)


_SIZE_RANK_STEP = 0.5  # pt: the smallest size difference typographers use to signal a rank
_SIZE_RANK_MIN_SHARE = 0.02  # share of the document's characters below which a cluster is rare


def _size_ranks(size_weight):
    """Cluster the font sizes a document is set in and return (bounds, body rank, shares).

    Font size is a rank signal, not a magnitude: a 10pt heading under a 12pt one matters, while
    the same 1pt difference is meaningless between a 8.5pt footnote and the 9.5pt text it
    annotates. Clusters are cut wherever two sizes in use are at least _SIZE_RANK_STEP apart,
    which is exactly the gap at which a reader perceives a level change. A document set entirely
    in one size therefore yields a single cluster and no size evidence at all, instead of a rank
    for every rounding difference.

    A cluster carrying almost no text is folded into its neighbour only when it sits within one
    typographic step of it -- the document's own step, measured as the median gap between the
    clusters that carry real text. A rare cluster set clearly apart from everything else is not
    noise but a rank of its own: the title of a paper and a cover banner both carry few
    characters and both stand far above the body, so folding by share alone would erase exactly
    those ranks.

    Bounds are returned as [(lo, hi), ...] ordered smallest first; the body rank is the cluster
    holding the most characters, matching _body_baseline; shares are the character share of each
    cluster, which lets a caller tell a rare rank from a common one.
    """
    if not size_weight:
        return [], None, []
    sizes = sorted(size_weight)
    clusters = []  # [lo, hi, weight]
    for size in sizes:
        weight = size_weight[size]
        if clusters and size - clusters[-1][1] < _SIZE_RANK_STEP:
            clusters[-1][1] = size
            clusters[-1][2] += weight
        else:
            clusters.append([size, size, weight])
    total = sum(size_weight.values())
    step = _size_step(clusters, total)
    while len(clusters) > 1:
        weak = [c for c in clusters if c[2] < total * _SIZE_RANK_MIN_SHARE]
        foldable = []
        for victim in weak:
            idx = clusters.index(victim)
            for j in (idx - 1, idx + 1):
                if 0 <= j < len(clusters) and abs(clusters[j][0] - victim[0]) <= step:
                    foldable.append(victim)
                    break
        if not foldable:
            break
        victim = min(foldable, key=lambda c: c[2])
        idx = clusters.index(victim)
        neighbours = [j for j in (idx - 1, idx + 1) if 0 <= j < len(clusters)]
        host = min(neighbours, key=lambda j: abs(clusters[j][0] - victim[0]))
        clusters[host][0] = min(clusters[host][0], victim[0])
        clusters[host][1] = max(clusters[host][1], victim[1])
        clusters[host][2] += victim[2]
        del clusters[idx]
    bounds = [(c[0], c[1]) for c in clusters]
    body_rank = max(range(len(clusters)), key=lambda i: clusters[i][2])
    shares = [c[2] / total for c in clusters]
    return bounds, body_rank, shares


def _size_step(clusters, total):
    """The document's typographic step: the median gap between the clusters carrying real text.

    A document sets its body, its headings and its small print at three sizes; the gap between
    those is the step a reader perceives. When fewer than two clusters carry real text there is
    no step to measure, and _SIZE_RANK_STEP is the smallest gap that still reads as a level.
    """
    substantial = [c for c in clusters if c[2] >= total * _SIZE_RANK_MIN_SHARE]
    if len(substantial) < 2:
        return _SIZE_RANK_STEP
    gaps = [substantial[i + 1][0] - substantial[i][1] for i in range(len(substantial) - 1)]
    step = _quantile(gaps, 0.5)
    return step if step and step >= _SIZE_RANK_STEP else _SIZE_RANK_STEP


class _DocStats:
    """Document-internal distributions that heading signals are measured against.

    Heading rules need thresholds, and every threshold here is a position in the document's own
    distribution -- a quantile of line length, of the gap before a line, of line width, of the
    centring residual -- instead of a constant in points or characters. A constant fitted to an
    A4 single-column page is wrong for a 70-column plain-text RFC, a two-column journal page or
    an act set in 9.6pt; a quantile adapts to each of them. The quantities are derived from the
    same (text, meta) triples every adapter already produces, so one implementation serves all
    input formats: pdf contributes geometry, docx contributes style and size, txt contributes
    nothing but text, and the length quantiles -- which carry most of the textual evidence --
    work in all three.

    Font sizes are handled as ranks rather than ratios for the same reason: see _size_ranks.
    """

    __slots__ = ('len_q1', 'len_median', 'len_q3', 'gap_median', 'gap_p90', 'width_q3', 'sym_tol',
                 '_size_bounds', '_size_shares', 'body_size_rank')

    def __init__(self, lengths=(), gaps=(), widths=(), residuals=(), size_weight=None):
        self.len_q1 = _quantile(lengths, 0.25)
        self.len_median = _quantile(lengths, 0.5)
        self.len_q3 = _quantile(lengths, 0.75)
        self.gap_median = _quantile(gaps, 0.5)
        self.gap_p90 = _quantile(gaps, 0.9)
        self.width_q3 = _quantile(widths, 0.75)
        # The best centring the document actually achieves, floored by a numerical epsilon so that
        # coordinate rounding cannot turn a centred line into a non-centred one.
        tol = _quantile(residuals, 0.1)
        self.sym_tol = max(tol, 0.02) if tol is not None else None
        self._size_bounds, self.body_size_rank, self._size_shares = _size_ranks(size_weight or {})

    @classmethod
    def from_paras(cls, paras):
        """Measure the distributions from a paragraph list of (text, sig, meta) triples."""
        lengths, gaps, widths, spans = [], [], [], []
        size_weight = Counter()
        for text, _sig, meta in paras:
            lengths.append(len(text or ''))
            if not isinstance(meta, dict):
                continue
            size = meta.get('size')
            if size:
                size_weight[round(size, 1)] += max(len(text or ''), 1)
            gap = meta.get('gap_before')
            if gap is not None and gap > 0:
                gaps.append(gap)
            x0, x1 = meta.get('x0'), meta.get('x1')
            left, right = meta.get('col_x0'), meta.get('col_x1')
            if x0 is None or x1 is None:
                continue
            widths.append(x1 - x0)
            if left is not None and right is not None and right > left:
                spans.append((x0, x1, left, right))
        width_q3 = _quantile(widths, 0.75)
        # Symmetry is measured only on lines narrower than the widest lines of the column: a
        # full-width line carries no padding on either side, so including it would report a
        # spurious residual of zero and make every justified body line look centred.
        residuals = []
        for x0, x1, left, right in spans:
            if width_q3 is not None and (x1 - x0) >= width_q3:
                continue
            residuals.append(abs((x0 - left) - (right - x1)) / (right - left))
        return cls(lengths, gaps, widths, residuals, size_weight)

    def is_short(self, text):
        """Whether the line is shorter than the document's lower-quartile line."""
        if self.len_q1 is None or self.len_median is None or self.len_q1 >= self.len_median:
            return False
        return len(text) <= self.len_q1

    def is_long(self, text):
        """Whether the line runs at least a typical full line of the document."""
        return self.len_median is not None and len(text) >= self.len_median

    def size_rank(self, size):
        """Rank of the size's cluster among the document's size clusters, smallest first.

        The query is rounded to the same 0.1pt grid the clusters were built on: a PDF reports
        8.529399871826172 for text set at 8.5pt, and comparing that raw value with a cluster
        bound of 8.5 would place every ordinary body line one rank above the body. A size that
        no text in the document uses falls between two clusters and takes the rank of the one
        above it, keeping the function monotonic in size.
        """
        if size is None or not self._size_bounds:
            return None
        size = round(size, 1)
        return sum(1 for _lo, hi in self._size_bounds if hi < size)

    def size_share(self, size):
        """Character share of the cluster the size belongs to, or None when there is no such cluster.

        A cluster that carries almost no text can be a cover banner, a series label or a stray
        glyph run rather than a rank the document uses for structure, so callers weigh a size
        step differently depending on how much of the document is set in it.
        """
        rank = self.size_rank(size)
        if rank is None or not self._size_shares:
            return None
        if rank >= len(self._size_shares):
            # Above every cluster measured here: no text in this region is set that large, so it
            # carries no share and is treated as a rare rank.
            return 0.0
        return self._size_shares[rank]

    def is_larger(self, size):
        """Whether the size is set in a higher typographic rank than the body text."""
        rank = self.size_rank(size)
        if rank is None or self.body_size_rank is None:
            return False
        return rank > self.body_size_rank

    def is_smaller(self, size):
        """Whether the size is set in a lower typographic rank than the body text."""
        rank = self.size_rank(size)
        if rank is None or self.body_size_rank is None:
            return False
        return rank < self.body_size_rank

    def has_extra_gap(self, gap):
        """Whether the vertical space before a line exceeds the document's ordinary line gap.

        Lines are separated by their leading, a paragraph by more. Comparing against the document's
        own top decile of gaps captures that extra space whatever its absolute size, and a document
        with uniform spacing yields no evidence at all rather than evidence everywhere.
        """
        if gap is None or self.gap_median is None or self.gap_p90 is None:
            return False
        if self.gap_p90 <= self.gap_median:
            return False
        return gap >= self.gap_p90


def _has_inline_emphasis(meta) -> bool:
    """Whether source formatting explicitly marks text as bold or italic."""
    return isinstance(meta, dict) and bool(meta.get('bold') or meta.get('italic'))


def _is_emphasized(meta, body_font, body_size, stats=None):
    """Whether the paragraph is visually emphasized (heading style / bold / italic / font or size different from body).

    Returns True (emphasized -> heading), False (visually like body), None (no visual info, unknown).

    Size is judged by typographic rank (stats.is_larger / is_smaller) whenever the document's
    size clusters are available, so a 1pt step means "a level up" in a 9pt document and in an
    18pt one alike, and a document set in a single size yields no size evidence at all. The
    ratio comparison is only a fallback for a caller that has no statistics to hand.
    """
    if not isinstance(meta, dict):
        return None
    style = meta.get('style')
    bold = meta.get('bold')
    italic = meta.get('italic')
    font = _normalize_font(meta.get('font'))
    size = meta.get('size')
    align = meta.get('align')
    if not (style or bold or italic or font or size or align):
        return None
    if style and 'heading' in str(style).lower():
        return True
    if _has_inline_emphasis(meta):
        return True
    if str(meta.get('align') or '') == 'center':
        return True
    # When not bold/italic, the size direction decides emphasis: a rank step below the body is
    # footnote/table/reference small text and is not emphasized. Cover and watermark banners are
    # excluded by region before this point, so nothing needs to be demoted for being very large.
    if size and stats is not None and stats.size_rank(size) is not None:
        if stats.is_smaller(size):
            return False
    elif size and body_size and size < body_size:
        return False
    if font and body_font and font != body_font:
        return True
    # A size in a higher cluster than the body is a rank step, whatever its point difference; the
    # ratio comparison only applies when the caller has no document statistics to rank against.
    if size and body_size:
        if stats is not None and stats.size_rank(size) is not None:
            return stats.is_larger(size)
        return size >= body_size * 1.15
    return False


_BODY_LEAD_WORDS = {
    'if', 'the', 'this', 'these', 'those', 'it', 'we', 'you', 'they', 'a', 'an', 'and', 'or', 'but',
    'when', 'where', 'which', 'that', 'how', 'for', 'to', 'in', 'on', 'of', 'as', 'by', 'with',
    'from', 'at', 'there', 'its', 'once', 'otherwise', 'however', 'while', 'such', 'each', 'any',
}


def _looks_like_sentence_opening(text, stats=None):
    """Whether the text after the number opens like a running clause (long + function word), used when there is no visual signal.

    Title-style headings are noun phrases ("19.4 Differences Between HTTP Entities and RFC 2045 Entities")
    and never open with "If/The/When"; clauses in body text do. The length gate only keeps a
    short phrase like "3. If needed" from being read as a clause, so it is the document's own
    lower-quartile line length: at least as much text as the shortest quarter of its body lines
    carry. A median would demand a typical full line and miss the shorter clauses a narrow
    text sets.
    """
    rest = _strip_number_prefix(text)
    if stats is None or stats.len_q1 is None or len(rest) < stats.len_q1:
        return False
    words = rest.split()
    return bool(words) and words[0].strip('(（"\'').lower() in _BODY_LEAD_WORDS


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
    stats = _DocStats.from_paras(paras)
    if body_font is None and body_size is None:
        # No visual metadata at all (plain txt): keep the conservative branch, but a long clause that
        # opens with a function word ("If the connection does not exist ...") is still body text.
        for i, (text, _sig, _meta) in enumerate(paras):
            if refined[i] and _looks_like_sentence_opening(text, stats):
                refined[i] = None
        return
    for i, (text, _sig, meta) in enumerate(paras):
        if not refined[i]:
            continue
        # A heading is never smaller than body: clearly-smaller text (figure/plot annotation) is not a heading,
        # but bold/italic emphasis (e.g. an italic chapter title) can compensate for a smaller size.
        if (isinstance(meta, dict) and meta.get('size') and stats.is_smaller(meta['size'])
                and _is_emphasized(meta, body_font, body_size, stats) is False):
            refined[i] = None
            continue
        if _is_emphasized(meta, body_font, body_size, stats) is not False:
            continue  # visually emphasized or no info -> keep
        if _content_looks_like_body(text):
            refined[i] = None


_LAYOUT_GAP_RE = re.compile(r'[ \t]{2,}')
# Leaderboard/table cells: "#1", "#2"/"#L" header tokens, and bare numeric/symbol tokens ("1", "3.2", "--", "NaN")
_LAYOUT_CELL_TOKEN_RE = re.compile(r'(?:#\s?[A-Za-z0-9]{1,3}|[\d.,:;%\uFF05]+|[-\u2013\u2014~=<>|/\\*+_]{1,4})')
_SYMBOL_TOKEN_RE = re.compile(r'[-\u2013\u2014~=<>|/\\*+_]{2,4}')
# A short parenthetical fragment after the number ("1. (Close)", "6.  (2 MSL)") is a figure label, not a heading
_PAREN_ONLY_RE = re.compile(r'^[(\uFF08][^)\uFF09]{0,20}[)\uFF09]?$')


_PADDED_TITLE_MAX_CHARS = 8


def _is_padded_short_title(text: str) -> bool:
    """Whether a struct label carries a short title padded with wide spaces, e.g. "第一章　总　则".

    Chinese official documents centre a two-character title with wide spaces, so the extra gaps
    are typographic padding rather than table columns. The label plus a very short title is
    therefore exempt from the column-gap gate.
    """
    m = _STRUCT_RE.match(text.strip())
    if not m:
        return False
    body = re.sub(r'[ \t\u3000]+', '', text[m.end():])
    return 0 < len(body) <= _PADDED_TITLE_MAX_CHARS


def _looks_like_layout_row(text, meta=None):
    """Whether the line is a table row / ASCII figure (state machine, box drawing) instead of a heading.

    Layout rows are gated before heading recognition: once matched they never become headings.
    Signals: two or more multi-space column gaps (table columns), protocol markers (<SEQ=/CTL=/-->),
    box-drawing pipes, a symbol-dominated line, or three or more column gaps recorded in
    meta['cols'] (PDF words are re-joined with single spaces, so gaps are counted at extraction).
    """
    t = (text or '').strip()
    if not t:
        return False
    # Plain-text sources have no font or coordinate metadata. A modest ASCII indent is
    # therefore a reusable layout signal for diagrams and table rows; preserve CJK
    # paragraph indentation and deeply centered masthead lines.
    if isinstance(meta, dict) and meta.get('plain_text_indent') is not None:
        indent = meta['plain_text_indent']
        if 4 <= indent <= 18 and not _CJK_RE.search(t):
            return True
    # A short struct title padded with wide spaces ("第一章\u3000总\u3000则") is not a table row.
    if len(_LAYOUT_GAP_RE.findall(t)) >= 2 and not _is_padded_short_title(t):
        return True
    if t.count('|') >= 2:
        return True
    if sum(1 for ch in t if ch in '-=<>|+/_') >= max(8, int(len(t) * 0.4)):
        return True
    if isinstance(meta, dict) and (meta.get('cols') or 0) >= 3:
        return True
    # Whole tokens only (substring counting would let ".4" and commas in a normal heading count as cells)
    cell_tokens = [tok for tok in t.split()
                   if _LAYOUT_CELL_TOKEN_RE.fullmatch(tok) and any(ch.isdigit() for ch in tok)]
    symbol_tokens = [tok for tok in t.split() if _SYMBOL_TOKEN_RE.fullmatch(tok)]
    if len(cell_tokens) + len(symbol_tokens) >= 3:
        return True
    rest = _strip_number_prefix(t)
    if rest and _PAREN_ONLY_RE.match(rest):
        return True
    return False


def _refine_layout(paras, refined):
    """Drop numbering signatures on table/ASCII-figure layout rows (layout gate runs before heading recognition)."""
    for i, (text, _sig, meta) in enumerate(paras):
        if refined[i] and _looks_like_layout_row(text, meta):
            refined[i] = None


_TOC_RE = re.compile(r'(?:[.．·…]{2,}|[-_]{2,}|\t|[ 　]{2,})[ 　]*[\d０-９]{1,4}\s*$')


def _is_annex_boundary(text, sig) -> bool:
    """Whether this is an annex top-level boundary: struct:annex/appendix opening a region.

    Three shapes count as the annex start: a pure-numbering line ("ANNEX I"/"附录A"/"附件1"),
    a numbering label whose title follows ("ANNEX I" then "ESSENTIAL REQUIREMENTS"), and the
    usual "ANNEX I ESSENTIAL REQUIREMENTS" on one line. A running mention of an annex in body
    prose ("Annex III coupled with the provisions of Article 5") starts with a lowercase
    continuation word or reads as a sentence, and must not split the document.

    The title that follows the label opens with a capital letter, a digit or a CJK character:
    CJK text carries no case, so "附录A 概述" and "附件1 技术要求" are annex starts exactly
    like "ANNEX I ESSENTIAL REQUIREMENTS", while a running mention ("附件1规定了...") still
    reads as a sentence and is rejected above.
    """
    if sig not in ('struct:annex', 'struct:appendix'):
        return False
    rest = _strip_number_prefix(text).strip()
    if not rest:
        return True
    if len(rest) > 100 or _is_sentence_form(rest):
        return False
    first = rest[0]
    return first.isupper() or first.isdigit() or bool(_CJK_RE.match(first))


def _refine_toc(paras, refined):
    """Filter out TOC entries: heading text + continuous dot leaders + trailing page number.

    A "title .... page-number" line on a TOC page is just a repeated listing of body
    headings; the body has the real heading lines, so drop the TOC listings here to avoid
    counting the TOC toward heading statistics.
    """
    for i, (text, _sig, _meta) in enumerate(paras):
        if not refined[i]:
            continue
        if _TOC_RE.search(text):
            refined[i] = None
            continue
        # TOC container labels are navigation, not section headings.
        if _has_structural_heading_role(text, "toc_container"):
            refined[i] = None


# A line that is nothing but a date ("June 1999", "1 December 2026", "1999-06-01") is cover or
# running matter, never a section heading, even when it carries no numbering and sits alone.
_DATE_LINE_RE = re.compile(
    r"^(?:"
    r"(?:january|february|march|april|may|june|july|august|september|october|november|december"
    r"|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)(?:[a-z]*)[.,]?\s*(?:\d{1,2}[.,]?\s*)?\d{4}"
    r"|\d{1,2}[.,]?\s*(?:january|february|march|april|may|june|july|august|september|october"
    r"|november|december|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)(?:[a-z]*)[.,]?\s*\d{4}"
    r"|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}"
    r"|\d{1,2}[-/.]\d{1,2}[-/.]\d{4}"
    r")\s*$",
    re.IGNORECASE,
)

_CODE_SYMBOLS = set('[]{}()"\'=;<>|#*\\/')


def _looks_like_code_line(text: str) -> bool:
    """Whether a numbered-looking line is source/grammar code rather than a heading phrase.

    Protocol documents and manuals put ABNF, pseudo-code and command syntax at line starts, often
    behind a number ("1#( codings [ \";\" \"q\" \"=\" qvalue ] )"). Such a line is mostly punctuation
    with almost no prose, so it must not be read as a numbered heading.
    """
    body = re.sub(r"^[0-9.\u3001\uFF0E]+\s*", "", text).strip()
    if len(body) < 8:
        return False
    letters = sum(ch.isalpha() for ch in body)
    symbols = sum(ch in _CODE_SYMBOLS for ch in body)
    return symbols >= 3 and letters < len(body) * 0.6


def _refine_non_body(paras, refined):
    """Drop headings that are page furniture rather than document structure.

    Covers the two text-only shapes: a bare date line, and a code/grammar line that happens to
    start with a number. Both are common to every format, so the rule lives here instead of in
    each converter.
    """
    for i, (text, _sig, _meta) in enumerate(paras):
        if not refined[i]:
            continue
        if _DATE_LINE_RE.match(text.strip()) or _looks_like_code_line(text):
            refined[i] = None


# ---------------------------------------------------------------------------
# Heading evidence table
# ---------------------------------------------------------------------------
# Heading recognition is a judgment over several independent layout signals, not a chain of
# single-signal rules. A paragraph that carries only one weak signal (a short line, say) is
# ordinary body text; a real heading accumulates evidence (numbering, a larger font step,
# emphasis, extra vertical space, centring). Scoring the signals keeps the decision auditable:
# every weight below states how reliable that signal is across document families, and the
# threshold states how much corroboration a heading needs. Signals are grouped by reliability so
# that weak evidence can never add up to a heading on its own.
_HEADING_EVIDENCE_MIN = 5.0
_EVIDENCE_VETO = -1e9

# Strong signals: typography or vocabulary that a document only applies to structure -- a numbering
# signature, a font step above the running text, a structural word (Abstract/References/...).
# At least one strong signal is required, because the medium signals below also show up in ordinary
# body text and front matter (bold list labels, centred cover lines, extra space before a paragraph).
_EVIDENCE_STRONG = {'numbering': 3.0, 'larger_font': 3.0, 'structural_word': 3.0}
# Medium signals: reliable when corroborated, unreliable on their own.
_EVIDENCE_MEDIUM = {'emphasis': 1.5, 'centered': 1.5, 'spacing': 1.5}
# Weak signals: each is common in body text too, so they only corroborate.
_EVIDENCE_WEAK = {'no_terminal_punct': 1.0, 'short_line': 1.0, 'single_line': 0.5}


def _ends_like_sentence(text: str) -> bool:
    """Whether the line ends with sentence-final punctuation (the inverse of _is_sentence_form)."""
    return _is_sentence_form(text)


def _is_centered(meta, stats=None) -> bool:
    """Whether a line is horizontally centred on its column/page.

    A centred line sits symmetric around the middle of the text area: it carries padding on both
    sides and those paddings are equal. The tolerances come from the document itself -- a line as
    wide as the widest lines of the column fills it and is body text (justified text is symmetric
    by definition), and the admissible asymmetry is the best centring the document actually
    achieves -- so tightly and loosely set documents each get a threshold that fits them. When
    there are no coordinates the source alignment flag is used instead, which keeps the signal
    working for formats that report alignment but not geometry.
    """
    if not isinstance(meta, dict):
        return False
    if str(meta.get('align') or '') == 'center':
        return True
    x0, x1, page_w = meta.get('x0'), meta.get('x1'), meta.get('page_w')
    left, right = meta.get('col_x0'), meta.get('col_x1')
    if x0 is None or x1 is None:
        return False
    if left is None or right is None:
        if page_w is None:
            return False
        left, right = 0.0, float(page_w)
    span = right - left
    if span <= 0:
        return False
    if stats is not None and stats.width_q3 is not None and (x1 - x0) >= stats.width_q3:
        return False
    pad_l, pad_r = x0 - left, right - x1
    # A centred line has real padding on both sides; a line touching either edge is aligned to it.
    if pad_l <= 0 or pad_r <= 0:
        return False
    tol = stats.sym_tol if stats is not None and stats.sym_tol is not None else 0.02
    return abs(pad_l - pad_r) <= span * tol


def _heading_evidence(text, sig, meta, ctx):
    """Score a paragraph's layout signals and return (score, signals).

    ctx carries the document-level baselines the signals are measured against:
      stats       -- _DocStats, the document's own distributions of line length, line gap,
                     line width, centring residual and font-size rank;
      single_line -- whether the paragraph occupies exactly one visual line.

    A negative score is a hard veto: content that can never be document structure regardless of
    how it is typeset (figure labels, table rows, dates, code, running sentences).
    """
    t = (text or '').strip()
    if not t:
        return _EVIDENCE_VETO, {'empty': _EVIDENCE_VETO}
    if isinstance(meta, dict) and meta.get('figure'):
        return _EVIDENCE_VETO, {'figure_content': _EVIDENCE_VETO}
    if _looks_like_layout_row(t, meta):
        return _EVIDENCE_VETO, {'layout_row': _EVIDENCE_VETO}
    if _DATE_LINE_RE.match(t) or _looks_like_code_line(t):
        return _EVIDENCE_VETO, {'non_body_line': _EVIDENCE_VETO}
    if _is_sentence_form(t):
        return _EVIDENCE_VETO, {'sentence_form': _EVIDENCE_VETO}

    signals = {}
    if sig:
        signals['numbering'] = _EVIDENCE_STRONG['numbering']
    size = meta.get('size') if isinstance(meta, dict) else None
    stats = ctx.get('stats')
    # A font set in a higher cluster than the body is a rank step; see _size_ranks. A document
    # whose text is all one size produces no evidence here rather than a step per point.
    if stats is not None and stats.is_larger(size):
        # A rank that carries almost no text can be a cover banner, a series label or a stray
        # glyph run instead of a heading level, so it counts as a font step only when another
        # signal corroborates that the line is structure. A common rank needs no such support:
        # the document sets a whole level of its structure in it.
        share = stats.size_share(size)
        corroborated = (bool(sig) or _has_inline_emphasis(meta)
                        or _has_structural_heading_role(t, 'peer') or _is_centered(meta, stats))
        if corroborated or share is None or share >= _SIZE_RANK_MIN_SHARE:
            signals['larger_font'] = _EVIDENCE_STRONG['larger_font']
    if _has_inline_emphasis(meta):
        signals['emphasis'] = _EVIDENCE_MEDIUM['emphasis']
    if _has_structural_heading_role(t, 'peer'):
        signals['structural_word'] = _EVIDENCE_STRONG['structural_word']
    if _is_centered(meta, stats):
        signals['centered'] = _EVIDENCE_MEDIUM['centered']
    if stats is not None and stats.has_extra_gap(meta.get('gap_before') if isinstance(meta, dict) else None):
        signals['spacing'] = _EVIDENCE_MEDIUM['spacing']
    if not _ends_like_sentence(t):
        signals['no_terminal_punct'] = _EVIDENCE_WEAK['no_terminal_punct']
    if stats is not None and stats.is_short(t):
        signals['short_line'] = _EVIDENCE_WEAK['short_line']
    if ctx.get('single_line'):
        signals['single_line'] = _EVIDENCE_WEAK['single_line']
    total = sum(signals.values())
    if not any(k in _EVIDENCE_STRONG for k in signals):
        # Medium and weak signals corroborate a heading but cannot create one: a bold label, a
        # centred cover line or a paragraph preceded by extra space all look like this, so the
        # score is capped below the threshold to keep such lines as body text.
        return min(total, _HEADING_EVIDENCE_MIN - 1.0), signals
    return total, signals


# TOC-entry page-number stripping: trailing page number led by dot leaders or tab/spaces.
# Word auto-TOC right-aligns with tabs (no dot leaders); hand-written TOCs use dot leaders.
_TOC_PAGE_RE = re.compile(r'(?:[.．·…]{2,}|[-_]{2,}|\t|[ 　]{2,})[ 　]*[\d０-９]{1,4}\s*$')


def _strip_toc_page(text: str) -> str:
    """Strip the page-number part of a TOC entry (dot leaders or tab/spaces + trailing page digits)."""
    return _TOC_PAGE_RE.sub('', text).strip()


_CJK_RANGE = '\u3000-\u303F\u4E00-\u9FFF\uFF00-\uFFEF'
_CJK_SPACE_RE = re.compile(rf'(?<=[{_CJK_RANGE}])[ \t\u3000]+(?=[{_CJK_RANGE}])')


_EMPHASIS_OPEN_RE = re.compile(r'^(?:\*{1,3}|_{1,3})')
_EMPHASIS_CLOSE_RE = re.compile(r'(?:\*{1,3}|_{1,3})$')


def _tidy_heading_text(text: str) -> str:
    """Collapse the wide spacing Chinese documents use to centre a short title.

    "第一章　总　则" is padded with wide spaces so the title looks centred; markdown would keep
    those gaps as visible spaces inside the heading. Runs of spaces collapse to one, the space
    between the numbering label and the title is kept ("第一章 总则"), and padding inside the
    title disappears ("第一章　总　则" -> "第一章 总则"). Text without padding is left untouched.
    """
    t = (text or '').strip()
    if not re.search(r'[ \t\u3000]{2,}|\u3000', t):
        return t
    t = re.sub(r'[ \t\u3000]{2,}', ' ', t)
    open_mark = _EMPHASIS_OPEN_RE.match(t)
    head, core = (open_mark.group(0), t[open_mark.end():]) if open_mark else ('', t)
    tail = ''
    close_mark = _EMPHASIS_CLOSE_RE.search(core)
    if close_mark:
        core, tail = core[:close_mark.start()], close_mark.group(0)
    m = (_STRUCT_RE.match(core) or _CN_ANNEX_RE.match(core)
         or _NUM_PREFIX_RE.match(core) or _LETTER_PREFIX_RE.match(core))
    if m:
        label = core[:m.end()].rstrip()
        body = _CJK_SPACE_RE.sub('', core[m.end():].strip())
        core = f"{label} {body}" if body else label
    else:
        core = _CJK_SPACE_RE.sub('', core)
    return head + core + tail


def _norm_heading(text: str) -> str:
    """Normalize a heading: strip the numbering prefix, remove all whitespace, lowercase, for matching TOC against body headings."""
    t = _strip_number_prefix(text)
    return re.sub(r'\s+', '', t).lower()


def _extract_toc_entries(paras):
    """Detect a hand-written TOC from paras (dot-leader + page-number entries) and resolve levels by numbering depth.

    Numbered entries take the level derived from their numbering depth (same signature -> same level,
    so 1./1.1./1.1.1 never jump); only unnumbered entries fall back to the indentation hint.

    Returns [(normalized title, level), ...]; fewer than 3 entries means no TOC, returns [].
    The indentation hint is meta['indent'] (txt=leading whitespace width, pdf=leading x coordinate, docx=left indent);
    distinct indent values are deduplicated, sorted ascending, and mapped to 1-based levels (shallowest=1).
    """
    idxs = [i for i, (text, _sig, _meta) in enumerate(paras) if _TOC_RE.search(text)]
    if len(idxs) < 3:
        return []
    titles = []
    for i in idxs:
        title = _strip_toc_page(paras[i][0])
        if title:
            titles.append((i, title, _numbering_signature(title)))

    sig_level = _infer_heading_levels([(t, s) for _i, t, s in titles if s])

    vals = set()
    for i, _t, _s in titles:
        meta = paras[i][2]
        if isinstance(meta, dict) and meta.get('indent') is not None:
            vals.add(round(meta.get('indent'), 1))
    rank = {v: k + 1 for k, v in enumerate(sorted(vals))}

    entries = []
    for i, title, sig in titles:
        if sig and sig in sig_level:
            level = sig_level[sig]
        else:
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
        sig = paras[i][1]
        # A numeric numbering depth (num:/enum:) is a stronger level signal than the TOC listing
        # and stays authoritative; word-based structure signatures (struct:*) carry no depth, so
        # the TOC entry is the better level source for them.
        if lv is None or (sig and sig.startswith(('num:', 'enum:'))):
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
    _refine_layout(paras, refined)
    _refine_decimal_body(paras, refined)
    _refine_struct_continuation(paras, refined)
    _refine_by_visual(paras, refined)
    _refine_toc(paras, refined)
    _refine_non_body(paras, refined)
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
        seg = paras[start:end]
        # One-character Roman numerals are indistinguishable from letter-section labels ("I." vs
        # "C."), so they are read as letters by default. A region that also uses multi-character
        # Roman numerals ("II.", "III.") is writing Roman outlines, so its single-character labels
        # belong to the same Roman family instead of forming a parallel letter family.
        if any(s in ('enum:roman', 'enum:roman_paren') for _t, s, _m in seg):
            seg = [(t, 'enum:roman' if s == 'enum:letter' else
                    'enum:roman_paren' if s == 'enum:letter_paren' else s, m)
                   for t, s, m in seg]
        refined[start:end] = _refine_region(seg)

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

    # No level skipping: a structural heading sits at most one level below its nearest structural
    # parent (the closest preceding heading with a higher structural rank). An "Article" placed
    # directly under a "Chapter" (no "Section" in between) must not stay one level below the section
    # level. Annex/appendix headings start a new structural scope.
    last_rank_level = {}
    last_rank_pos = {}
    for i in range(n):
        sig = refined[i]
        if levels[i] is None or not sig or not sig.startswith('struct:'):
            continue
        if sig in ('struct:annex', 'struct:appendix'):
            last_rank_level = {}
            last_rank_pos = {}
            continue
        rk = _struct_rank(sig)
        parent_level = None
        parent_pos = -1
        for r2, lv2 in last_rank_level.items():
            if r2 < rk and last_rank_pos[r2] > parent_pos:
                parent_pos = last_rank_pos[r2]
                parent_level = lv2
        cap = parent_level + 1 if parent_level is not None else 1
        if levels[i] > cap:
            levels[i] = cap
        last_rank_level[rk] = levels[i]
        last_rank_pos[rk] = i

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


def _is_roman_heading(text: str, sig) -> bool:
    """Whether an item is an uppercase Roman-numeral section heading ("I. GENERAL REQUIREMENTS").

    Annexes of legal acts divide their content into Roman-numeral parts set in all caps; a
    lowercase Roman item ("i.") is an ordinary list marker and does not take part in levels.
    """
    if sig not in ('enum:roman', 'enum:roman_paren'):
        return False
    rest = _strip_number_prefix(text)
    letters = [ch for ch in rest if ch.isalpha()]
    return bool(letters) and len(rest) <= 80 and all(ch.isupper() for ch in letters)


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
    to the minimum dot count; enumeration numbering (enum:<kind>) is a heading family only
    when it opens the outline, i.e. its first item precedes the first structural/numeric item
    (一、 chapters with 1.1 sections beneath). When it follows structural/numeric numbering
    (第X条 articles with （一） items beneath), those markers are list items, not headings, and
    get no level. A document with no structural/numeric numbering assigns every family by
    first-appearance order.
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
    letter_head_sigs = [s for s in ordered if s == 'enum:letter_head']
    roman_sigs = [sig for text, sig in numbered_items
                  if sig and sig not in letter_head_sigs and _is_roman_heading(text, sig)]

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
            rank_level = {}
            for sig in sorted(other_struct, key=_struct_rank):
                rk = _struct_rank(sig)
                if rk not in rank_level:
                    rank_level[rk] = next_level
                    next_level += 1
                level_map[sig] = rank_level[rk]
        else:
            # Body region: annex/appendix are peers of the top-level numbered chapters (both level 1);
            # keeping them out of the ordering prevents the whole numbered body from shifting down a level.
            annex_sigs = [s for s in struct_sigs if s in ('struct:annex', 'struct:appendix')]
            struct_sigs = sorted(
                [s for s in struct_sigs if s not in ('struct:annex', 'struct:appendix')],
                key=_struct_rank,
            )
            peers = [s for s in struct_sigs
                     if _has_structural_heading_role(s.split(':', 1)[1], "peer")]
            struct_sigs = [s for s in struct_sigs if s not in peers]
            next_level = 1
            rank_level = {}
            for sig in struct_sigs:
                rk = _struct_rank(sig)
                if rk not in rank_level:
                    rank_level[rk] = next_level
                    next_level += 1
                level_map[sig] = rank_level[rk]
            for sig in annex_sigs + peers:
                level_map[sig] = 1
        # Uppercase Roman-numeral parts sit above the Arabic numbering of the same region
        # ("I. GENERAL REQUIREMENTS" then "7. Chemical ..."), so they take the next level and
        # push the Arabic numbering one level down instead of being dropped.
        if roman_sigs:
            for sig in roman_sigs:
                level_map[sig] = next_level
            next_level += 1

        # Enumeration numbering (一、/（一）/1)/a.) is a heading family only when it opens the
        # outline. It used to be dropped whenever structural/numeric numbering existed, which
        # erased a whole heading level and left the sections numbered beneath it as the top
        # level. The markers are also the usual list-item prefix, though, so a family that
        # follows the structural/numeric outline (第X条 articles with （一） items beneath) is
        # list content and must stay without a level.
        enum_sigs = [s for s in ordered
                     if s.startswith('enum:')
                     and s not in letter_head_sigs and s not in letter_num_sigs
                     and s not in roman_sigs]
        enum_first = min((ordered.index(s) for s in enum_sigs), default=None)
        outline_first = min((ordered.index(s) for s in ordered
                             if s.startswith('struct:') or s.startswith('num:')),
                            default=None)
        if enum_first is not None and (outline_first is None or enum_first < outline_first):
            for sig in enum_sigs:
                level_map[sig] = next_level
                next_level += 1

        base = next_level

        # Align numeric numbering to base by the minimum dot count, avoiding overall shift when num:0 is absent (e.g. starting directly from 1.1)
        if num_sigs:
            min_dots = min(int(s.split(':')[1]) for s in num_sigs)
            for sig in num_sigs:
                level_map[sig] = base + (int(sig.split(':')[1]) - min_dots)

        # Letter section headings ("A Additional Details for BERT") hang one level below the
        # annex/appendix heading they belong to (annex top level inside an annex region).
        if letter_head_sigs:
            if is_annex_region:
                anchor_level = base
            else:
                anchor = level_map.get('struct:appendix', level_map.get('struct:annex'))
                anchor_level = anchor + 1 if anchor is not None else base
            for sig in letter_head_sigs:
                level_map[sig] = anchor_level

        # Letter-number numbering (A.1/A.1.1): hangs below the letter section heading when one exists,
        # otherwise below the annex top level (annex region) or the annex/appendix heading (body).
        if letter_num_sigs:
            if letter_head_sigs:
                anchor_level = level_map['enum:letter_head'] + 1
            elif is_annex_region:
                anchor_level = base
            else:
                anchor = level_map.get('struct:appendix', level_map.get('struct:annex'))
                anchor_level = anchor + 1 if anchor is not None else base
            min_dots = min(int(s.split(':')[2]) for s in letter_num_sigs)
            for sig in letter_num_sigs:
                level_map[sig] = anchor_level + (int(sig.split(':')[2]) - min_dots)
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


def _sheet_rows_to_markdown(rows) -> str:
    """Normalize workbook row values and render non-empty rows as a Markdown table."""
    normalized = []
    for row in rows:
        cells = ["" if value is None else str(value) for value in row]
        if any(cell.strip() for cell in cells):
            normalized.append(cells)
    return _table_to_md(normalized)


def _render_heading(text: str, level: int) -> str:
    """Render a body-relative heading level beneath the document's level-1 title."""
    return f"{'#' * (level + 1)} {_tidy_heading_text(text)}"


_LIST_ITEM_RE = re.compile(r'^[ \t]*(?:[-*+]|\d+[.)])[ \t]+')


def _render_content_blocks(blocks) -> str:
    """Render an ordered block stream, keeping opaque content in source order.

    Every block is a block-level element, so it is separated from its neighbour by a blank line:
    a single newline is a soft line break inside one paragraph, which merges two paragraphs into
    one block. An opaque rendered block (a detected table, for example) is a self-contained
    Markdown fragment, so it is fenced by blank lines too. Without that boundary two tables
    stacked page-adjacently merge into one table whose second header row reads as a data row.
    Consecutive list items are the exception: a blank line between them would turn a tight
    Markdown list into a loose one.
    """
    parts = []
    for block in blocks:
        if block.kind == "heading":
            if block.level is not None:
                parts.append((_render_heading(block.text, block.level), False))
        else:
            parts.append((block.markdown, block.kind == "rendered"))

    lines = []
    prev_is_list_item = False
    for text, opaque in parts:
        if opaque:
            text = text.strip("\n")
        if not text.strip():
            continue
        is_list_item = not opaque and _LIST_ITEM_RE.match(text) is not None
        if lines and lines[-1] != "" and not (is_list_item and prev_is_list_item):
            lines.append("")
        lines.extend(text.split("\n"))
        prev_is_list_item = is_list_item
    while lines and lines[-1] == "":
        lines.pop()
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
