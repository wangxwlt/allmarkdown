"""跨格式共享的通用工具：编号签名识别、标题层级推断、Markdown 表格与目录生成。"""

import re

# 中文结构词（第X词）与英文结构词（Part/Chapter/... N），用于识别文字结构编号。
# 注意「部分」须排在「部」之前，避免「第X部分」被短词「部」截断。
_STRUCT_CN_WORDS = "部分|篇|编|卷|集|部|章|节|条|款|项|目|则"
_STRUCT_EN_WORDS = "Part|Chapter|Section|Article|Clause|Item|Subparagraph|Annex|Appendix"

_STRUCT_RE = re.compile(
    r'^(?:第[零一二三四五六七八九十百千\d]+(' + _STRUCT_CN_WORDS + r')|'
    r'(' + _STRUCT_EN_WORDS + r')\s+[A-Z0-9]+)',
    re.IGNORECASE
)

# 严格罗马数字（整串校验），避免 "Mix"/"Civil" 等普通单词被误判为编号
_ROMAN_RE = re.compile(
    r'M{0,4}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})',
    re.IGNORECASE
)

# 常见日期格式（点号/斜杠/连字符分隔，含 4 位年份），避免被识别为编号标题。
# 兼容欧洲「日在前」（4.5.2016 / 25/8/1984）与「年在前」（2024.1.1）两种顺序；
# 末段或首段须为 4 位年份，避免误伤 1.2.3 / 1.2.11 等真实小数编号（宁错勿漏）。
_DATE_RE = re.compile(
    r'^(?:'
    r'[\d０-９]{1,2}[．.·/／\-][\d０-９]{1,2}[．.·/／\-][\d０-９]{4}'
    r'|'
    r'[\d０-９]{4}[．.·/／\-][\d０-９]{1,2}[．.·/／\-][\d０-９]{1,2}'
    r')$'
)


def _dot_kind(ch: str) -> str:
    """小数编号分隔符的严格格式：半角点/全角点/中点。

    单条识别时三者都被识别为「点号」，但全局比对标题层时严格区分。
    """
    if ch == '．':
        return 'dotf'
    if ch == '·':
        return 'dotm'
    return 'dot'


def _numbering_signature(text: str):
    """Return a numbering signature describing the pattern, NOT a hardcoded level.

    Signatures:
      struct:<word>          -- 文字结构编号（第X章/第X条/Article N 等），<word> 为实际结构词
      num:<dots>:<sep>       -- 数字编号，<dots> 为点数，<sep> 严格区分分隔符：
                                dot(半角点)/dotf(全角点)/dotm(中点)/dun(顿号)/space(空格)
      enum:<kind>            -- 列举编号（（一）/一、/（1）/1）/a./I.），<kind> 见实现
    Returns None if no numbering pattern recognized.
    """
    # 日期整串（如 4.5.2016 / 25/8/1984 / 2024.1.1）直接返回 None，不参与编号识别
    if _DATE_RE.fullmatch(text.strip()):
        return None

    m = _STRUCT_RE.match(text)
    if m:
        word = m.group(1) or m.group(2)
        if word.isascii():
            word = word.lower()
        return f'struct:{word}'

    # 字母/罗马数字编号（a./A./(a)/a)/I./II. 等），须带括号或分隔符，避免误判普通单词
    m = re.match(r'^([（(]?)([A-Za-z]+)([）)]?)([．.、])?\s*', text)
    if m:
        ob, tok, cb, dl = m.groups()
        if ob or cb or dl:
            has_paren = bool(ob and cb) or bool(cb)
            if _ROMAN_RE.fullmatch(tok):
                return 'enum:roman_paren' if has_paren else 'enum:roman'
            if len(tok) == 1:
                return 'enum:letter_paren' if has_paren else 'enum:letter'

    # 阿拉伯/中文数字编号（兼容全角数字、全角/半角/中点分隔、仅右括号）
    m = re.match(
        r'^([（(]?)([\d０-９]+(?:[．.·][\d０-９]+)*|[一二三四五六七八九十]+)([）)]?)([、．.])?\s*',
        text
    )
    if m:
        ob = m.group(1)
        num = m.group(2)
        cb = m.group(3)
        dl = m.group(4)
        has_paren = bool(ob and cb) or bool(cb)

        if re.fullmatch(r'[一二三四五六七八九十]+', num):
            if has_paren or dl:
                return 'enum:cjk_paren' if has_paren else 'enum:cjk'
            return None  # 无括号中文数字须跟顿号/点号，否则视为断行开头，不是编号

        # 小数编号：按实际出现的中点/全角点/半角点计数，严格区分格式
        dotchar = next((c for c in '．.·' if c in num), None)
        if dotchar is not None:
            return f'num:{num.count(dotchar)}:{_dot_kind(dotchar)}'

        if has_paren:
            return 'enum:arab_paren'

        if dl:
            # 顿号与点号分开：顿号可能是列表项，需结合上下文进一步判断
            if dl == '、':
                return 'num:0:dun'
            return 'num:0:dotf' if dl == '．' else 'num:0:dot'

        # 无括号无分隔符：数字后直接跟空格/文本（如「0 核心结论」「1 产品描述」）。
        # 宁错勿漏：后续文本只要不是量词/日期续写，就识别为编号。
        rest = text[m.end():].strip()
        if _looks_like_heading_after_number(rest):
            return 'num:0:space'
        return None

    return None


_QUANTIFIER_CHARS = "年月日时分秒号页人次个只件家名位所种起度点"


def _looks_like_heading_after_number(rest: str) -> bool:
    """「数字+空格」后的文本是否像标题：非空且不以量词/日期续写字开头。

    用于排除「2024 年」「3 个方面」这类正文断行，避免把数字本身当标题编号。
    """
    if not rest:
        return False
    if rest[0] in _QUANTIFIER_CHARS:
        return False
    return True


def _refine_sig(sig, text, prev_sig, next_sig, next_text):
    """结合上下文微调签名，区分「标题」与「列表正文」。

    - 顿号编号（1、）是中文里最歧义的形式：连续顿号多为列表，
      孤立顿号（前后均非顿号项）更可能是标题；
    - 其余签名保持原样（点号/空格/结构编号默认视为标题，宁错勿漏）。
    返回 None 表示不视为标题。
    """
    if sig is None or not sig.endswith(':dun'):
        return sig
    # 编号连续性信号：前向或后向仍是顿号项 → 视为列表项，不参与标题层级
    if (prev_sig is not None and prev_sig.endswith(':dun')) or \
       (next_sig is not None and next_sig.endswith(':dun')):
        return None
    return sig


_SENT_END_CHARS = "。！？!?.；;:："


def _is_sentence_form(text: str) -> bool:
    """文本是否呈句子形态：以中英文句末标点（。！？!?.；;:：）结尾。

    用于最深层小数编号的降级判断：连续多个以句末标点结尾的同父级项，
    更可能是列表正文而非标题。
    """
    return bool(text) and text.rstrip()[-1] in _SENT_END_CHARS


_DECIMAL_PREFIX_RE = re.compile(r'^([\d０-９]+(?:[．.·][\d０-９]+)+)')


def _decimal_prefix(text: str):
    """返回文本开头的完整小数编号（如 3.3.1），非小数编号返回 None。"""
    m = _DECIMAL_PREFIX_RE.match(text)
    return m.group(1) if m else None


def _decimal_parent(prefix: str) -> str:
    """小数编号的父级前缀（去掉最后一段），如 3.3.1 -> 3.3。"""
    m = re.match(r'^(.*)[．.·][\d０-９]+$', prefix)
    return m.group(1) if m else prefix


def _nearest_struct_parent(paras, i) -> str:
    """单级编号（num:0:dot）的父级：向上最近的结构标题文本，无则返回空串。

    单级编号没有小数层级可推断父级，须以上方最近的结构标题（如 Article 1）
    作为分组依据，避免不同结构标题下各自从 1 开始编号的单级项被混成同父级，
    导致「连续同父级」判定跨结构串组。
    """
    for j in range(i - 1, -1, -1):
        sig = paras[j][1]
        if sig and sig.startswith('struct:'):
            return paras[j][0]
    return ''


def _refine_decimal_body(paras, refined):
    """数字编号的句子形态降级（宁错勿漏）。

    - 空格编号（num:0:space，如「0 核心结论」）：单条句子形态即降级为正文。
      真正的「数字+空格」标题是短语、不以句末标点结尾；以句末标点结尾的
      多为引用/日期/条款续文，不可能是标题；
    - 单级编号（1.，无点）与小数编号（1.1/1.1.1，带点）：连续 ≥2 个同父级
      句子形态项降级为正文。小数编号按严格格式（dot/dotf/dotm）分组，全文存在
      该格式更深层 → 整层为标题，仅最深层才参与句子形态降级（保证全文格式一致：
      如 3.3 无子级，但 4.1.1 存在时 3.3 仍判为标题）；单级编号不属于小数层级，
      独立降级，不受全文更深层小数编号影响（否则像 EU_MDD 正文里的 1./2. 条款
      会因附件存在 1.1.1 而被误判为标题）。
    """
    n = len(paras)
    # 空格编号：单条句子形态即降级（「数字+空格」的引用/日期续文是孤立的，无同级可连）
    for i, (text, _) in enumerate(paras):
        if refined[i] == 'num:0:space' and _is_sentence_form(text):
            refined[i] = None

    max_dots = {}
    for _, sig in paras:
        if not sig or not sig.startswith('num:'):
            continue
        parts = sig.split(':')
        if len(parts) == 3 and parts[2] in ('dot', 'dotf', 'dotm'):
            max_dots[parts[2]] = max(max_dots.get(parts[2], 0), int(parts[1]))

    # 预计算每条最深小数项：格式、父级前缀（仅最深层的条目参与降级判定）
    kind = [None] * n
    parent = [None] * n
    for i, (text, sig) in enumerate(paras):
        r = refined[i]
        if not r or not r.startswith('num:'):
            continue
        parts = r.split(':')
        if len(parts) != 3 or parts[2] not in ('dot', 'dotf', 'dotm'):
            continue
        dots = int(parts[1])
        if dots == 0:
            # 单级编号（1.）无小数层级，独立按句子形态降级，不受全文更深层小数编号影响
            kind[i] = parts[2]
            parent[i] = _nearest_struct_parent(paras, i)
        else:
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
    return refined


def _build_heading_levels(paras):
    """对段首行列表统一做「上下文微调 + 层级推断」，返回逐条 level。

    paras: list of (text, sig)，按文档顺序，text 为清理后文本，sig 为签名（可为 None）。
    返回 list，与 paras 对齐：level 为 1-based 标题层级，None 表示非标题。
    """
    n = len(paras)
    refined = []
    for i, (text, sig) in enumerate(paras):
        prev_sig = paras[i - 1][1] if i > 0 else None
        next_sig = paras[i + 1][1] if i + 1 < n else None
        next_text = paras[i + 1][0] if i + 1 < n else ''
        refined.append(_refine_sig(sig, text, prev_sig, next_sig, next_text))

    refined = _refine_decimal_body(paras, refined)

    sig_to_level = _infer_heading_levels([
        (paras[i][0], refined[i]) for i in range(n) if refined[i]
    ])

    levels = []
    for i in range(n):
        r = refined[i]
        levels.append(sig_to_level.get(r) if r else None)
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
    """结构词的语义层级键：中文按 篇>章>节>条>款 排序，英文按 part>chapter>section>article。"""
    word = sig.split(':', 1)[1]
    if word in _STRUCT_CN_RANK:
        return (0, _STRUCT_CN_RANK[word])
    if word in _STRUCT_EN_RANK:
        return (1, _STRUCT_EN_RANK[word])
    return (2, 0)


def _infer_heading_levels(numbered_items):
    """Infer heading levels from document context.

    numbered_items: list of (text, sig) in document order（仅含判定为标题的条目）。
    Returns dict sig -> level (1-based)。

    文字结构编号（struct:<词>）按语义层级排序后压缩定级（章>节>条，不按首次出现顺序）；
    数字编号（num:<点数>:<sep>）按「起始偏移 + 点数」定级；
    列举编号（enum:<kind>）在存在结构/数字编号时降级为正文，
    无结构/数字编号时才按首次出现顺序兜底推断层级。
    """
    seen = set()
    ordered = []
    for _, sig in numbered_items:
        if sig and sig not in seen:
            ordered.append(sig)
            seen.add(sig)

    struct_sigs = [s for s in ordered if s.startswith('struct:')]
    num_sigs = [s for s in ordered if s.startswith('num:')]

    level_map = {}

    if struct_sigs or num_sigs:
        # struct 词按语义层级排序，避免「条先于节出现」导致层级倒置
        struct_sigs = sorted(struct_sigs, key=_struct_rank)
        next_level = 1
        for sig in struct_sigs:
            level_map[sig] = next_level
            next_level += 1
        base = next_level
        for sig in num_sigs:
            dots = int(sig.split(':')[1])
            level_map[sig] = base + dots
        # 有结构/数字编号时，列举编号（enum:*）不参与标题层级
    else:
        next_level = 1
        for sig in ordered:
            level_map[sig] = next_level
            next_level += 1

    return level_map


def _table_to_md(rows) -> str:
    if not rows:
        return ""
    lines = []
    for i, row in enumerate(rows):
        cells = [c.replace("|", "\\|").replace("\n", "<br>").strip() for c in row]
        lines.append("| " + " | ".join(cells) + " |")
        if i == 0:
            lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
    return "\n".join(lines)


def _anchor_slug(text: str) -> str:
    """按 GitHub 规则生成标题锚点：转小写、删除标点（保留中文字符）、空格转连字符。"""
    text = text.strip().lower()
    text = re.sub(r'[^\w\s-]', '', text)
    text = re.sub(r'\s+', '-', text)
    text = re.sub(r'-+', '-', text)
    return text.strip('-')


def _build_toc(md_text: str) -> str:
    """从 md 提取各级标题，生成带 GitHub 锚点的目录，插入文件标题之后、正文之前。

    跳过第一行文件标题，收集其后所有 H1~H6 标题；同名标题锚点依次加 -1/-2 去重。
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