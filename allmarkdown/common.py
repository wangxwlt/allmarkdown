"""跨格式共享的通用工具：编号签名识别、标题层级推断、Markdown 表格与目录生成。"""

import re
import string
from collections import Counter

# 中文结构词（第X词）与英文结构词（Part/Chapter/... N），用于识别文字结构编号。
# 注意「部分」须排在「部」之前，避免「第X部分」被短词「部」截断。
_STRUCT_CN_WORDS = "部分|篇|编|卷|集|部|章|节|条|款|项|目|则"
_STRUCT_EN_WORDS = "Part|Chapter|Section|Article|Clause|Item|Subparagraph|Annex|Appendix"

_STRUCT_RE = re.compile(
    r'^(?:第[零一二三四五六七八九十百千\d]+(' + _STRUCT_CN_WORDS + r')|'
    r'(' + _STRUCT_EN_WORDS + r')\s+[A-Z0-9]+\b)',
    re.IGNORECASE
)

# 中文附录/附件编号（附录A/附录一/附件1/附件 A/附件 一 等），映射到 struct:annex 层级。
# 中文「附录/附件」不是「第X附录」结构，无法复用 _STRUCT_RE，须单独识别。
_CN_ANNEX_RE = re.compile(r'^(附录|附件)\s*([A-Za-z0-9０-９]+|[一二三四五六七八九十]+)')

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

# 编号前缀通用正则：阿拉伯/中文数字编号 与 字母/罗马数字编号。
# _numbering_signature（识别签名）与 _strip_number_prefix（剥离前缀）共用，
# 避免同一匹配规则在两处重复定义、随改漂移不一致。
_NUM_PREFIX_RE = re.compile(
    r'^([（(]?)([\d０-９]+(?:[．.·][\d０-９]+)*|[一二三四五六七八九十]+)([）)]?)([、．.])?\s*'
)
_LETTER_PREFIX_RE = re.compile(
    r'^([（(]?)([A-Za-z]+)([）)]?)([．.、])?\s*'
)
# 字母+数字附录编号（A.1/A.1.1/B.2）：区别于纯字母列表项（A.），仅附录分区参与标题层级
_LETTER_NUM_RE = re.compile(r'^([A-Za-z])[．.·]([\d０-９]+(?:[．.·][\d０-９]+)*)')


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

    # 中文附录/附件编号，与英文 Annex/Appendix 同层级
    if _CN_ANNEX_RE.match(text):
        return 'struct:annex'

    # 字母+数字附录编号（A.1/A.1.1/B.2）：先于纯字母列表项判断，避免被 enum:letter 吞掉
    m = _LETTER_NUM_RE.match(text)
    if m:
        seg = m.group(2)
        dots = 1 + seg.count('.') + seg.count('．') + seg.count('·')
        return f'enum:letter_num:{dots}'

    # 字母/罗马数字编号（a./A./(a)/a)/I./II. 等），须带括号或分隔符，避免误判普通单词
    m = _LETTER_PREFIX_RE.match(text)
    if m:
        ob, tok, cb, dl = m.groups()
        if ob or cb or dl:
            has_paren = bool(ob and cb) or bool(cb)
            if _ROMAN_RE.fullmatch(tok):
                return 'enum:roman_paren' if has_paren else 'enum:roman'
            if len(tok) == 1:
                return 'enum:letter_paren' if has_paren else 'enum:letter'

    # 阿拉伯/中文数字编号（兼容全角数字、全角/半角/中点分隔、仅右括号）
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


def _refine_sig(sig, prev_sig, next_sig):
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


def _normalize_font(font) -> str:
    """归一化字体名：去空白、转小写、去 _GB2312 等编码后缀，便于跨来源比较。"""
    if not font:
        return ''
    f = font.strip().lower()
    f = re.sub(r'[_\-](gb2312|gbk|gb|big5)$', '', f)
    return f


def _strip_number_prefix(text: str) -> str:
    """去掉文本开头的编号词（结构词/数字/字母编号），返回剩余正文。

    仅用于判断编号后是否有实质内容；匹配范围与 _numbering_signature 保持一致。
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
    """编号后内容是否更像正文（条段/完整句子）而非标题短语。"""
    rest = _strip_number_prefix(text)
    if not rest:
        return False  # 编号单独成行，正文在下一段
    return _is_sentence_form(rest) or len(rest) >= 20


# struct 编号（Article/Section 等）后剩余文本若以这些标点开头，说明该行是
# 正文句子被换行拆到段首（如「Article 42;」「Article 51; and」），非标题。
_SENT_PUNCT_START = set(string.punctuation + '。，；：！？、…—·「」『』（）《》〈〉【】')

# 编号后以这些连词/关系词开头，同样是句子续行（如「Article 9 or whether...」）。
_SENT_CONJUNCTIONS = {
    'or', 'and', 'but', 'nor', 'for', 'so', 'yet',
    'which', 'where', 'that', 'whether', 'unless', 'who', 'whom', 'whose',
    'when', 'while', 'because', 'since', 'though', 'although', 'whereas',
    'however', 'therefore', 'thus', 'hence', 'whereby', 'wherein', 'if',
}


def _is_sentence_continuation(text: str, sig) -> bool:
    """struct 编号后跟标点或连词 → 判定为正文句子续行，而非标题。

    用通用标点/连词集合判定，不针对具体 case：编号后的剩余文本以任意标点或
    连词开头，即说明该「编号」实为句子内被换行拆出的前缀。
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
    """struct 编号后跟标点/连词（句子续写）→ 降级为正文。"""
    for i, (text, sig, _meta) in enumerate(paras):
        if refined[i] and _is_sentence_continuation(text, refined[i]):
            refined[i] = None


_DECIMAL_PREFIX_RE = re.compile(r'^([\d０-９]+(?:[．.·][\d０-９]+)+)')


def _decimal_prefix(text: str):
    """返回文本开头的完整小数编号（如 3.3.1），非小数编号返回 None。"""
    m = _DECIMAL_PREFIX_RE.match(text)
    return m.group(1) if m else None


def _decimal_parent(prefix: str) -> str:
    """小数编号的父级前缀（去掉最后一段），如 3.3.1 -> 3.3。"""
    m = re.match(r'^(.*)[．.·][\d０-９]+$', prefix)
    return m.group(1) if m else prefix


def _refine_decimal_body(paras, refined):
    """数字编号的句子形态降级（宁错勿漏）。

    - 空格编号（num:0:space，如「0 核心结论」）：单条句子形态即降级为正文。
      真正的「数字+空格」标题是短语、不以句末标点结尾；以句末标点结尾的
      多为引用/日期/条款续文，不可能是标题；
    - 小数编号（1.1/1.1.1，带点）：连续 ≥2 个同父级句子形态项降级为正文。
      小数编号按严格格式（dot/dotf/dotm）分组，分区内存在该格式更深层 →
      整层为标题，仅最深层才参与句子形态降级（保证分区内格式一致：如 3.3 无
      子级，但 4.1.1 存在时 3.3 仍判为标题）。单级编号（1.，无点）无小数层级，
      不参与本降级，由分区内视觉/上下文统一判定。
    """
    n = len(paras)
    # 空格编号：单条句子形态即降级（「数字+空格」的引用/日期续文是孤立的，无同级可连）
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

    # 预计算每条最深小数项：格式、父级前缀（仅最深层的条目参与降级判定）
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
    """统计正文基准字体/字号：取全文出现频率最高的 (字体, 字号)。

    正文段落（尤其是带编号的条款）数量通常远多于标题，故众数即正文字体；
    标题与正文字体不同或加粗，则会被判为「强调」而保留。
    无任何字体/字号信息时返回 (None, None)。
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
    """该段是否被视觉强调（标题样式/加粗/斜体/异于正文的字体或字号）。

    返回 True（强调→标题）、False（视觉像正文）、None（无视觉信息，未知）。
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
    # 非加粗/斜体时，字号方向决定是否强调：
    # 字号小于正文 → 脚注/表格/参考文献小字，不算强调；
    # 字号异常大于正文（>1.5 倍）→ 水印/元信息大字，不算强调。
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
    """视觉 + 内容双信号 AND 降级。

    仅当「视觉像正文（非强调）且内容像正文（条段/完整句子）」时，才把编号签名
    降级为正文。二者缺一不可：

    - 视觉信号缺失（无正文基准或该条无元数据）→ 保守保留，避免误伤；
    - 视觉被强调（标题样式/加粗/斜体/异于正文的字体字号）→ 真标题，保留；
    - 视觉像正文但内容短（短语式标题，如「第一章　总则」）→ 保留。

    这一层专门兜住 struct:*（第X章/第X条/Article）等无条件识别为标题的编号，
    纠正「正文字体、独立成段的条款」被误判为标题的问题。
    """
    body_font, body_size = _body_baseline(paras)
    if body_font is None and body_size is None:
        return
    for i, (text, _sig, meta) in enumerate(paras):
        if not refined[i]:
            continue
        if _is_emphasized(meta, body_font, body_size) is not False:
            continue  # 视觉强调或无信息 → 保留
        if _content_looks_like_body(text):
            refined[i] = None


_TOC_RE = re.compile(r'(?:[.．·…]{2,}|[-_]{2,}|\t|[ 　]{2,})[ 　]*[\d０-９]{1,4}\s*$')


def _is_annex_boundary(text, sig) -> bool:
    """是否附录顶层边界：struct:annex/appendix 且编号后无实质内容（纯编号行）。

    正文里对附录的「提及」（如 "Annex III coupled with:"）编号后仍有内容，
    不是分区边界；纯编号行（"ANNEX I"/"附录A"/"附件1"）才是附录起始。
    """
    if sig not in ('struct:annex', 'struct:appendix'):
        return False
    return _strip_number_prefix(text) == ''


def _refine_toc(paras, refined):
    """过滤目录条目：标题文本 + 连续点线 + 结尾页码数字。

    目录页里的「标题 .... 页码」只是正文标题的重复列举，正文中另有真正的
    标题行，此处去掉目录列举，避免目录被计入标题统计。
    """
    for i, (text, _sig, _meta) in enumerate(paras):
        if refined[i] and _TOC_RE.search(text):
            refined[i] = None


# 目录条目页码剥离：点线或 tab/空格 引导的末尾页码。
# Word 自动目录用 tab 右对齐（无点线），手写目录用点线。
_TOC_PAGE_RE = re.compile(r'(?:[.．·…]{2,}|[-_]{2,}|\t|[ 　]{2,})[ 　]*[\d０-９]{1,4}\s*$')


def _strip_toc_page(text: str) -> str:
    """去掉目录条目的页码部分（点线或 tab/空格 + 末尾页码数字）。"""
    return _TOC_PAGE_RE.sub('', text).strip()


def _norm_heading(text: str) -> str:
    """标题归一化：去编号前缀、去所有空白、转小写，用于目录与正文标题匹配。"""
    t = _strip_number_prefix(text)
    return re.sub(r'\s+', '', t).lower()


def _extract_toc_entries(paras):
    """从 paras 识别手写目录（点线+页码条目），按缩进解析层级。

    返回 [(归一化标题, level), ...]；目录条目少于 3 条视为无目录，返回 []。
    缩进线索取 meta['indent']（txt=行首空白宽度，pdf=行首 x 坐标，docx=左缩进），
    不同缩进值去重升序后映射为 1-based 层级（最浅=1）。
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
    """正文标题匹配目录条目：相等 → 前缀 → 包含（按严格到宽松依次尝试）。"""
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
    """目录为准校正：正文标题命中目录条目则用目录层级覆盖，未命中保留原层级。"""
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
    """在一个分区（正文或某个附录）内独立执行完整 refine 链，返回逐条签名。

    分区边界（附录顶层纯编号行）已在 _build_heading_levels 提前切分，故此处各步骤
    （上下文微调/小数降级/句子续行/视觉降级/目录过滤）只在分区内部生效，
    正文与附录的编号层级、正文字体基线互不干扰。各步骤原地修改 refined。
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
    """对段首行列表统一做「分区 + 上下文微调 + 层级推断」，返回逐条 level。

    paras: list of (text, sig, meta)，按文档顺序，text 为清理后文本，sig 为签名
    （可为 None），meta 为视觉元数据（dict，可为 None）。meta 无信息时回退纯文本逻辑。
    返回 list，与 paras 对齐：level 为 1-based 标题层级，None 表示非标题。

    先按附录顶层边界切分，每个分区（正文/各附录）独立执行完整 refine 链与
    层级推断，使正文单级编号不受附录小数编号影响，各分区正文字体基线互不干扰，
    附录顶层标题与正文顶层标题同级（都从 level 1 起）。

    文档自带目录时，以目录条目为标题分级事实：toc_entries 为外部已解析的
    目录条目（如 docx 自动目录域），paras 内的手写目录由 _extract_toc_entries
    自动识别；最终用目录层级校正正文标题（命中覆盖、未命中保留）。
    """
    n = len(paras)
    boundaries = [i for i, (text, sig, _meta) in enumerate(paras)
                  if _is_annex_boundary(text, sig)]
    starts = [0] + boundaries
    refined = [None] * n
    for a, start in enumerate(starts):
        end = boundaries[a] if a < len(boundaries) else n
        refined[start:end] = _refine_region(paras[start:end])

    # 每个分区（正文/各附录）独立推断层级，附录顶层标题与正文顶层标题同级
    levels = [None] * n
    for a, start in enumerate(starts):
        end = boundaries[a] if a < len(boundaries) else n
        sig_to_level = _infer_heading_levels([
            (paras[i][0], refined[i]) for i in range(start, end) if refined[i]
        ], is_annex_region=(a > 0))
        for i in range(start, end):
            r = refined[i]
            levels[i] = sig_to_level.get(r) if r else None

    # 目录为准：合并手写目录与外部目录条目（docx 自动目录域），校正正文标题层级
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
    """结构词的语义层级键：中文按 篇>章>节>条>款 排序，英文按 part>chapter>section>article。"""
    word = sig.split(':', 1)[1]
    if word in _STRUCT_CN_RANK:
        return (0, _STRUCT_CN_RANK[word])
    if word in _STRUCT_EN_RANK:
        return (1, _STRUCT_EN_RANK[word])
    return (2, 0)


def _infer_heading_levels(numbered_items, is_annex_region=False):
    """Infer heading levels from document context.

    numbered_items: list of (text, sig) in document order（仅含判定为标题的条目）。
    is_annex_region: 是否附录分区（分区已按 annex 顶层边界切分）。仅附录分区内
        annex/appendix 才视为顶层（level 1），并放行字母数字编号（A.1/A.1.1）。
    Returns dict sig -> level (1-based)。

    文字结构编号（struct:<词>）按语义层级排序后压缩定级（章>节>条，不按首次出现顺序）；
    数字编号（num:<点数>:<sep>）按「起始偏移 + 点数」定级，以最小点数对齐起始偏移；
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
    letter_num_sigs = [s for s in ordered if s.startswith('enum:letter_num')]

    level_map = {}

    if struct_sigs or num_sigs:
        if is_annex_region:
            # 附录分区：annex/appendix 是顶层，优先占 level 1，其余结构词从其下排序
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
            # 正文分区：struct 词按语义层级排序，避免「条先于节出现」导致层级倒置
            struct_sigs = sorted(struct_sigs, key=_struct_rank)
            next_level = 1
            for sig in struct_sigs:
                level_map[sig] = next_level
                next_level += 1
        base = next_level

        # 数字编号以最小点数对齐 base，避免缺 num:0（如直接从 1.1 起步）时整体错位
        if num_sigs:
            min_dots = min(int(s.split(':')[1]) for s in num_sigs)
            for sig in num_sigs:
                level_map[sig] = base + (int(sig.split(':')[1]) - min_dots)

        # 附录分区放行字母数字编号（A.1/A.1.1），正文列表项（enum:*）仍降级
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
    """统一主标题逻辑：有文档内主标题就用它，否则回退文件名。

    candidate: 各格式自行检测到的候选主标题文本（无则传 None）。
    file_path: 源文件路径，文件名作为回退主标题。
    """
    title = (candidate or "").strip()
    return f"# {title}" if title else f"# {file_path.stem}"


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