"""Unit tests for common.py pure functions (numbering, heading levels, TOC, titles)."""

from allmarkdown.common import (
    _anchor_slug,
    _apply_toc_levels,
    _body_baseline,
    _build_doc_title,
    _build_toc,
    _content_looks_like_body,
    _decimal_parent,
    _decimal_prefix,
    _dot_kind,
    _extract_toc_entries,
    _infer_heading_levels,
    _HEADING_EVIDENCE_MIN,
    _heading_evidence,
    _is_annex_boundary,
    _DocStats,
    _is_emphasized,
    _is_sentence_continuation,
    _is_sentence_form,
    _looks_like_heading_after_number,
    _match_toc_level,
    _norm_heading,
    _normalize_font,
    _numbering_signature,
    _refine_by_visual,
    _refine_decimal_body,
    _refine_region,
    _refine_sig,
    _refine_struct_continuation,
    _refine_toc,
    _strip_number_prefix,
    _strip_toc_page,
    _struct_rank,
)


def test_dot_kind():
    assert _dot_kind("．") == "dotf"
    assert _dot_kind("·") == "dotm"
    assert _dot_kind(".") == "dot"
    assert _dot_kind("x") == "dot"


def test_numbering_signature_more():
    assert _numbering_signature("第一部分 概述") == "struct:部分"
    assert _numbering_signature("第一篇 概述") == "struct:篇"
    assert _numbering_signature("附录A") == "struct:annex"
    assert _numbering_signature("附件1") == "struct:annex"
    assert _numbering_signature("A.1 概述") == "enum:letter_num:1"
    assert _numbering_signature("A.1.1 细节") == "enum:letter_num:2"
    assert _numbering_signature("a. 概述") == "enum:letter"
    assert _numbering_signature("(a) 概述") == "enum:letter_paren"
    # One-character Roman numerals are indistinguishable from letter labels, so they read as letters
    # and a region that also uses multi-character Roman numerals folds them back into the Roman family.
    assert _numbering_signature("I. 概述") == "enum:letter"
    assert _numbering_signature("(I) 概述") == "enum:letter_paren"
    assert _numbering_signature("II. 概述") == "enum:roman"
    assert _numbering_signature("(III) 概述") == "enum:roman_paren"
    assert _numbering_signature("（一）背景") == "enum:cjk_paren"
    assert _numbering_signature("1. 概述") == "num:0:dot"
    assert _numbering_signature("1．概述") == "num:0:dotf"
    assert _numbering_signature("1·1 概述") == "num:1:dotm"
    assert _numbering_signature("0 核心结论") == "num:0:space"


def test_looks_like_heading_after_number():
    assert _looks_like_heading_after_number("核心结论") is True
    assert _looks_like_heading_after_number("年") is False
    assert _looks_like_heading_after_number("") is False


def test_refine_sig():
    assert _refine_sig(None, None, None) is None
    assert _refine_sig("num:0:dun", None, None) == "num:0:dun"
    assert _refine_sig("num:0:dun", "num:0:dun", None) is None
    assert _refine_sig("num:0:dun", None, "num:0:dun") is None
    assert _refine_sig("struct:章", None, None) == "struct:章"


def test_is_sentence_form():
    assert _is_sentence_form("这是一句话。") is True
    assert _is_sentence_form("标题") is False
    assert _is_sentence_form("") is False


def test_normalize_font():
    assert _normalize_font("  SimSun_GB2312 ") == "simsun"
    assert _normalize_font("Arial") == "arial"
    assert _normalize_font(None) == ""
    assert _normalize_font("") == ""


def test_strip_number_prefix():
    assert _strip_number_prefix("第一章 总则") == "总则"
    assert _strip_number_prefix("附录A 说明") == "说明"
    assert _strip_number_prefix("1.1 概述") == "概述"
    assert _strip_number_prefix("a. 概述") == "概述"
    assert _strip_number_prefix("普通文本") == "普通文本"


def test_content_looks_like_body():
    assert _content_looks_like_body("第一章 这是一个完整的句子。") is True
    assert _content_looks_like_body("第一章 标题") is False
    assert _content_looks_like_body("第一章 这是一个超过二十个字符的非常长的正文内容描述") is False
    assert _content_looks_like_body("第一章 这是一个测试超长标题是否会被误判为正文的边界情况内容文本我们需要确保超过五十个字符之后才触发兜底逻辑而不是二十个字符") is True


def test_is_sentence_continuation():
    assert _is_sentence_continuation("Article 42;", "struct:article") is True
    assert _is_sentence_continuation("Article 9 or whether", "struct:article") is True
    assert _is_sentence_continuation("第一条 目的", "struct:条") is False
    assert _is_sentence_continuation("第一条 目的", None) is False
    assert _is_sentence_continuation("第一条 目的", "num:0:space") is False


def test_refine_struct_continuation():
    paras = [("Article 42;", "struct:article", None),
             ("第一条 目的", "struct:条", None)]
    refined = ["struct:article", "struct:条"]
    _refine_struct_continuation(paras, refined)
    assert refined[0] is None
    assert refined[1] == "struct:条"


def test_decimal_prefix_and_parent():
    assert _decimal_prefix("3.3.1 内容") == "3.3.1"
    assert _decimal_prefix("3 内容") is None
    assert _decimal_parent("3.3.1") == "3.3"
    assert _decimal_parent("3.3") == "3"
    assert _decimal_parent("3") == "3"


def test_refine_decimal_body_space():
    paras = [("0 这是一个完整的句子。", "num:0:space", None),
             ("1.1 概述", "num:1:dot", None)]
    refined = ["num:0:space", "num:1:dot"]
    _refine_decimal_body(paras, refined)
    assert refined[0] is None
    assert refined[1] == "num:1:dot"


def test_refine_decimal_body_decimal():
    paras = [("1.1 这是一个完整的句子。", "num:1:dot", None),
             ("1.2 这是另一个完整的句子。", "num:1:dot", None)]
    refined = ["num:1:dot", "num:1:dot"]
    _refine_decimal_body(paras, refined)
    assert refined == [None, None]


def test_body_baseline():
    paras = [("文本1", "struct:章", {"font": "SimSun", "size": 12}),
             ("文本2", "struct:条", {"font": "SimSun", "size": 12}),
             ("文本3", "struct:条", {"font": "SimSun_GB2312", "size": 14})]
    body_font, body_size = _body_baseline(paras)
    assert body_font == "simsun"
    assert body_size == 12


def test_is_emphasized():
    body_font, body_size = "simsun", 12
    assert _is_emphasized({"style": "Heading 1"}, body_font, body_size) is True
    assert _is_emphasized({"bold": True}, body_font, body_size) is True
    assert _is_emphasized({"italic": True}, body_font, body_size) is True
    assert _is_emphasized({"size": 10}, body_font, body_size) is False
    # Text far larger than the body is no longer demoted by size alone: a cover/watermark banner
    # is excluded by region, not by a ratio, and the largest size in a paper is its own title.
    assert _is_emphasized({"size": 20}, body_font, body_size) is True
    assert _is_emphasized({"font": "Arial"}, body_font, body_size) is True
    assert _is_emphasized({"size": 14}, body_font, body_size) is True
    assert _is_emphasized(None, body_font, body_size) is None
    assert _is_emphasized({}, body_font, body_size) is None


def test_size_rank_clusters():
    """Font sizes are ranked by cluster, not by ratio: a document set in one size has no size evidence."""
    uniform = _DocStats.from_paras([("x" * 40, None, {"size": 10.0})] * 10)
    assert uniform.is_larger(10.0) is False
    assert uniform.is_smaller(10.0) is False

    ranked = _DocStats.from_paras(
        [("x" * 40, None, {"size": 10.0})] * 30
        + [("x" * 40, None, {"size": 14.0})] * 3
        + [("x" * 40, None, {"size": 8.0})] * 3)
    assert ranked.is_larger(14.0) is True
    assert ranked.is_smaller(8.0) is True
    assert ranked.is_larger(10.0) is False

    # A size no text uses is ranked against the clusters, not treated as unknown.
    assert ranked.size_rank(13.0) == 2

    # A stray size within one typographic step of its neighbour is folded into it: 9.8 is a
    # rounding artefact of the 10pt text, not a rank of its own.
    stray = _DocStats.from_paras([("x" * 40, None, {"size": 10.0})] * 50 + [("x", None, {"size": 9.8})])
    assert stray.is_smaller(9.8) is False

    # A rare size set clearly apart is a rank of its own however little text carries it: that is
    # how a paper sets its title over a 10pt body, and how a cover banner is set. Folding by
    # character share alone would erase exactly those ranks.
    rare_high = _DocStats.from_paras(
        [("x" * 40, None, {"size": 10.0})] * 50
        + [("x" * 40, None, {"size": 14.0})] * 5
        + [("x" * 20, None, {"size": 20.0})])
    assert rare_high.is_larger(20.0) is True
    assert rare_high.size_share(20.0) < 0.02
    assert rare_high.size_share(10.0) > 0.5


def test_heading_evidence_rare_size_rank():
    """A rare rank counts as a font step only when another signal corroborates the line."""
    stats = _DocStats.from_paras(
        [("x" * 40, None, {"size": 10.0})] * 50 + [("x" * 40, None, {"size": 14.0})] * 5)
    banner = {"size": 20.0}
    score, signals = _heading_evidence("Some Banner Text", None, banner, {"stats": stats})
    assert "larger_font" not in signals
    assert score < _HEADING_EVIDENCE_MIN
    score, signals = _heading_evidence("Some Banner Text", None, {"size": 20.0, "bold": True},
                                       {"stats": stats})
    assert "larger_font" in signals


def test_refine_by_visual():
    paras = [("第一章 这是一个用于测试视觉降级的完整句子。", "struct:章", {"font": "SimSun", "size": 12}),
             ("第一条 目的", "struct:条", {"font": "SimSun", "size": 12})]
    refined = ["struct:章", "struct:条"]
    _refine_by_visual(paras, refined)
    assert refined[0] is None
    assert refined[1] == "struct:条"


def test_is_annex_boundary():
    assert _is_annex_boundary("附录A", "struct:annex") is True
    assert _is_annex_boundary("附录A 说明", "struct:annex") is True
    assert _is_annex_boundary("附件1 技术要求", "struct:annex") is True
    assert _is_annex_boundary("ANNEX I ESSENTIAL REQUIREMENTS", "struct:annex") is True
    assert _is_annex_boundary("附件1规定了应当提交的材料。", "struct:annex") is False
    assert _is_annex_boundary("第一章", "struct:章") is False


def test_refine_toc():
    paras = [("第一章 总则............... 1", "struct:章", None)]
    refined = ["struct:章"]
    _refine_toc(paras, refined)
    assert refined[0] is None


def test_strip_toc_page_and_norm_heading():
    assert _strip_toc_page("第一章 总则........ 1") == "第一章 总则"
    assert _norm_heading("第一章 总则") == "总则"
    assert _norm_heading("1.1 Overview") == "overview"


def test_extract_toc_entries():
    paras = [("第一章 总则........ 1", "struct:章", {"indent": 0}),
             ("第一条 目的........ 2", "struct:条", {"indent": 2}),
             ("第二章 分则........ 3", "struct:章", {"indent": 0})]
    entries = _extract_toc_entries(paras)
    assert entries == [("总则", 1), ("目的", 2), ("分则", 1)]


def test_match_toc_level():
    toc_entries = [("基本原则", 2)]
    assert _match_toc_level("第一条 基本原则", toc_entries) == 2
    assert _match_toc_level("第一条 基本原则的补充", toc_entries) == 2
    assert _match_toc_level("第一条 目的", toc_entries) is None


def test_apply_toc_levels():
    paras = [("第一条 基本原则", "struct:条", None),
             ("第一条 目的", "struct:条", None)]
    levels = [1, 1]
    new_levels = _apply_toc_levels(paras, levels, [("基本原则", 2)])
    assert new_levels == [2, 1]


def test_refine_region():
    paras = [("第一章 总则", "struct:章", None),
             ("第一条 目的", "struct:条", None),
             ("第二条 内容", "struct:条", None)]
    assert _refine_region(paras) == ["struct:章", "struct:条", "struct:条"]


def test_struct_rank():
    assert _struct_rank("struct:章") == (0, 1)
    assert _struct_rank("struct:article") == (1, 3)
    assert _struct_rank("struct:unknown") == (2, 0)


def test_infer_heading_levels_struct_num():
    numbered = [("第一章", "struct:章"), ("第一条", "struct:条"), ("1.1", "num:1:dot")]
    levels = _infer_heading_levels(numbered)
    assert levels == {"struct:章": 1, "struct:条": 2, "num:1:dot": 3}


def test_infer_heading_levels_annex():
    numbered = [("附录A", "struct:annex"), ("A.1", "enum:letter_num:1")]
    levels = _infer_heading_levels(numbered, is_annex_region=True)
    assert levels == {"struct:annex": 1, "enum:letter_num:1": 2}


def test_infer_heading_levels_fallback():
    numbered = [("一、", "enum:cjk"), ("（一）", "enum:cjk_paren")]
    levels = _infer_heading_levels(numbered)
    assert levels == {"enum:cjk": 1, "enum:cjk_paren": 2}


def test_build_doc_title():
    from pathlib import Path
    assert _build_doc_title("我的标题", Path("doc.txt")) == "# 我的标题"
    assert _build_doc_title("", Path("doc.txt")) == "# doc"
    assert _build_doc_title(None, Path("doc.txt")) == "# doc"


def test_anchor_slug():
    assert _anchor_slug("Hello World") == "hello-world"
    assert _anchor_slug("第一章 总则") == "第一章-总则"


def test_build_toc():
    md = "# 标题\n\n## 第一章 总则\n\n正文\n"
    out = _build_toc(md)
    assert "## 目录" in out
    assert "[第一章 总则](#第一章-总则)" in out

    assert _build_toc("# 标题\n\n正文\n") == "# 标题\n\n正文\n"