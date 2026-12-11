#!/usr/bin/env python3
"""Cross-tool benchmark script for allmarkdown / markitdown / pandoc / anydoc / anymd / docforge.

Generates synthetic samples under examples/samples/synthetic/, and together with real files under
examples/samples/real/, runs all six tools to convert them, outputting the format-support matrix,
content-fidelity group counts, runtime, and heading/table recognition P/R/F.

Usage:
  cd <project root>
  .venv/bin/python examples/benchmark_tools.py
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unicodedata
from pathlib import Path

EXAMPLES = Path(__file__).resolve().parent
SAMPLES_DIR = EXAMPLES / "samples" / "synthetic"
REAL_DIR = EXAMPLES / "samples" / "real"
OUTPUT_DIR = EXAMPLES / "benchmark_output"
GT_PATH = EXAMPLES / "benchmark_gt.json"

_VENV_BIN = Path(sys.prefix) / "bin"
MARKITDOWN_BIN = str(_VENV_BIN / "markitdown")
PANDOC_BIN = str(_VENV_BIN / "pandoc")
ANYMD_BIN = os.environ.get("ANYMD_BIN") or shutil.which("anymd")
DOCFORGE_BIN = os.environ.get("DOCFORGE_BIN") or shutil.which("docforge")
BENCH_PYTHON = sys.executable

TOOLS = ["allmarkdown", "markitdown", "pandoc", "anydoc"]
if ANYMD_BIN:
    TOOLS.append("anymd")
if DOCFORGE_BIN:
    TOOLS.append("docforge")

FORMATS = [
    ("bench_docx", "docx"),
    ("bench_pdf", "pdf"),
    ("bench_xlsx", "xlsx"),
    ("bench_txt", "txt"),
    ("bench_xls", "xls"),
]

# Formats each tool is declared to handle. This separates two very different outcomes of a failed
# run: "the tool has no reader for this format at all" (a capability boundary, excluded from every
# accuracy denominator) versus "the tool claims this format but broke on this file" (a real defect,
# counted as a miss for the whole file). Without that split, a tool that silently skips the hard
# files would score higher than one that attempts them.
SUPPORTED_EXTS = {
    "allmarkdown": {".docx", ".pdf", ".xlsx", ".txt", ".xls"},
    "markitdown": {".docx", ".pdf", ".xlsx", ".txt", ".xls"},
    "pandoc": {".docx", ".xlsx", ".txt"},
    "anydoc": {".docx", ".pdf", ".xlsx", ".xls"},
    "anymd": {".docx", ".pdf", ".xlsx", ".xls", ".txt"},
    "docforge": {".pdf"},
}

# Legacy binary .doc: no sample is generated for actual testing; support status is statically annotated from each tool's actual capability.
DOC_SUPPORT = {
    "allmarkdown": False,
    "markitdown": False,
    "pandoc": False,
    "anydoc": True,
    "anymd": False,
    "docforge": False,
}

def _pipe_ok(md):
    # Pipe-cell: escaped as a\|b in pipe tables, or fallback HTML table <td>a|b</td>; both count as correct
    return "a\\|b" in md or "<td>a|b</td>" in md


def _newline_ok(md):
    # Newline-cell: <br> or XHTML <br/> / <br /> all count as correctly preserved
    return any(s in md for s in ("<br>", "<br/>", "<br />"))


_UNDERSCORE_EMPHASIS_RE = re.compile(
    r"(?<![A-Za-z0-9\\])(_{1,3})([^_\n]+)(\1)(?![A-Za-z0-9])"
)


def _canonical_inline(md):
    """Fold underscore emphasis to asterisks so an equivalent dialect is not scored as a miss.

    *x* / _x_, **x** / __x__, and ***x*** / ___x___ carry the same CommonMark meaning; the
    assertions only check that emphasis survived, not which delimiter a converter chose. A
    backslash escape (\\_) and a word-internal underscore (snake_case) are left untouched, and
    heading levels, table pipes and <br> line breaks are not rewritten at all.
    """
    return _UNDERSCORE_EMPHASIS_RE.sub(
        lambda m: "*" * len(m.group(1)) + m.group(2) + "*" * len(m.group(3)), md
    )


CHECKS = {
    "bench_docx": [
        ("标题层级", "标题一级 #", lambda md: "# 一级标题" in md),
        ("标题层级", "标题二级 ##", lambda md: "## 二级标题" in md),
        ("标题层级", "标题三级 ###", lambda md: "### 三级标题" in md),
        ("行内样式", "加粗 **", lambda md: "**加粗文本**" in md),
        ("行内样式", "斜体 *", lambda md: "*斜体文本*" in md),
        ("行内样式", "粗斜 ***", lambda md: "***粗斜文本***" in md),
        ("行内样式", "行内代码 `", lambda md: "`代码文本`" in md),
        ("链接", "超链接 URL 保留", lambda md: "[链接文字](https://example.com)" in md),
        ("表格结构", "表格竖线转义", _pipe_ok),
        ("表格结构", "表格换行 <br>", _newline_ok),
        ("表格结构", "合并单元格", lambda md: "合并" in md),
    ],
    "bench_pdf": [
        ("正文保底", "普通文本", lambda md: "Normal text" in md),
        ("行内样式", "粗体 **", lambda md: "**This is bold text**" in md),
        ("行内样式", "斜体 *", lambda md: "*This is italic text*" in md),
        ("行内样式", "粗斜 ***", lambda md: "***This is bold italic text***" in md),
    ],
    "bench_xlsx": [
        ("表格结构", "表头", lambda md: "名称" in md),
        ("表格结构", "竖线转义", _pipe_ok),
        ("表格结构", "换行 <br>", _newline_ok),
        ("表格结构", "多 sheet", lambda md: "第二表" in md),
        ("表格结构", "空单元格", lambda md: "仅左" in md),
    ],
    "bench_txt": [
        ("标题层级", "章标题推断 ##", lambda md: "## 第一章 总则" in md),
        ("标题层级", "条标题推断 ###", lambda md: "### 第一条 目的" in md),
        ("正文保底", "正文保留", lambda md: "正文内容" in md),
    ],
    "bench_xls": [
        ("表格结构", "表头", lambda md: "名称" in md),
        ("表格结构", "竖线转义", _pipe_ok),
        ("表格结构", "换行 <br>", _newline_ok),
    ],
}

# Content-fidelity capability group order, used to summarize passed/total items per group
GROUP_ORDER = ["标题层级", "行内样式", "表格结构", "链接", "正文保底"]


# --------------------------------------------------------------------------
# Sample generation
# --------------------------------------------------------------------------
def gen_docx(path):
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE
    from docx.oxml.ns import qn

    doc = Document()
    doc.add_heading("一级标题", level=1)
    doc.add_heading("二级标题", level=2)
    doc.add_heading("三级标题", level=3)
    doc.add_paragraph("正文段落")

    p = doc.add_paragraph()
    p.add_run("加粗文本").bold = True
    p = doc.add_paragraph()
    p.add_run("斜体文本").italic = True
    p = doc.add_paragraph()
    r = p.add_run("粗斜文本")
    r.bold = True
    r.italic = True
    p = doc.add_paragraph()
    r = p.add_run("代码文本")
    r._element.get_or_add_rPr().get_or_add_rStyle().set(qn("w:val"), "VerbatimChar")

    p = doc.add_paragraph()
    p.add_run("前文")
    r_id = p.part.relate_to(
        "https://example.com", RELATIONSHIP_TYPE.HYPERLINK, is_external=True
    )
    hl = p._p.makeelement(qn("w:hyperlink"), {qn("r:id"): r_id})
    r_el = hl.makeelement(qn("w:r"), {})
    t_el = r_el.makeelement(qn("w:t"), {})
    t_el.text = "链接文字"
    r_el.append(t_el)
    hl.append(r_el)
    p._p.append(hl)

    t1 = doc.add_table(rows=2, cols=2)
    t1.cell(0, 0).text = "名称"
    t1.cell(0, 1).text = "值"
    t1.cell(1, 0).text = "a|b"
    t1.cell(1, 1).text = "x\ny"

    t2 = doc.add_table(rows=2, cols=2)
    t2.cell(0, 0).text = "合并"
    t2.cell(0, 1).text = "B"
    t2.cell(1, 1).text = "D"
    t2.cell(0, 0).merge(t2.cell(1, 0))

    doc.save(str(path))


def gen_pdf(path):
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Normal text", fontsize=12)
    page.insert_text((72, 100), "This is bold text", fontname="hebo", fontsize=12)
    page.insert_text((72, 128), "This is italic text", fontname="heit", fontsize=12)
    page.insert_text((72, 156), "This is bold italic text", fontname="hebi", fontsize=12)
    doc.save(str(path))
    doc.close()


def gen_xlsx(path):
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.append(["名称", "值"])
    ws.append(["a|b", "x\ny"])
    ws.append(["仅左", None])
    ws2 = wb.create_sheet("第二表")
    ws2.append(["列1", "列2"])
    ws2.append(["1", "2"])
    wb.save(str(path))


def gen_txt(path):
    path.write_text(
        "第一章 总则\n\n第一条 目的\n\n正文内容\n\n第二章 分则\n\n第二条 内容\n",
        encoding="utf-8",
    )


def gen_xls(path):
    code = (
        "import sys, xlwt\n"
        "wb = xlwt.Workbook()\n"
        "ws = wb.add_sheet('数据')\n"
        "ws.write(0, 0, '名称'); ws.write(0, 1, '值')\n"
        "ws.write(1, 0, 'a|b'); ws.write(1, 1, 'x\\ny')\n"
        "wb.save(sys.argv[1])\n"
    )
    ok, _, _, _, err = _run([BENCH_PYTHON, "-c", code, str(path)], 60)
    if not ok:
        raise RuntimeError(f"failed to generate xls: {err}")


def gen_all():
    SAMPLES_DIR.mkdir(parents=True, exist_ok=True)
    # Fixed test cases: reuse files if they already exist, avoiding case drift from overwriting on every run
    targets = {
        SAMPLES_DIR / "bench_docx.docx": gen_docx,
        SAMPLES_DIR / "bench_pdf.pdf": gen_pdf,
        SAMPLES_DIR / "bench_xlsx.xlsx": gen_xlsx,
        SAMPLES_DIR / "bench_txt.txt": gen_txt,
        SAMPLES_DIR / "bench_xls.xls": gen_xls,
    }
    for path, gen in targets.items():
        if not path.exists():
            gen(path)


# --------------------------------------------------------------------------
# Tool invocation
# --------------------------------------------------------------------------
def _run(cmd, timeout):
    t0 = time.perf_counter()
    try:
        r = subprocess.run(
            cmd, capture_output=True, text=True, encoding="utf-8", timeout=timeout
        )
        dt = time.perf_counter() - t0
        return r.returncode == 0, r.stdout, r.stderr, dt, (
            "" if r.returncode == 0 else r.stderr.strip()
        )
    except subprocess.TimeoutExpired:
        return False, "", "", time.perf_counter() - t0, "timeout"
    except Exception as e:
        return False, "", "", time.perf_counter() - t0, f"{type(e).__name__}: {e}"


def run_allmarkdown(path, stem=None, timeout=300):
    from allmarkdown.core import convert_to_md

    t0 = time.perf_counter()
    try:
        _, md = convert_to_md(path)
        dt = time.perf_counter() - t0
        return True, md, "", dt
    except Exception as e:
        return False, "", str(e), time.perf_counter() - t0


def run_markitdown(path, stem=None, timeout=300):
    ok, out, _, dt, err = _run([MARKITDOWN_BIN, str(path)], timeout)
    return ok, out if ok else "", err, dt


def run_pandoc(path, stem=None, timeout=300):
    fmap = {
        ".docx": "docx",
        ".txt": "markdown",
        ".pdf": "pdf",
        ".xlsx": "xlsx",
        ".xls": "xls",
    }
    fmt = fmap.get(path.suffix.lower(), path.suffix[1:])
    ok, out, _, dt, err = _run(
        [PANDOC_BIN, str(path), "-f", fmt, "-t", "gfm"], timeout
    )
    return ok, out if ok else "", err, dt


def run_anydoc(path, stem=None, timeout=600):
    import anydoc

    t0 = time.perf_counter()
    try:
        md = anydoc.to_markdown(str(path))
        dt = time.perf_counter() - t0
        return True, md, "", dt
    except Exception as e:
        return False, "", str(e), time.perf_counter() - t0


def run_anymd(path, stem=None, timeout=600):
    ok, out, _, dt, err = _run([ANYMD_BIN, "--images", "none", str(path)], timeout)
    return ok, out if ok else "", err, dt


def run_docforge(path, stem=None, timeout=600):
    # `-o` takes a file path, not a directory (a directory raises IsADirectoryError).
    with tempfile.TemporaryDirectory() as d:
        out = Path(d) / "out.md"
        ok, _, _, dt, err = _run(
            [DOCFORGE_BIN, "convert", str(path), "-o", str(out), "--format", "md"],
            timeout,
        )
        if not ok:
            return False, "", err, dt
        return True, out.read_text("utf-8"), "", dt


RUNNERS = {
    "allmarkdown": run_allmarkdown,
    "markitdown": run_markitdown,
    "pandoc": run_pandoc,
    "anydoc": run_anydoc,
    "anymd": run_anymd,
    "docforge": run_docforge,
}


def _short(err):
    if not err:
        return ""
    return err.splitlines()[0][:80]


def _save(run_dir, tool, stem, md):
    outdir = run_dir / tool
    outdir.mkdir(parents=True, exist_ok=True)
    (outdir / f"{stem}.md").write_text(md, encoding="utf-8")


_SEP_CELL = re.compile(r":?-+:?")


def _is_separator_row(ln):
    """Whether the line is a Markdown table separator row (| --- | --- |, optionally with : alignment markers).

    Validate cell by cell: every non-empty cell must look like --- / :--- / ---: / :---:.
    RFC BNF grammar lines with quotes, and ASCII-state-diagram pure |- connector lines with spaces
    in between, all fail per-cell matching, so only real pipe tables are recognized.
    """
    s = ln.strip()
    if not (s.startswith("|") and s.endswith("|")):
        return False
    cells = [c.strip() for c in s[1:-1].split("|") if c.strip()]
    return bool(cells) and all(_SEP_CELL.fullmatch(c) for c in cells)


_PAGE_MARKER_RE = re.compile(
    r"^\s*(?:<!--\s*page\s*[:=]\s*(\d+)\s*-->|-{3,}\s*page\s+(\d+)\s*-{3,})\s*$",
    re.IGNORECASE,
)
_HTML_TABLE_TAG_RE = re.compile(r"</?table\b[^>]*>", re.IGNORECASE)


def _table_blocks(md, sheet_names=None, single_sheet=False):
    """Extract Markdown/HTML table blocks, preserving any detectable page position.

    A source page is attached when the Markdown contains an explicit page marker. For
    spreadsheets, sheet headings map table blocks to the corresponding 1-based sheet
    ordinal. When the output has no location marker, page is None and the matcher may
    use sequence order while reporting that the page could not be verified.
    """
    blocks = []
    pipe_lines = []
    pipe_page = None
    html_lines = []
    html_depth = 0
    html_page = None
    current_page = 1 if single_sheet else None
    sheet_pages = {
        _normalize_heading(name): i for i, name in enumerate(sheet_names or (), 1)
    }
    fence_char = None

    def flush_pipe():
        nonlocal pipe_lines, pipe_page
        if len(pipe_lines) >= 2 and any(_is_separator_row(row) for row in pipe_lines):
            blocks.append({"lines": pipe_lines, "page": pipe_page})
        pipe_lines = []
        pipe_page = None

    for line in md.splitlines():
        fence = re.match(r"^\s*(`{3,}|~{3,})", line)
        if fence:
            marker = fence.group(1)[0]
            if fence_char is None:
                flush_pipe()
                fence_char = marker
            elif fence_char == marker:
                fence_char = None
            continue
        if fence_char is not None:
            continue

        page_match = _PAGE_MARKER_RE.match(line)
        if page_match:
            flush_pipe()
            current_page = int(next(group for group in page_match.groups() if group))
            continue

        heading = re.match(r"^\s{0,3}#{1,6}\s+(.+?)\s*#*\s*$", line)
        if heading and sheet_pages:
            heading_text = _normalize_heading(heading.group(1))
            if heading_text in sheet_pages:
                flush_pipe()
                current_page = sheet_pages[heading_text]

        if html_depth:
            html_lines.append(line)
            for tag in _HTML_TABLE_TAG_RE.findall(line):
                html_depth += -1 if tag.startswith("</") else 1
            if html_depth <= 0:
                blocks.append({"lines": html_lines, "page": html_page})
                html_lines = []
                html_depth = 0
                html_page = None
            continue

        if _HTML_TABLE_TAG_RE.search(line) and re.search(r"<table\b", line, re.IGNORECASE):
            flush_pipe()
            html_lines = [line]
            html_page = current_page
            html_depth = sum(
                -1 if tag.startswith("</") else 1
                for tag in _HTML_TABLE_TAG_RE.findall(line)
            )
            if html_depth <= 0:
                blocks.append({"lines": html_lines, "page": html_page})
                html_lines = []
                html_depth = 0
                html_page = None
            continue

        if line.strip().startswith("|"):
            if not pipe_lines:
                pipe_page = current_page
            pipe_lines.append(line)
        else:
            flush_pipe()

    flush_pipe()
    if html_lines:
        blocks.append({"lines": html_lines, "page": html_page})
    return blocks


def _metrics(md):
    headings = len(_extract_headings(md))
    blocks = _table_blocks(md)
    table_blocks = len(blocks)
    table_rows = sum(
        sum(len(re.findall(r"<tr\b", line, re.IGNORECASE)) for line in block["lines"])
        if any(re.search(r"<table\b", line, re.IGNORECASE) for line in block["lines"])
        else sum(not _is_separator_row(line) for line in block["lines"])
        for block in blocks
    )
    return len(md), headings, table_blocks, table_rows


def _prf(tp, fp, fn):
    """Compute precision/recall/f1 from accumulated hit(tp)/extra(fp)/miss(fn).

    fp=extra (false positives), fn=miss (false negatives). Return 0 when a denominator is 0,
    avoiding division by zero when there is no GT or zero output.
    """
    p = tp / (tp + fp) if (tp + fp) else 0.0
    r = tp / (tp + fn) if (tp + fn) else 0.0
    f1 = 2 * p * r / (p + r) if (p + r) else 0.0
    return p, r, f1


def _normalize_heading(text):
    """Normalize heading text for prefix comparison across converters."""
    t = re.sub(r"^#+\s*", "", text.strip())
    t = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", t)
    t = re.sub(r"(\*{1,3}|_{1,3}|~~|`)(.+?)\1", r"\2", t)
    t = re.sub(r"<[^>]+>", " ", t)
    t = unicodedata.normalize("NFKC", t)
    t = re.sub(r"\.(?:pdf|docx?|xlsx?|xls|txt|rtf|odt|pptx?)$", "", t.strip(), flags=re.IGNORECASE)
    t = t.casefold()
    t = "".join(" " if unicodedata.category(char).startswith("P") else char for char in t)
    return " ".join(t.split())


_HEADING_NUM_RE = re.compile(
    r"^("
    r"(?:article|chapter|section)\s+[0-9]+[a-z]?(?:\.[0-9]+)*"
    r"|(?:chapter|annex)\s+[ivxlcdm]+"
    r"|"
    r"[0-9]+(?:\.[0-9]+)*(?:[.、．])?"
    r"|第[一二三四五六七八九十百千0-9]+[章节条款部分]"
    r"|[（(][一二三四五六七八九十]+[)）]"
    r"|[一二三四五六七八九十]+[、.．]"
    r"|[A-Z](?![a-z])(?:\.[0-9]+)*(?:[.、．])?"
    r"|[IVXLCDM]+[.、．]"
    r"|§[0-9]+(?:\.[0-9]+)*"
    r")",
    re.IGNORECASE,
)


def _heading_numbering(text):
    """Extract the leading numbering token (e.g. '1.1', '第一章', '（一）'), else ''."""
    m = _HEADING_NUM_RE.match(text.strip())
    if not m:
        return ""
    # Drop the separator that follows the number ("1.1." and "1.1" are the same numbering)
    token = re.sub(r"[.\u3001\uFF0E]+$", "", m.group(1))
    return re.sub(r"\s+", "", token).casefold()


def _heading_text_matches(gt_text, out_text):
    """Match when the complete normalized GT heading prefixes the output heading."""
    gt_num = _heading_numbering(gt_text)
    out_num = _heading_numbering(out_text)
    if gt_num and out_num and gt_num != out_num:
        return False
    gt_normalized = _normalize_heading(gt_text)
    out_normalized = _normalize_heading(out_text)
    return bool(gt_normalized) and (
        out_normalized == gt_normalized or out_normalized.startswith(gt_normalized + " ")
    )


def _extract_headings(md):
    """Extract Markdown/HTML heading blocks, ignoring heading-like code examples."""
    headings = []
    fence_char = None
    for ln in md.splitlines():
        fence = re.match(r"^\s*(`{3,}|~{3,})", ln)
        if fence:
            marker = fence.group(1)[0]
            if fence_char is None:
                fence_char = marker
            elif fence_char == marker:
                fence_char = None
            continue
        if fence_char is not None:
            continue

        markdown_heading = re.match(r"^\s{0,3}(#{1,6})(?:\s+|$)(.*?)\s*#*\s*$", ln)
        if markdown_heading:
            headings.append((len(markdown_heading.group(1)), markdown_heading.group(2).strip()))
            continue

        html_heading = re.fullmatch(
            r"\s*<h([1-6])\b[^>]*>(.*?)</h\1\s*>\s*", ln, re.IGNORECASE
        )
        if html_heading:
            text = re.sub(r"<[^>]+>", "", html_heading.group(2)).strip()
            headings.append((int(html_heading.group(1)), text))
    return headings


def _is_filename_title(text, file_name):
    """Match a filename fallback whether a tool emits the extension or only the stem."""
    path = Path(file_name)
    normalized = _normalize_heading(text)
    return normalized in {
        _normalize_heading(path.name),
        _normalize_heading(path.stem),
    }


def _normalize_levels(levels):
    """Normalize heading levels so the minimum becomes 1 (relative levels)."""
    if not levels:
        return []
    m = min(levels)
    return [lvl - m + 1 for lvl in levels]


def _match_heading_instances(gt_headings, out_headings):
    """Match section headings by relative level, numbering compatibility, and GT prefix."""
    gt_levels = _normalize_levels([lvl for lvl, _ in gt_headings])
    out_levels = _normalize_levels([lvl for lvl, _ in out_headings])

    candidates = []
    for i, (gt_level, gt_text) in enumerate(gt_headings):
        for j, (out_level, out_text) in enumerate(out_headings):
            if gt_levels[i] != out_levels[j]:
                continue
            if not _heading_text_matches(gt_text, out_text):
                continue
            # Prefer the most specific GT prefix if several headings share a prefix.
            candidates.append((len(_normalize_heading(gt_text)), i, j))

    candidates.sort(key=lambda candidate: -candidate[0])
    used_gt = set()
    used_out = set()
    tp = 0
    for _specificity, i, j in candidates:
        if i in used_gt or j in used_out:
            continue
        used_gt.add(i)
        used_out.add(j)
        tp += 1

    fn = len(gt_headings) - tp
    fp = len(out_headings) - tp
    return tp, fp, fn


def _match_headings(gt_headings, out_headings, file_name, gt_main_title):
    """Score the main title as its own item, then compare body headings by relative level.

    The GT already describes the document as it is: a real main title sits at level 1 (recorded in
    ``gt_main_title``) while a document without one starts its body headings at level 1. On the
    output side only a filename stand-in is dropped outright, since a tool that found no
    in-document title must not be credited for echoing the filename. A heading that opens the
    output outline above the rest occupies the title slot: it is scored against the GT main title
    but kept out of the body comparison, so one wrong title cannot shift every body level by one.
    Body levels are compared relatively, which keeps tools that legitimately emit no title
    comparable to the ones that do. The title verdict is then folded into the same tp/fp/fn
    tally as the body, so the report still shows a single heading P/R/F.
    """
    gt_title = gt_main_title or None
    gt_body = gt_headings[1:] if gt_title else list(gt_headings)

    out_title = None
    title_attempt = False
    out_body = list(out_headings)
    if out_headings:
        first_level, first_text = out_headings[0]
        is_stand_in = _is_filename_title(first_text, file_name)
        matches_gt_title = bool(gt_title) and _heading_text_matches(gt_title, first_text)
        opens_outline = (
            gt_title is not None
            and len(out_headings) > 1
            and first_level < out_headings[1][0]
        )
        if is_stand_in or matches_gt_title or opens_outline:
            out_body = out_headings[1:]
            if matches_gt_title:
                out_title = out_headings[0]
            elif not is_stand_in:
                title_attempt = True

    tp, fp, fn = _match_heading_instances(gt_body, out_body)
    if gt_title:
        if out_title is not None:
            tp += 1
        else:
            fn += 1
            fp += int(title_attempt)
    return tp, fp, fn


def _match_heading_detection(gt_body, out_body):
    """Order-preserving 1:1 text match that ignores heading levels entirely.

    Detection ("did the tool emit this heading at all") and structure ("at what depth did it
    nest it") are different capabilities, so they are measured separately. Because levels never
    enter this match, one mis-levelled heading cannot shift every other heading out of alignment
    the way a global level anchor would. Unmatched output headings are reported as false
    positives, and the ones nested under an already-matched heading are counted as extra detail
    so that a finer-grained outline is visible rather than silently punished.
    """
    m, n = len(gt_body), len(out_body)
    lcs = [[0] * (n + 1) for _ in range(m + 1)]
    for i in range(m - 1, -1, -1):
        row, next_row = lcs[i], lcs[i + 1]
        gt_text = gt_body[i][1]
        for j in range(n - 1, -1, -1):
            if _heading_text_matches(gt_text, out_body[j][1]):
                row[j] = next_row[j + 1] + 1
            else:
                row[j] = max(next_row[j], row[j + 1])

    pairs = []
    i = j = 0
    while i < m and j < n:
        if _heading_text_matches(gt_body[i][1], out_body[j][1]) and lcs[i][j] == lcs[i + 1][j + 1] + 1:
            pairs.append((i, j))
            i += 1
            j += 1
        elif lcs[i + 1][j] >= lcs[i][j + 1]:
            i += 1
        else:
            j += 1

    matched_out = {j for _, j in pairs}
    extra_detail = 0
    last_matched_level = None
    for j, (level, _) in enumerate(out_body):
        if j in matched_out:
            last_matched_level = level
        elif last_matched_level is not None and level > last_matched_level:
            extra_detail += 1
    return len(pairs), n - len(pairs), m - len(pairs), pairs, extra_detail


def _structure_agreement(gt_body, out_body, pairs):
    """Compare the nesting direction of consecutive matched headings.

    Only the sign of the level change is compared, so a document-wide level offset costs
    nothing while a genuine promotion/demotion of a section is caught. Each comparison involves
    two headings, which bounds the damage of a single mis-levelled heading instead of letting it
    invalidate the whole outline.
    """
    ok = bad = 0
    for (i1, j1), (i2, j2) in zip(pairs, pairs[1:]):
        if j2 <= j1:
            bad += 1
            continue
        gt_delta = (gt_body[i2][0] > gt_body[i1][0]) - (gt_body[i2][0] < gt_body[i1][0])
        out_delta = (out_body[j2][0] > out_body[j1][0]) - (out_body[j2][0] < out_body[j1][0])
        if gt_delta == out_delta:
            ok += 1
        else:
            bad += 1
    return ok, bad


def _score_headings(gt_headings, out_headings, file_name, gt_main_title):
    """Return legacy combined counts plus the decoupled detection and structure measures."""
    gt_title = gt_main_title or None
    gt_body = gt_headings[1:] if gt_title else list(gt_headings)

    out_body = list(out_headings)
    out_title = None
    title_attempt = False
    if out_headings:
        first_text = out_headings[0][1]
        is_stand_in = _is_filename_title(first_text, file_name)
        matches_gt_title = bool(gt_title) and _heading_text_matches(gt_title, first_text)
        if is_stand_in or matches_gt_title:
            out_body = out_headings[1:]
            if matches_gt_title:
                out_title = out_headings[0]
            elif not is_stand_in:
                title_attempt = True

    det_tp, det_fp, det_fn, pairs, extra_detail = _match_heading_detection(gt_body, out_body)
    if gt_title:
        if out_title is not None:
            det_tp += 1
        else:
            det_fn += 1
            det_fp += int(title_attempt)
    struct_ok, struct_bad = _structure_agreement(gt_body, out_body, pairs)

    return {
        "legacy": _match_headings(gt_headings, out_headings, file_name, gt_main_title),
        "detection": (det_tp, det_fp, det_fn),
        "structure": (struct_ok, struct_bad),
        "extra_detail": extra_detail,
    }


def _match_tables(gt_tables, out_tables, page_tolerance=1):
    """Order-preserving 1:1 table alignment, using page distance when both sides know it.

    If either side has no page (DOCX pagination or a converter that emits no PDF page
    markers), a sequence match is allowed and counted as page-unverified. When both
    pages are known, they must be within the configured tolerance.
    """
    from functools import lru_cache

    def page_number(item):
        page = item.get("page")
        return page if isinstance(page, int) and not isinstance(page, bool) else None

    @lru_cache(maxsize=None)
    def best(i, j):
        if i >= len(gt_tables) or j >= len(out_tables):
            return 0, 0  # total pairs, page-verified pairs

        candidates = [best(i + 1, j), best(i, j + 1)]
        gt_page = page_number(gt_tables[i])
        out_page = page_number(out_tables[j])
        if gt_page is None or out_page is None or abs(gt_page - out_page) <= page_tolerance:
            total, verified = best(i + 1, j + 1)
            candidates.append((total + 1, verified + int(gt_page is not None and out_page is not None)))
        return max(candidates, key=lambda pair: (pair[0], pair[1]))

    tp, verified = best(0, 0)
    return tp, len(out_tables) - tp, len(gt_tables) - tp, tp - verified


def main():
    gen_all()

    # Each run generates a timestamped subdirectory to keep historical results for comparison
    run_dir = OUTPUT_DIR / time.strftime("%Y%m%d_%H%M%S")
    run_dir.mkdir(parents=True, exist_ok=True)

    samples = sorted(path for path in SAMPLES_DIR.glob("*") if path.is_file())
    real_files = sorted(
        list(REAL_DIR.glob("*.pdf"))
        + list(REAL_DIR.glob("*.docx"))
        + list(REAL_DIR.glob("*.txt"))
        + list(REAL_DIR.glob("*.xlsx"))
        + list(REAL_DIR.glob("*.xls"))
    )

    # Files with the same stem (e.g. messy.docx/pdf/txt/xlsx) are distinguished by file name to avoid result/output overwriting each other
    seen = set()
    uniq = {}
    for f in samples + real_files:
        s = f.stem
        if s in seen:
            s = f.name
        seen.add(s)
        uniq[f] = s

    results = {}
    for f in samples + real_files:
        stem = uniq[f]
        results[stem] = {}
        for tool in TOOLS:
            ok, md, err, dt = RUNNERS[tool](f, stem)
            if ok:
                _save(run_dir, tool, stem, md)
            results[stem][tool] = {"ok": ok, "md": md, "err": err, "time": dt}

    # Format-support matrix (.doc is a static annotation; the support count includes .doc)
    print("\n" + "=" * 72)
    print("Format-support matrix (.doc is a static annotation; no sample was generated for actual testing)")
    print("=" * 72)
    header = (
        "Tool".ljust(12)
        + "".join(ext.ljust(8) for _, ext in FORMATS)
        + "doc".ljust(8)
        + "Supported".ljust(8)
    )
    print(header)
    for tool in TOOLS:
        row = tool.ljust(12)
        sup = 0
        for stem, _ in FORMATS:
            r = results[stem][tool]
            if r["ok"]:
                sup += 1
            row += ("✓" if r["ok"] else "✗").ljust(8)
        if DOC_SUPPORT[tool]:
            sup += 1
        row += ("✓" if DOC_SUPPORT[tool] else "✗").ljust(8)
        row += f"{sup}/{len(FORMATS) + 1}".ljust(8)
        print(row)

    sample_count = len(samples) + len(real_files)
    print(f"Actual sample conversions (synthetic + real; static .doc excluded; total={sample_count}):")
    for tool in TOOLS:
        succeeded = sum(results[stem][tool]["ok"] for stem in results)
        print(f"  {tool}= {succeeded}/{sample_count} succeeded, {sample_count - succeeded} failed")

    # Content fidelity (counted by capability group). The denominator is the assertion count on
    # formats the tool declares support for: an unsupported format contributes no assertions at
    # all, while a supported format that failed still contributes its assertions and simply fails
    # them. So "15/19" and "14/26" are both honest -- they just cover different amounts of the suite.
    print("\n" + "=" * 72)
    print("Content fidelity (grouped by capability, N/M = passed assertions / assertions on supported formats)")
    print("=" * 72)
    for group in GROUP_ORDER:
        line = f"  {group}".ljust(10)
        for tool in TOOLS:
            total = passed = 0
            for stem, ext in FORMATS:
                if f".{ext}" not in SUPPORTED_EXTS[tool]:
                    continue
                r = results[stem][tool]
                for g, _, fn in CHECKS.get(stem, []):
                    if g != group:
                        continue
                    total += 1
                    if r["ok"] and fn(_canonical_inline(r["md"])):
                        passed += 1
            line += f"  {tool}= {passed}/{total}"
        print(line)
    print()
    for tool in TOOLS:
        passed = total = declared = converted = 0
        for stem, ext in FORMATS:
            if f".{ext}" not in SUPPORTED_EXTS[tool]:
                continue
            declared += 1
            r = results[stem][tool]
            if r["ok"]:
                converted += 1
            for _, _, fn in CHECKS.get(stem, []):
                total += 1
                if r["ok"] and fn(_canonical_inline(r["md"])):
                    passed += 1
        print(
            f"  {tool}= {passed}/{total} assertions passed "
            f"({converted}/{declared} check samples converted, {declared}/5 formats supported)"
        )

    # Runtime as input throughput. Total seconds over a whole suite cannot be compared across tools
    # that convert different numbers of files, so the unit is input megabytes per second, summed
    # over the files the tool actually converted. This still varies with document content: a
    # text-only PDF is parsed far faster than an image-heavy one, and small files are dominated by
    # interpreter start-up, so it is a throughput reference rather than a pure algorithm benchmark.
    print("\n" + "=" * 72)
    print("Runtime (input throughput = total input MB / total wall time, over files each tool converted)")
    print("=" * 72)
    for tool in TOOLS:
        ok_files = [f for f in samples + real_files if results[uniq[f]][tool]["ok"]]
        secs = sum(results[uniq[f]][tool]["time"] for f in ok_files)
        mb = sum(f.stat().st_size for f in ok_files) / 1e6
        rate = mb / secs if secs else 0.0
        print(
            f"  {tool}= {rate:.2f} MB/s "
            f"({secs:.1f}s for {mb:.2f} MB across {len(ok_files)} files)"
        )
    print("  Note: throughput depends on document content and size; a text-only PDF parses faster")
    print("  than an image-heavy one, and small files are dominated by process start-up.")

    # Table-block spot check (manually verify whether body text is misdetected)
    print("\n" + "=" * 72)
    print("Table-block spot check (manual verification: the first line of each block, to see whether body text is misdetected)")
    print("=" * 72)
    for f in real_files:
        stem = uniq[f]
        for tool in TOOLS:
            r = results[stem][tool]
            if not r["ok"]:
                continue
            blocks = _table_blocks(r["md"])
            if not blocks:
                continue
            print(f"{f.name} [{tool}] {len(blocks)} table blocks")
            for b in blocks[:3]:
                page = f"page {b['page']}" if b["page"] is not None else "page ?"
                print(f"    ▸ [{page}] {b['lines'][0].strip()}"[:120])
            if len(blocks) > 3:
                print(f"    ... remaining {len(blocks) - 3} skipped")

    # Real samples
    print("\n" + "=" * 72)
    print("Real samples")
    print("=" * 72)
    for f in real_files:
        stem = uniq[f]
        print(f"{f.name}:")
        for tool in TOOLS:
            r = results[stem][tool]
            if r["ok"]:
                n, h, nb, tb = _metrics(r["md"])
                print(f"  {tool}= ✓ ({r['time']:.1f}s, {n} chars, {h} headings, {nb} table blocks/{tb} table rows)")
            else:
                print(f"  {tool}= ✗ ({_short(r['err'])})")

    # GroundTruth comparison
    gt = json.loads(GT_PATH.read_text(encoding="utf-8"))
    gt_files = gt["files"]

    print("\n" + "=" * 72)
    print("GroundTruth comparison (ground truth is read directly from the original documents, not from tool output)")
    print("=" * 72)
    print("Format-support GT: all 6 formats (including the static .doc annotation) should be supported; content-fidelity GT: all 26 assertions should pass (see the per-capability-group N/M above).")
    print("Tables use order-preserving 1:1 alignment; known pages must be within ±1, unknown pages fall back to order and are flagged.")
    print("Main titles are scored like any other heading; a filename stand-in title printed by a tool is dropped unless the GT records a real main title with the same text.")
    print("Section headings are scored twice: detection matches text 1:1 in document order and ignores levels, while structure compares the nesting direction of consecutive matched pairs only. The legacy combined measure requires the relative level to agree as well.")
    print("Unsupported formats are excluded from the denominator (capability boundary); a supported format that fails to convert counts every GT item in that file as a miss.")

    print("A dimension with zero scored ground truth (headings, or table blocks) is reported as n/a and left out of the aggregation.")

    # P/R/F1 aggregation: headings (h) and table blocks (t) are accumulated separately as [tp, fp, fn]
    # h_det / h_struct hold the decoupled heading measures (detection ignores levels; structure is
    # measured only on matched pairs), while h keeps the legacy combined counts for reference.
    agg = {
        tool: {
            "h": [0, 0, 0],
            "h_det": [0, 0, 0],
            "h_struct": [0, 0],
            "h_detail": 0,
            "t": [0, 0, 0],
            "t_unverified": 0,
        }
        for tool in TOOLS
    }
    skipped = {"h": [], "t": []}
    # Per-tool coverage: how many supported files scored, and which failed after being claimed.
    # "outside" records formats the tool converted without declaring support for them; their GT is
    # excluded, because a non-zero-exit check cannot tell real format support from a fallback.
    coverage = {
        tool: {"h_files": 0, "t_files": 0, "failed": [], "unsupported": [], "outside": []}
        for tool in TOOLS
    }

    for f in samples + real_files:
        stem = uniq[f]
        g = gt_files.get(stem)
        if g is None:
            continue
        gt_t_raw = g["tables"]
        gt_tables = gt_t_raw if isinstance(gt_t_raw, list) else [{"page": None}] * gt_t_raw
        gt_t = len(gt_tables)
        gt_headings = g["headings"]
        gt_is_list = isinstance(gt_headings, list)
        gt_h = len(gt_headings) if gt_is_list else gt_headings
        gt_pairs = [(h["level"], h["text"]) for h in gt_headings] if gt_is_list else None
        print(f"\n{f.name}  (GT tables={gt_t}, scored headings={gt_h})")
        if gt_t == 0:
            skipped["t"].append(stem)
        if gt_h == 0:
            skipped["h"].append(stem)
        for tool in TOOLS:
            r = results[stem][tool]
            ext = f.suffix.lower()
            if not r["ok"]:
                if ext in SUPPORTED_EXTS[tool]:
                    # Declared support but the run broke: every GT item in this file is a miss.
                    coverage[tool]["failed"].append(stem)
                    if gt_t > 0:
                        agg[tool]["t"][2] += gt_t
                        coverage[tool]["t_files"] += 1
                    if gt_h > 0:
                        agg[tool]["h"][2] += gt_h
                        agg[tool]["h_det"][2] += gt_h
                        coverage[tool]["h_files"] += 1
                    print(f"  {tool}= ✗ (conversion failed, {gt_h} headings + {gt_t} tables counted as misses)")
                else:
                    coverage[tool]["unsupported"].append(stem)
                    print(f"  {tool}= ✗ (format not supported, excluded)")
                continue
            if ext not in SUPPORTED_EXTS[tool]:
                # A zero exit code is not proof of format support: docforge opens docx/txt through
                # PyMuPDF's reflowable-text fallback (all inline styling and table structure lost)
                # and writes an empty file for xlsx. Scoring those would credit a fallback as a
                # reader, so undeclared formats are excluded exactly as a failed conversion is.
                coverage[tool]["outside"].append(stem)
                print(f"  {tool}= ✓ (converted, but {ext} is outside its declared formats, excluded)")
                continue
            if gt_t > 0:
                coverage[tool]["t_files"] += 1
            if gt_h > 0:
                coverage[tool]["h_files"] += 1
            n, h, nb, tb = _metrics(r["md"])
            sheet_level = 2 if g.get("main_title") else 1
            sheet_names = (
                [heading["text"] for heading in gt_headings if heading["level"] == sheet_level]
                if f.suffix.lower() in {".xls", ".xlsx"} and gt_is_list
                else []
            )
            out_tables = _table_blocks(
                r["md"], sheet_names=sheet_names, single_sheet=len(sheet_names) == 1
            )
            hit_t, extra_t, miss_t, unverified_t = _match_tables(gt_tables, out_tables)
            if gt_is_list:
                out_hs = _extract_headings(r["md"])
                scores = _score_headings(gt_pairs, out_hs, f.name, g.get("main_title"))
                hit_h, extra_h, miss_h = scores["legacy"]
            else:
                hit_h = min(gt_h, h)
                miss_h = max(0, gt_h - h)
                extra_h = max(0, h - gt_h)
                scores = {
                    "detection": (hit_h, extra_h, miss_h),
                    "structure": (0, 0),
                    "extra_detail": 0,
                }
            table_part = (
                f"table blocks {nb} (tp {hit_t}/fp {extra_t}/fn {miss_t}; "
                f"page-unverified {unverified_t})"
                if gt_t > 0 else "tables n/a (no GT table)"
            )
            det_tp, det_fp, det_fn = scores["detection"]
            struct_ok, struct_bad = scores["structure"]
            heading_part = (
                f"heading blocks {h} (detect tp {det_tp}/fp {det_fp}/fn {det_fn}; "
                f"nesting {struct_ok}/{struct_ok + struct_bad}; extra-detail {scores['extra_detail']})"
                if gt_h > 0 else f"headings n/a (no scored GT heading; {h} blocks emitted)"
            )
            print(f"  {tool}= {table_part} | {heading_part}")
            if gt_t > 0:
                agg[tool]["t"][0] += hit_t
                agg[tool]["t"][1] += extra_t
                agg[tool]["t"][2] += miss_t
                agg[tool]["t_unverified"] += unverified_t
            if gt_h > 0:
                agg[tool]["h"][0] += hit_h
                agg[tool]["h"][1] += extra_h
                agg[tool]["h"][2] += miss_h
                agg[tool]["h_det"][0] += det_tp
                agg[tool]["h_det"][1] += det_fp
                agg[tool]["h_det"][2] += det_fn
                agg[tool]["h_struct"][0] += struct_ok
                agg[tool]["h_struct"][1] += struct_bad
                agg[tool]["h_detail"] += scores["extra_detail"]

    # Heading / table recognition P/R/F; table sequence matches with unknown pages are flagged.
    print("\n" + "=" * 72)
    print("Heading / table recognition P/R/F (legacy combined measure, kept for reference: headings require the relative level to agree; main titles scored; filename stand-in titles dropped; unsupported formats excluded; failed conversions counted as misses; page-unverified table pairs shown)")
    print("=" * 72)
    total_h = len(uniq) - len(skipped["h"])
    total_t = len(uniq) - len(skipped["t"])
    for tool in TOOLS:
        tp_h, fp_h, fn_h = agg[tool]["h"]
        tp_t, fp_t, fn_t = agg[tool]["t"]
        p_h, r_h, f_h = _prf(tp_h, fp_h, fn_h)
        p_t, r_t, f_t = _prf(tp_t, fp_t, fn_t)
        print(
            f"  {tool}: headings P={p_h:.2f}/R={r_h:.2f}/F1={f_h:.2f} "
            f"(tp {tp_h}/fp {fp_h}/fn {fn_h}, scored {coverage[tool]['h_files']}/{total_h} files) "
            f"| table blocks P={p_t:.2f}/R={r_t:.2f}/F1={f_t:.2f} "
            f"(tp {tp_t}/fp {fp_t}/fn {fn_t}, scored {coverage[tool]['t_files']}/{total_t} files; "
            f"page-unverified pairs={agg[tool]['t_unverified']})"
        )

    # Decoupled heading measures: detection ignores levels entirely, so one mis-levelled heading
    # cannot cascade; structure is judged only on the headings that were matched, by comparing the
    # nesting direction of consecutive pairs, which makes it invariant to a document-wide offset.
    print("\n" + "=" * 72)
    print("Heading detection vs structure (decoupled; detection ignores levels; structure compares the nesting direction of consecutive matched pairs; extra-detail = unmatched output headings nested under a matched one)")
    print("=" * 72)
    for tool in TOOLS:
        tp_d, fp_d, fn_d = agg[tool]["h_det"]
        ok_s, bad_s = agg[tool]["h_struct"]
        p_d, r_d, f_d = _prf(tp_d, fp_d, fn_d)
        acc = ok_s / (ok_s + bad_s) if ok_s + bad_s else 0.0
        print(
            f"  {tool}: detection P={p_d:.2f}/R={r_d:.2f}/F1={f_d:.2f} "
            f"(tp {tp_d}/fp {fp_d}/fn {fn_d}) | "
            f"nesting agreement={acc:.2f} ({ok_s}/{ok_s + bad_s} pairs) | "
            f"extra-detail headings={agg[tool]['h_detail']}"
        )
    print(f"\nScored files available: headings {total_h}/{len(uniq)}, tables {total_t}/{len(uniq)}")
    if skipped["h"]:
        print("  headings n/a: " + ", ".join(sorted(skipped["h"])))
    if skipped["t"]:
        print("  tables n/a: " + ", ".join(sorted(skipped["t"])))
    for tool in TOOLS:
        if coverage[tool]["failed"]:
            print(f"  {tool} failed after claiming support: " + ", ".join(sorted(coverage[tool]["failed"])))
        if coverage[tool]["outside"]:
            print(
                f"  {tool} converted undeclared formats (excluded from scoring): "
                + ", ".join(sorted(coverage[tool]["outside"]))
            )
    print("\nOutput saved to: " + str(run_dir))


if __name__ == "__main__":
    main()