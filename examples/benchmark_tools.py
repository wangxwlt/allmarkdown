#!/usr/bin/env python3
"""allmarkdown / markitdown / pandoc / anydoc 横向评测脚本。

在 examples/samples/synthetic/ 生成合成样例，连同 examples/samples/real/ 下真实文件，
依次调用四款工具转换，输出格式支持度矩阵、内容保真分组计数、运行时长与标题/表格识别 P/R/F。

用法:
  cd <项目根目录>
  .venv/bin/python examples/benchmark_tools.py
"""
import json
import re
import subprocess
import sys
import time
from pathlib import Path

EXAMPLES = Path(__file__).resolve().parent
SAMPLES_DIR = EXAMPLES / "samples" / "synthetic"
REAL_DIR = EXAMPLES / "samples" / "real"
OUTPUT_DIR = EXAMPLES / "benchmark_output"
GT_PATH = EXAMPLES / "benchmark_gt.json"

_VENV_BIN = Path(sys.prefix) / "bin"
MARKITDOWN_BIN = str(_VENV_BIN / "markitdown")
PANDOC_BIN = str(_VENV_BIN / "pandoc")
BENCH_PYTHON = sys.executable

TOOLS = ["allmarkdown", "markitdown", "pandoc", "anydoc"]

FORMATS = [
    ("bench_docx", "docx"),
    ("bench_pdf", "pdf"),
    ("bench_xlsx", "xlsx"),
    ("bench_txt", "txt"),
    ("bench_xls", "xls"),
]

# 老式二进制 .doc：不生成样本实测，仅按各工具实际能力静态标注支持状态。
DOC_SUPPORT = {
    "allmarkdown": False,
    "markitdown": False,
    "pandoc": False,
    "anydoc": True,
}

def _pipe_ok(md):
    # 竖线单元格：管道表转义 a\|b，或回退 HTML 表格 <td>a|b</td>，均视为正确
    return "a\\|b" in md or "<td>a|b</td>" in md


def _newline_ok(md):
    # 换行单元格：<br> 或 XHTML 的 <br/> / <br /> 均视为正确保留
    return any(s in md for s in ("<br>", "<br/>", "<br />"))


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

# 内容保真能力分组顺序，用于按组汇总通过/总项数
GROUP_ORDER = ["标题层级", "行内样式", "表格结构", "链接", "正文保底"]


# --------------------------------------------------------------------------
# 样例生成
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
        raise RuntimeError(f"生成 xls 失败: {err}")


def gen_all():
    SAMPLES_DIR.mkdir(parents=True, exist_ok=True)
    # 固定测试用例：文件已存在则复用，避免每次运行覆盖导致用例漂移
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
# 工具调用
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


RUNNERS = {
    "allmarkdown": run_allmarkdown,
    "markitdown": run_markitdown,
    "pandoc": run_pandoc,
    "anydoc": run_anydoc,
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
    """是否 Markdown 表头分隔行（| --- | --- |，可带 : 对齐符）。

    逐 cell 校验：每个非空单元格必须形如 --- / :--- / ---: / :---:。
    RFC 的 BNF 语法行含引号、ASCII 状态图的纯 |- 连线行中间夹空格，
    均无法通过逐 cell 匹配，从而只认真正的管道表格。
    """
    s = ln.strip()
    if not (s.startswith("|") and s.endswith("|")):
        return False
    cells = [c.strip() for c in s[1:-1].split("|") if c.strip()]
    return bool(cells) and all(_SEP_CELL.fullmatch(c) for c in cells)


def _table_blocks(md):
    """把连续的管道表行分组为表格区块。

    只有「连续行数>=2 且含表头分隔行 | --- |」才算一个区块：真正的
    Markdown 表格必有分隔行；RFC 等文本里的 BNF 语法 `|` 行（带缩进、
    无分隔行）不算表格，避免把代码块误检成表块。
    """
    blocks, cur = [], []
    for ln in md.splitlines():
        if ln.strip().startswith("|"):
            cur.append(ln)
        elif len(cur) >= 2 and any(_is_separator_row(c) for c in cur):
            blocks.append(cur)
            cur = []
        else:
            cur = []
    if len(cur) >= 2 and any(_is_separator_row(c) for c in cur):
        blocks.append(cur)
    return blocks


def _metrics(md):
    lines = md.splitlines()
    headings = sum(1 for ln in lines if ln.lstrip().startswith("#"))
    blocks = _table_blocks(md)
    table_blocks = len(blocks)
    table_rows = sum(len(b) for b in blocks)
    return len(md), headings, table_blocks, table_rows


def _prf(tp, fp, fn):
    """由累加的命中(tp)/多余(fp)/漏检(fn) 计算 precision/recall/f1。

    fp=多余（无中生有），fn=漏检（该有却没有）。分母为 0 时返回 0，
    避免无 GT 或零输出的场景除零。
    """
    p = tp / (tp + fp) if (tp + fp) else 0.0
    r = tp / (tp + fn) if (tp + fn) else 0.0
    f1 = 2 * p * r / (p + r) if (p + r) else 0.0
    return p, r, f1


def main():
    gen_all()

    # 每次运行生成时间戳子目录，保留历史结果方便对比
    run_dir = OUTPUT_DIR / time.strftime("%Y%m%d_%H%M%S")
    run_dir.mkdir(parents=True, exist_ok=True)

    samples = sorted(SAMPLES_DIR.glob("*"))
    real_files = sorted(
        list(REAL_DIR.glob("*.pdf"))
        + list(REAL_DIR.glob("*.docx"))
        + list(REAL_DIR.glob("*.txt"))
        + list(REAL_DIR.glob("*.xlsx"))
        + list(REAL_DIR.glob("*.xls"))
    )

    # 同 stem 文件（如 messy.docx/pdf/txt/xlsx）用文件名区分，避免结果与输出互相覆盖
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

    # 格式支持度矩阵（.doc 为静态标注，支持数含 .doc）
    print("\n" + "=" * 72)
    print("格式支持度矩阵（.doc 为静态标注，未生成样本实测）")
    print("=" * 72)
    header = (
        "工具".ljust(12)
        + "".join(ext.ljust(8) for _, ext in FORMATS)
        + "doc".ljust(8)
        + "支持数".ljust(8)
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

    # 内容保真（按能力分组计数）
    print("\n" + "=" * 72)
    print("内容保真（按能力分组，N/M=通过项数/可转换格式总项数）")
    print("=" * 72)
    for group in GROUP_ORDER:
        line = f"  {group}".ljust(10)
        for tool in TOOLS:
            total = passed = 0
            for stem, _ in FORMATS:
                r = results[stem][tool]
                if not r["ok"]:
                    continue
                for g, _, fn in CHECKS.get(stem, []):
                    if g != group:
                        continue
                    total += 1
                    if fn(r["md"]):
                        passed += 1
            line += f"  {tool}= {passed}/{total}"
        print(line)

    # 运行时长对比
    print("\n" + "=" * 72)
    print("运行时长对比（全部样本总耗时）")
    print("=" * 72)
    total_time = {tool: sum(results[stem][tool]["time"] for stem in results) for tool in TOOLS}
    print("  " + "  ".join(f"{tool}= {total_time[tool]:.1f}s" for tool in TOOLS))

    # 表格区块抽查（人工核对是否误检正文）
    print("\n" + "=" * 72)
    print("表格区块抽查（人工核对：每个区块首行，看是否误检正文）")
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
            print(f"{f.name} [{tool}] 共 {len(blocks)} 个表块")
            for b in blocks[:3]:
                print(f"    ▸ {b[0].strip()}"[:120])
            if len(blocks) > 3:
                print(f"    ... 其余 {len(blocks) - 3} 个略")

    # 真实样本
    print("\n" + "=" * 72)
    print("真实样本")
    print("=" * 72)
    for f in real_files:
        stem = uniq[f]
        print(f"{f.name}:")
        for tool in TOOLS:
            r = results[stem][tool]
            if r["ok"]:
                n, h, nb, tb = _metrics(r["md"])
                print(f"  {tool}= ✓ ({r['time']:.1f}s, {n} 字, {h} 标题, {nb} 表块/{tb} 表行)")
            else:
                print(f"  {tool}= ✗ ({_short(r['err'])})")

    # GroundTruth 对照
    gt = json.loads(GT_PATH.read_text(encoding="utf-8"))
    gt_files = gt["files"]

    print("\n" + "=" * 72)
    print("GroundTruth 对照（真值直接读原始文档得到，非工具输出）")
    print("=" * 72)
    print("格式支持 GT: 6 格式（含 .doc 静态标注）均应支持；内容保真 GT: 26 项均应通过（见上方各能力分组 N/M）。")
    print("表块/标题为数量级对照：命中=min(GT, 工具数)，漏检=max(0, GT-工具数)，多余=max(0, 工具数-GT)。")

    # P/R/F1 聚合：标题(h)与表块(t)分开累计 [tp, fp, fn]
    agg = {tool: {"h": [0, 0, 0], "t": [0, 0, 0]} for tool in TOOLS}

    for f in samples + real_files:
        stem = uniq[f]
        g = gt_files.get(stem)
        if g is None:
            continue
        gt_t, gt_h = g["tables"], g["headings"]
        print(f"\n{f.name}  (GT 表格={gt_t}, 标题={gt_h})")
        for tool in TOOLS:
            r = results[stem][tool]
            if not r["ok"]:
                print(f"  {tool}= ✗")
                continue
            n, h, nb, tb = _metrics(r["md"])
            hit_t = min(gt_t, nb)
            miss_t = max(0, gt_t - nb)
            extra_t = max(0, nb - gt_t)
            hit_h = min(gt_h, h)
            miss_h = max(0, gt_h - h)
            extra_h = max(0, h - gt_h)
            print(
                f"  {tool}= 表块 {nb} (命中 {hit_t}/漏检 {miss_t}/多余 {extra_t}) | "
                f"标题 {h} (命中 {hit_h}/漏检 {miss_h}/多余 {extra_h})"
            )
            agg[tool]["t"][0] += hit_t
            agg[tool]["t"][1] += extra_t
            agg[tool]["t"][2] += miss_t
            agg[tool]["h"][0] += hit_h
            agg[tool]["h"][1] += extra_h
            agg[tool]["h"][2] += miss_h

    # 标题识别 / 表格识别 P/R/F（命中=TP，多余=FP，漏检=FN）
    print("\n" + "=" * 72)
    print("标题识别 / 表格识别 P/R/F（命中=TP，多余=FP，漏检=FN）")
    print("=" * 72)
    for tool in TOOLS:
        tp_h, fp_h, fn_h = agg[tool]["h"]
        tp_t, fp_t, fn_t = agg[tool]["t"]
        p_h, r_h, f_h = _prf(tp_h, fp_h, fn_h)
        p_t, r_t, f_t = _prf(tp_t, fp_t, fn_t)
        print(
            f"  {tool}: 标题 P={p_h:.2f}/R={r_h:.2f}/F1={f_h:.2f} "
            f"| 表块 P={p_t:.2f}/R={r_t:.2f}/F1={f_t:.2f}"
        )
    print("\n输出已保存到: " + str(run_dir))


if __name__ == "__main__":
    main()