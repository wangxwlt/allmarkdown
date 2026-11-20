#!/usr/bin/env python3
"""allmarkdown / markitdown / pandoc / anydoc 横向评测脚本。

在 examples/benchmark_samples/ 生成最小样例，连同 examples/ 下真实文件，
依次调用四款工具转换，输出格式支持度矩阵、质量维度对比与汇总评分。

用法:
  cd <项目根目录>
  .venv/bin/python examples/benchmark_tools.py
"""
import subprocess
import sys
import time
from pathlib import Path

EXAMPLES = Path(__file__).resolve().parent
SAMPLES_DIR = EXAMPLES / "benchmark_samples"
OUTPUT_DIR = EXAMPLES / "benchmark_output"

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

def _pipe_ok(md):
    # 竖线单元格：管道表转义 a\|b，或回退 HTML 表格 <td>a|b</td>，均视为正确
    return "a\\|b" in md or "<td>a|b</td>" in md


def _newline_ok(md):
    # 换行单元格：<br> 或 XHTML 的 <br/> / <br /> 均视为正确保留
    return any(s in md for s in ("<br>", "<br/>", "<br />"))


CHECKS = {
    "bench_docx": [
        ("标题一级 #", lambda md: "# 一级标题" in md),
        ("标题二级 ##", lambda md: "## 二级标题" in md),
        ("标题三级 ###", lambda md: "### 三级标题" in md),
        ("加粗 **", lambda md: "**加粗文本**" in md),
        ("斜体 *", lambda md: "*斜体文本*" in md),
        ("粗斜 ***", lambda md: "***粗斜文本***" in md),
        ("行内代码 `", lambda md: "`代码文本`" in md),
        ("超链接 URL 保留", lambda md: "[链接文字](https://example.com)" in md),
        ("表格竖线转义", _pipe_ok),
        ("表格换行 <br>", _newline_ok),
        ("合并单元格", lambda md: "合并" in md),
    ],
    "bench_pdf": [
        ("普通文本", lambda md: "Normal text" in md),
        ("粗体 **", lambda md: "**This is bold text**" in md),
        ("斜体 *", lambda md: "*This is italic text*" in md),
        ("粗斜 ***", lambda md: "***This is bold italic text***" in md),
    ],
    "bench_xlsx": [
        ("表头", lambda md: "名称" in md),
        ("竖线转义", _pipe_ok),
        ("换行 <br>", _newline_ok),
        ("多 sheet", lambda md: "第二表" in md),
        ("空单元格", lambda md: "仅左" in md),
    ],
    "bench_txt": [
        ("章标题推断 ##", lambda md: "## 第一章 总则" in md),
        ("条标题推断 ###", lambda md: "### 第一条 目的" in md),
        ("正文保留", lambda md: "正文内容" in md),
    ],
    "bench_xls": [
        ("表头", lambda md: "名称" in md),
        ("竖线转义", _pipe_ok),
        ("换行 <br>", _newline_ok),
    ],
}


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
    gen_docx(SAMPLES_DIR / "bench_docx.docx")
    gen_pdf(SAMPLES_DIR / "bench_pdf.pdf")
    gen_xlsx(SAMPLES_DIR / "bench_xlsx.xlsx")
    gen_txt(SAMPLES_DIR / "bench_txt.txt")
    gen_xls(SAMPLES_DIR / "bench_xls.xls")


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


def _save(tool, stem, md):
    outdir = OUTPUT_DIR / tool
    outdir.mkdir(parents=True, exist_ok=True)
    (outdir / f"{stem}.md").write_text(md, encoding="utf-8")


def _metrics(md):
    lines = md.splitlines()
    headings = sum(1 for ln in lines if ln.lstrip().startswith("#"))
    tables = sum(1 for ln in lines if ln.strip().startswith("|"))
    return len(md), headings, tables


def main():
    gen_all()

    samples = sorted(SAMPLES_DIR.glob("*"))
    real_files = sorted(
        list(EXAMPLES.glob("*.pdf"))
        + list(EXAMPLES.glob("*.docx"))
        + list(EXAMPLES.glob("*.txt"))
        + list(EXAMPLES.glob("*.xlsx"))
        + list(EXAMPLES.glob("*.xls"))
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
                _save(tool, stem, md)
            results[stem][tool] = {"ok": ok, "md": md, "err": err, "time": dt}

    # 格式支持度矩阵
    print("\n" + "=" * 72)
    print("格式支持度矩阵")
    print("=" * 72)
    header = "工具".ljust(12) + "".join(ext.ljust(8) for _, ext in FORMATS)
    print(header)
    for tool in TOOLS:
        row = tool.ljust(12)
        for stem, _ in FORMATS:
            r = results[stem][tool]
            cell = "✓" if r["ok"] else "✗"
            row += cell.ljust(8)
        print(row)

    # 质量维度对比
    for stem, _ in FORMATS:
        print("\n" + "=" * 72)
        print(f"质量对比：{stem}")
        print("=" * 72)
        if not CHECKS.get(stem):
            continue
        for name, fn in CHECKS[stem]:
            line = f"  {name}".ljust(18)
            for tool in TOOLS:
                r = results[stem][tool]
                if not r["ok"]:
                    line += f"  {tool}= -"
                else:
                    line += f"  {tool}= {'✓' if fn(r['md']) else '✗'}"
            print(line)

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
                n, h, tb = _metrics(r["md"])
                print(f"  {tool}= ✓ ({r['time']:.1f}s, {n} 字, {h} 标题, {tb} 表格行)")
            else:
                print(f"  {tool}= ✗ ({_short(r['err'])})")

    # 汇总评分
    print("\n" + "=" * 72)
    print("汇总评分")
    print("=" * 72)
    for tool in TOOLS:
        sup = sum(1 for stem, _ in FORMATS if results[stem][tool]["ok"])
        total = passed = 0
        for stem, _ in FORMATS:
            if results[stem][tool]["ok"]:
                for _, fn in CHECKS.get(stem, []):
                    total += 1
                    if fn(results[stem][tool]["md"]):
                        passed += 1
        print(f"  {tool}: 格式支持 {sup}/{len(FORMATS)}, 质量 {passed}/{total}")
    print("\n输出已保存到: " + str(OUTPUT_DIR))


if __name__ == "__main__":
    main()