# allmarkdown Benchmark Report

> [中文版点击这里](benchmark.zh-CN.md)

> **Disclosure**: This report is written by the allmarkdown developers. The samples and checks relate to the project's optimization direction, so the results may be biased in favor of allmarkdown; please do not treat this as a neutral third-party evaluation. allmarkdown has no dedicated branch for any individual sample: heading recognition combines numbering patterns, context, and whatever layout/style cues the format provides, and PDF table recognition uses generic cues such as page ruling lines, text alignment, and cell geometry. Sample selection, ground-truth definition, and matching rules all affect every tool's score, so the numbers only describe this sample set under the current rules, not general capability on all documents. The evaluation script and ground truth are open; the synthetic samples can be regenerated, while the real originals other than `sample1.docx` and `sample_spreadsheet.xlsx` are not shipped with the repository and an exact rerun requires obtaining the same files (see 1.5).

## 1. Overview

### 1.1 Subject

This report evaluates allmarkdown, a document-to-Markdown tool, and compares it with markitdown, pandoc, anydoc, anymd, and docforge. Comparison results depend on tool versions, dependencies, arguments, and input files; this run's environment and the positioning of the six tools are described in "2. Test environment" and "3. Tools under test".

### 1.2 Purpose

Using fixed samples and a public scoring script, observe allmarkdown's behavior and known weaknesses in the document-to-Markdown scenario, and provide a reviewable snapshot of the project. The evaluation has four independent dimensions:

| Dimension | Measurement | Output |
| --- | --- | --- |
| Format support (gate capability) | Whether conversion succeeds | Support matrix + supported count |
| Content fidelity | Boolean checks on synthetic samples | Counts grouped by capability (denominator = assertions on formats marked supported in this evaluation) |
| Semantic recognition | Instance-by-instance comparison against ground truth | Heading detection P/R/F1, heading-structure nesting consistency, table P/R/F1 |
| Runtime | Input throughput (MB/s) over the files each tool converted | Throughput comparison |

### 1.3 Method

The evaluation uses a two-layer design of "synthetic sample checks + real sample comparison":

- **Synthetic samples** (9): content is precisely predictable, and boolean checks verify whether a feature is correctly reproduced.
- **Real samples** (17): heading and table recognition are compared against ground truth (GT). Headings are scored on two independent metrics — **detection** (precision P / recall R / F1, text and order only) and **structure** (nesting consistency, comparing only the up/down direction between adjacent headings); tables use P / R / F1. The meaning and design intent of both are in 5.3.

That gives 26 samples in total (9 synthetic + 17 real). Note that the content-fidelity dimension only applies to 5 of the synthetic samples (`bench_*`), because only those have deterministic, assertable output; the other 21 samples feed the semantic-recognition dimension.

### 1.4 Scripts and artifacts

- Evaluation script: [examples/benchmark_tools.py](../examples/benchmark_tools.py)
- Ground-truth file: [examples/benchmark_gt.json](../examples/benchmark_gt.json)
- Conversion artifacts: written to `examples/benchmark_output/<timestamp>/` on each run

### 1.5 How to reproduce

`sample1.docx` and `sample_spreadsheet.xlsx` are small enough to redistribute and are shipped with the repository. The other real evaluation documents are excluded by `.gitignore` (copyright and size). The evaluation script generates the synthetic samples; their inputs and checks can be rerun as-is. For the real samples, the ground truth and scores are tied to the specific originals, and exact reproduction requires obtaining the same files as the evaluation; similar documents found via the public sources below are not substitutes for the originals, and swapping them in yields a different set of results. Place the originals in `examples/samples/real/`:

| Sample | How to obtain |
| --- | --- |
| EU_MDD_93_42_EEC_Medical_Device_Directive.pdf | EU legislation; search "93/42/EEC" on EUR-Lex |
| GDPR_2016_679.pdf | EU legislation; search "2016/679" on EUR-Lex |
| gov_nist_digital_identity.pdf | NIST publication; search "SP 800-63-3" on the NIST website |
| paper_attention / paper_bert / resnet / gan | Academic papers; search by title on arXiv (arxiv.org) |
| autogen_paper.docx | Academic paper (arXiv) |
| rfc2616 / rfc791 / rfc793.txt | IETF standards; download from rfc-editor.org |
| 医疗器械经营监督管理办法 / 医疗器械经营质量管理规范 | National Medical Products Administration (NMPA) website |
| 政府工作报告2026.txt | Chinese government website (gov.cn) |
| 中芯国际集成电路制造有限公司2026 年第三季度报告.pdf | Listed-company quarterly report; download from cninfo (cninfo.com.cn) |

The table lists only documents you need to obtain yourself; `sample1.docx` and `sample_spreadsheet.xlsx` are already in the repository.

> **anymd is an optional comparison target**: it has no Python package. The evaluation script locates its executable via the `ANYMD_BIN` environment variable (or `shutil.which("anymd")`); when it cannot be located, the tool is automatically removed from `TOOLS` and the rest still evaluate normally. Reproducing results that include anymd therefore requires the anymd binary first.

> **docforge is also an optional comparison target**: located via `DOCFORGE_BIN` (or `shutil.which("docforge")`); when absent it is removed automatically. docforge 0.1.0 declares `pymupdf>=1.24` with no upper bound, and 1.28.2 throws `FzErrorArgument: Invalid bandwriter header dimensions` on some PDFs; earlier runs of this report pinned **PyMuPDF 1.24.11** so that files such as `report-plz` and `cjk-jp-stat-elderly` (AgentDocBench samples) do not fail outright. This run's docforge used PyMuPDF 1.28.2 (injected via `PYTHONPATH`) and converted all 25 files with per-file results identical to the 1.24.11-pinned run on this sample set.

## 2. Test environment

| Item | Version |
| --- | --- |
| allmarkdown | 0.0.4 |
| markitdown | 0.1.9 |
| pandoc | 3.14 |
| anydoc (firecrawl-anydoc) | 0.2.5 |
| anymd | 8.5.19 (Rust prebuilt CLI, not a Python package; wired in via the `ANYMD_BIN` environment variable) |
| docforge | 0.1.0 (this run uses PyMuPDF 1.28.2; earlier runs pinned 1.24.11; wired in via the `DOCFORGE_BIN` environment variable) |
| Python | 3.12.3 (macOS) |

## 3. Tools under test

| Tool | Positioning |
| --- | --- |
| allmarkdown | The subject of this project, with semantic heading-level inference; this evaluation's samples are mainly Chinese regulations and standards |
| markitdown | Microsoft open source, focused on text/table extraction |
| pandoc | General-purpose document converter with broad format coverage |
| anydoc | Document parsing for the crawler ecosystem; its project description includes OCR fallback and legacy `.doc` support. This report does not separately evaluate the recognition quality of either capability, and `.doc` is not tested at all |
| anymd | A Rust prebuilt conversion CLI; run with `--images none` to suppress image-reference output, so image paths do not inflate character counts and wall time |
| docforge | A layout-analysis engine aimed at Chinese official documents and regulations, with native block streams, heading trees, and table structure, and declared pdf support (scanned pages require a separate PaddleOCR install); wired in via `convert -o out.md --format md`, and its plain Markdown output is normalized into blocks by `markdown_to_blocks` before entering the same metrics |

## 4. Test cases

### 4.1 Synthetic samples (9)

Located in `examples/samples/synthetic/`, generated by [examples/benchmark_tools.py](../examples/benchmark_tools.py) and [examples/gen_messy_samples.py](../examples/gen_messy_samples.py).

| Sample | Format | Covered test points |
| --- | --- | --- |
| bench_docx.docx | docx | Three heading levels, bold/italic/bold-italic/inline code, hyperlinks, two tables (pipe escaping, line breaks, merged cells) |
| bench_pdf.pdf | pdf | Plain text, bold/italic/bold-italic (using hebo/heit/hebi fonts respectively) |
| bench_xlsx.xlsx | xlsx | Header, pipe escaping, line breaks, multiple sheets, empty cells |
| bench_txt.txt | txt | Chapter heading inference, article heading inference, body preservation |
| bench_xls.xls | xls | Header, pipe escaping, line breaks |
| messy.docx | docx | Manually numbered headings without Heading style, auto-numbering/bullet lists, nested tables, special characters |
| messy.pdf | pdf | Two columns, Chinese headings, mixed numbering (`1)` / `（一）` / `第1节`), different headers per page |
| messy.xlsx | xlsx | Merged cells, formulas, leading zeros, pipe/line breaks, very long text |
| messy.txt | txt | Paragraphs without blank lines, indentation, mixed numbering |

The `bench_*` samples are used for content-fidelity boolean checks (26 assertions in total); the `messy_*` samples are corner cases, mainly used for boundary coverage of semantic recognition.

### 4.2 Real samples (17)

Located in `examples/samples/real/`, covering four categories of real documents: PDF / docx / txt / xlsx:

| Sample | Format | Category |
| --- | --- | --- |
| EU_MDD_93_42_EEC_Medical_Device_Directive | pdf | EU legislation |
| GDPR_2016_679 | pdf | EU legislation |
| 医疗器械经营监督管理办法 | pdf | Chinese regulation |
| 医疗器械经营质量管理规范 | docx | Chinese regulation |
| 政府工作报告2026 | txt | Chinese report |
| rfc2616 / rfc791 / rfc793 | txt | Technical specification |
| paper_attention / paper_bert / resnet / gan / autogen_paper | pdf / docx | Academic papers |
| gov_nist_digital_identity | pdf | Technical standard |
| sample1 | docx | Mixed-content document |
| sample_spreadsheet | xlsx | Spreadsheet document |
| 中芯国际集成电路制造有限公司2026 年第三季度报告 | pdf | Listed-company quarterly report |

Total sample count: 9 synthetic + 17 real = 26.

## 5. Results

### 5.1 Format support (gate capability)

**Test point**: verify which formats each tool can successfully convert. Convert each of the 6 formats one by one; success counts as support. The legacy binary `.doc` is not tested with a generated sample; its support status is statically annotated based on each tool's actual capability (allmarkdown, markitdown, pandoc, and anymd do not support it; anydoc does).

**Results**:

| Tool | docx | pdf | xlsx | txt | xls | doc | Supported | Converted this run |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| allmarkdown | ✓ | ✓ | ✓ | ✓ | ✓ | ✗ | 5/6 | 26/26 |
| markitdown | ✓ | ✓ | ✓ | ✓ | ✓ | ✗ | 5/6 | 26/26 |
| pandoc | ✓ | ✗ | ✓ | ✓ | ✗ | ✗ | 3/6 | 14/26 |
| anydoc | ✓ | ✓ | ✓ | ✗ | ✓ | ✓ | 5/6 | 19/26 |
| anymd | ✓ | ✓ | ✓ | ✓ | ✓ | ✗ | 5/6 | 26/26 |
| docforge | ✓ | ✓ | ✓ | ✓ | ✗ | ✗ | 4/6 | 25/26 |

> ✓ = convertible in this run; ✗ = unsupported in this run or conversion failed. The `.doc` column is a static annotation and was not tested with a sample; this table shows the format range available to this evaluation, not a certification of each tool's full format capability.
>
> "Converted this run" is the number of the 26 samples that actually converted successfully, and distinguishes "declared support" from "actually ran through this time": pandoc's 12 failures are the 11 PDFs plus `bench_xls.xls`; of anydoc's 7 failures, 6 are txt (which this evaluation does not count for it) and 1 is `messy.pdf` crashing during conversion. This number is also part of the denominators in 5.2 and 5.3 — a file declared supported but failing does not drop out of the denominator because of that. docforge is the only exception: 14 of its 25 converted files fall outside its declared scope and do not enter the denominator (see below).

> **docforge's ✓ means something different from the other tools.** It has no format dispatch — `docforge convert` hands the input straight to PyMuPDF, so docx/xlsx/txt can also "convert successfully" — but the output is respectively a plain-text fallback (docx/txt produce zero headings and lose all inline styling) and a **0-byte empty file** (xlsx). docforge itself declares only pdf support, so this evaluation records those three formats as "out-of-declared-scope success": the output is kept, but it contributes no GT items and does not enter the 5.2 / 5.3 denominators. Its actual scored format in 5.2 / 5.3 is pdf only. This also explains the gap between 25/26 in 5.1 and `scored files 10/25` in 5.3 — the difference is not failure but exclusion by rule.

**This table is not just documentation — it is the operational definition used downstream.** The same per-tool extension list (`SUPPORTED_EXTS` in the evaluation script) decides which files enter the denominators of 5.2 and 5.3: a format marked ✗ here contributes no assertions and no GT items to that tool; a format marked ✓ that still fails at runtime does contribute and is scored as a miss; a format marked ✓ but outside the tool's declared scope keeps its output but is not scored. Section 5.1 therefore defines the capability boundary; sections 5.2 and 5.3 measure quality only inside that boundary.

### 5.2 Content fidelity

**Test point**: verify that the specified content appears in the conversion output. 26 boolean assertions across 5 capability groups are applied to 5 synthetic samples (bench_docx.docx, bench_pdf.pdf, bench_xlsx.xlsx, bench_txt.txt, bench_xls.xls). One assertion is one boolean check (e.g. "does the output contain `## 二级标题`"), so the unit is assertions, not files. It is not a byte-for-byte or cell-for-cell fidelity rate for the whole document, and it cannot prove that unchecked content in the samples was preserved. The assertions and their samples:

| Capability group | Assertion | Test sample |
| --- | --- | --- |
| Heading levels (5 assertions) | Heading level 1 `#`, level 2 `##`, level 3 `###` | bench_docx.docx |
| | Chapter heading inference `##`, article heading inference `###` | bench_txt.txt |
| Inline styles (7 assertions) | Bold `**`, italic `*`, bold-italic `***`, inline code `` ` `` | bench_docx.docx |
| | Bold `**`, italic `*`, bold-italic `***` | bench_pdf.pdf |
| Table structure (11 assertions) | Table pipe escaping, table line break `<br>`, merged cells | bench_docx.docx |
| | Header, pipe escaping, line break `<br>`, multiple sheets, empty cells | bench_xlsx.xlsx |
| | Header, pipe escaping, line break `<br>` | bench_xls.xls |
| Links (1 assertion) | Hyperlink URL preservation | bench_docx.docx |
| Body fallback (2 assertions) | Plain text | bench_pdf.pdf |
| | Body preservation | bench_txt.txt |

> **The denominator is the assertion count on formats marked supported in this evaluation, so it differs between tools.** An unsupported format contributes no assertions at all; a format marked supported that fails to convert still contributes its assertions and simply fails them. This is why pandoc shows `3/4` for inline styles (it has no PDF reader, so the 3 PDF assertions are not in its denominator) and anydoc shows `3/3` for heading levels (this evaluation does not count txt, so the 2 txt assertions are excluded). The denominator therefore measures "how well the tool does inside the format range defined by this evaluation", not the full assertion suite.

**Results** (N/M = passed assertions / assertions on supported formats):

| Capability group | allmarkdown | markitdown | pandoc | anydoc | anymd | docforge |
| --- | --- | --- | --- | --- | --- | --- |
| Heading levels | **5/5** | 3/5 | 3/5 | 3/3 | 3/5 | 0/0 |
| Inline styles | **7/7** | 3/7 | 3/4 | 3/7 | 3/7 | 0/3 |
| Table structure | **11/11** | 5/11 | 7/8 | 9/11 | 9/11 | 0/0 |
| Links | 1/1 | 1/1 | 1/1 | 1/1 | 1/1 | 0/0 |
| Body fallback | 2/2 | 2/2 | 1/1 | 1/1 | 2/2 | 1/1 |
| **Total** | **26/26** | 14/26 | 15/19 | 17/23 | 18/26 | 1/4 |

**Where each tool loses points** (the same assertion can fail on different tools for dialect reasons):

| Tool | Failing assertions |
| --- | --- |
| markitdown | Inline code; docx table pipe escaping and line breaks; xlsx/xls pipe escaping and line breaks; txt chapter/article heading inference; all three PDF inline styles |
| pandoc | Inline code; xlsx table line breaks |
| anydoc | Inline code; xlsx/xls table line breaks; all three PDF inline styles |
| anymd | Inline code; xlsx/xls table line breaks; all three PDF inline styles; txt chapter/article heading inference |
| docforge | Only PDF's 4 assertions are in its denominator, and all 3 PDF inline-style assertions fail |

> Inline-style assertions are **normalized for equivalence** before comparison: `*x*` and `_x_`, `**x**` and `__x__`, `***x***` and `___x___` are semantically equivalent in CommonMark, so they are all folded to the asterisk form before asserting. This only removes dialect differences and does not lower the bar: line breaks (`<br>`), table pipe escaping, and heading levels remain strict literal assertions. anymd uses underscore emphasis on docx, so after normalization its bold/italic/bold-italic assertions pass, giving `3/7` rather than `1/7`.

> **docforge's `0/0` and `1/4` must be read separately.** Of the 5 `bench_*` check samples, only `bench_pdf.pdf` is within its declared format, so it inherits only PDF's 4 assertions (3 inline styles + 1 body fallback); `0/0` means "this capability group has no assertion within its declared format", not "all wrong" and not a perfect score. `1/4` really means "1 of 4 passed on PDF", not a 25% overall fidelity rate. The three PDF inline-style assertions all fail because PyMuPDF's plain-text extraction carries no font attributes, so bold/italic leave no mark in the output.

### 5.3 Semantic recognition (headings and tables)

**Test point**: use all 26 samples (9 synthetic + 17 real) for an instance-based comparison, evaluating how accurately each tool recognizes headings and tables.

**Ground truth (GT) source**: taken directly from the original documents themselves (e.g., document table of contents, heading styles, native table structure), not from any tool's conversion output, to keep the comparison fair. The rules are:

- **Headings**: entries in a document's table of contents are treated as heading ground truth; for PDF/docx without a TOC, headings are determined by large-font or heading-style standalone lines; numbered clause headings inside annexes (ANNEX/APPENDIX), at section/clause/sub-clause level, are counted consistent with the system's parsing scope; for txt, headings are determined by numbered lines at paragraph start. **The main title is recorded as-is**: when the document has a main title, it is counted as level 1 in `headings` and its text is also written into `main_title`; when the document has no main title, `main_title` is `null` and the top-level body headings start at level 1 directly (no file-name placeholder). xlsx/xls sheet names sit below the main title (level 2 when a main title exists, level 1 otherwise). The Title in PDF metadata is not counted as a heading.
- **Tables**: xlsx/xls are counted by sheets that contain table data; docx by native tables; pdf by the visual table regions in the original, excluding header/footer decorative lines. The evaluation only checks whether an original table corresponds to an output table block; it does not compare row/column counts, cell content, or formatting fidelity. A table block is counted once per logical table: a continuation on the next page is counted at its starting page, and several sections inside one framed table (e.g. the NIST Warning Notice's Withdrawn / Superseding / Additional Information bands) still count as one block.

> **Ground-truth rule change this run**: 16 of the 26 samples record a real main title, and 10 (`bench_docx`, `bench_pdf`, `bench_txt`, `bench_xls`, `bench_xlsx`, the four `messy_*` formats, `sample_spreadsheet`) are recorded as `main_title: null`. The previous approach used a file-name placeholder title, which distorted the fact of "does a main title exist" and shifted the level of every body heading by one. The ground truth now describes only the document's real structure.

**Scoring** (instance matching, not count matching).

Headings are split into **two independent metrics**, because "finding which lines are headings" and "giving the correct nesting level" are two abilities that can be completely unrelated: a tool may find headings very completely but get every level wrong, or judge levels very accurately but produce no headings at all on many files. Multiplying them into one number hides both strengths, and lets a single wrong heading spread its penalty across the whole document.

**Main-title handling (symmetric on both sides)**:

- **Ground-truth side**: when `main_title` is non-empty, the first heading (level 1) is the main title; it is removed from body comparison and scored separately. When `main_title` is `null`, all body headings are compared and the top level is level 1.
- **Output side**: the decision order is "main-title hit" before "file-name placeholder". If the GT has a real main title and the output's first heading matches its text, it counts as 1 main-title tp and is removed from body comparison — this also protects the case where the real main title happens to equal the file name from being wrongly discarded. Otherwise, if the output's first heading matches the file name, it is judged a "file-name placeholder" and discarded: a tool that found no in-document heading must not score by echoing the file name. This decision follows the GT declaration exactly, with no per-tool special cases.

**Metric A: heading detection (primary)**

- **Meaning**: whether the required GT headings are output as headings by the tool. Matching looks only at **text and document order** (one-to-one pairing by longest common subsequence), completely ignoring level.
- **Purpose**: decouple "found" from "ordered correctly". If level is bound into matching, one wrong level shifts the whole document's headings relative to GT, turning correct headings into misses and the output into extras at the same time — one wrong heading penalized twice or more, and the score reflects luck rather than ability.
- **Nature**: "whole-document shift is free" by construction — outputting the body as `#` or `##` does not affect the score, because level is not part of matching. Hit tp = matched pairs; fp = output headings with no GT counterpart; fn = GT headings with no output counterpart. Main-title hits/misses fold into the same tp/fp/fn per the rules above.

**Metric B: heading structure (nesting consistency)**

- **Meaning**: on the **matched** heading pairs, compare adjacent pairs' "level direction" against GT (up / down / flat), reporting consistency as `consistent pairs / total adjacent pairs`.
- **Purpose**: level is an independent ability and must be measured separately, otherwise the "detection" metric would hide it. Only direction signs are compared, so whole-document shift is still free; real structural errors (writing a level that should go down as flat, flattening something that should nest) are caught.
- **Nature**: **bounded penalty**. Each comparison involves only two headings, so one wrong level affects at most two adjacent comparisons and cannot cascade; the denominator is the number of matched pairs, so it does not double-penalize the misses already counted in Metric A. This metric uses no P/R/F because it is computed only over matched headings and has no "miss" concept.

**Metric C: extra-detail**

- **Meaning**: among unmatched output headings, the count of those whose level is higher than the previous matched heading (i.e. nested under some matched section).
- **Purpose**: distinguish "low precision because it cuts finer" from "low precision because it treats body text as headings". A tool that promotes fine-grained items the GT does not list separately (e.g. "第1条", "3.1 小节") is richer, not wrong; but it must not earn precision for free, so this is counted separately and left for the reader to judge. The remaining extra headings (not nested under any matched section) are the real false positives.

**Legacy merged metric (kept for comparison)**

- **Meaning**: the previous approach, which required relative-level agreement (levels normalized first, minimum becomes 1) before pairing, with the main title folded into tp/fp/fn.
- **Purpose**: keep historical scores comparable and show directly where the old and new metrics differ. Its flaw is exactly what A/B solve: using the global minimum level as the baseline, any single anomalously low-level heading (e.g. an end-of-document figure caption output as `#`) drags the whole document's baseline with it, producing swaths of false misses and false positives.

**Tables**

- Table blocks are matched 1:1 preserving order; when both sides carry a page number they must be within ±1 page, and when pages are unknown the match falls back to order and is flagged as *page-unverified*.

**P/R/F definition** (used for Metric A and tables): Precision P = `tp / (tp + fp)`, Recall R = `tp / (tp + fn)`, F1 = `2·P·R / (P + R)`.

**Why there is no single composite score**: multiplying or weighting detection F1 with nesting consistency would again fold two abilities into one number, recreating the very problem this run set out to fix. This report chooses to present the two dimensions side by side, at the cost of not being able to rank with a single number — a deliberate trade-off.

**Coverage rule — the denominators differ by tool, and this is stated explicitly**:

- **Unsupported format** (the tool has no reader for it at all, e.g. pandoc has no PDF or `.xls` reader, anydoc has no txt reader): the file is excluded from that tool's denominator entirely. This is a capability boundary already measured by 5.1, so it is not charged twice as a miss.
- **Format marked supported in this evaluation but failed to convert** (e.g. anydoc crashing on `messy.pdf`): every GT item in that file is counted as a miss. This keeps scores from being inflated by skipping hard files.
- **Converted successfully but outside the tool's declared scope** (docforge only: it hands docx/xlsx/txt straight to PyMuPDF, "succeeding" but silently downgrading): the file is not scored and its GT items do not enter the denominator. A zero exit code does not equal the ability to parse that format, otherwise a tool that only extracts plain text could get the same treatment as a real layout parser just by "opening successfully". The output is still kept in the output directory for manual review.
- Each result row therefore reports `scored N/M files`, so a reader can see how much of the suite the number covers. Concretely, pandoc's table score covers only 7 of the 15 table-scored files (it cannot open any PDF), while allmarkdown, anydoc, and anymd cover 15/15; docforge covers only 7/15 under the rule above.

**Results — Metric A: heading detection P/R/F** (scored files = files with scored GT that the tool's format support covers):

| Tool | tp | fp | fn | Precision P | Recall R | F1 | Scored files |
| --- | --- | --- | --- | --- | --- | --- | --- |
| **allmarkdown** | **842** | **29** | **29** | **0.97** | **0.97** | **0.97** | 25/25 |
| anymd | 205 | 195 | 666 | 0.513 | 0.235 | 0.323 | 25/25 |
| anydoc | 132 | 908 | 412 | 0.127 | 0.243 | 0.167 | 19/25 |
| pandoc | 27 | 0 | 342 | 1.000 | 0.073 | 0.136 | 14/25 |
| docforge | 32 | 395 | 469 | 0.075 | 0.064 | 0.069 | 10/25 |
| markitdown | 28 | 0 | 843 | 1.000 | 0.032 | 0.062 | 25/25 |

**Results — Metric B: heading structure (nesting consistency) and extra-detail**:

| Tool | Nesting consistency | Consistent/adjacent pairs | Extra-detail | Legacy merged F1 (reference) |
| --- | --- | --- | --- | --- |
| **allmarkdown** | **1.00** | 805/805 | 8 | 0.97 |
| anymd | 0.98 | 179/183 | 143 | 0.135 |
| pandoc | 1.00 | 21/21 | 0 | 0.131 |
| markitdown | 1.00 | 21/21 | 0 | 0.060 |
| anydoc | 0.85 | 97/114 | 153 | 0.061 |
| docforge | 0.80 | 20/25 | 7 | 0.030 |

> **How to read these two tables**: detection F1 measures "are headings found completely, without fabricating them", and nesting consistency measures "are the levels of the found headings ordered correctly"; the two do not substitute for each other. The legacy merged F1 column is historical reference only — it binds level into matching, so it distorts both "level-accurate but low-recall" and "high-recall but level-wrong" tools.

> **pandoc / markitdown's 1.00 nesting consistency is not evidence of level ability**: they are computed on only 21 adjacent heading pairs (almost all from docx/xlsx/txt samples), and they produce no headings at all on PDF. The sample is too small to conclude anything beyond "no level mistakes among the few headings they produce".

> **anymd's 0.98 is already close to allmarkdown's 1.00**: anymd's real weakness is recall (0.235, producing no headings on many PDF/txt files), not level. anydoc's 0.85, by contrast, is a real level error (17 of 114 adjacent pairs have direction opposite to GT) — this is what distinguishes it from anymd.

> **The extra-detail column explains the different nature of "low precision"**: 143 of anymd's 195 extra headings are nested under a matched section (finer granularity); after removing them, its real structural false positives are about 52. Of anydoc's 908 extra headings, only 153 are finer granularity; the other 755 are chopped body text not nested under any matched section. The same "low precision" can mean a granularity difference or a real false-detection problem.

> **docforge's heading behavior is "produce nothing, or chop the body text"**: across its 10 scored files it hits only 32 headings yet emits 395 false positives, and the false positives are highly concentrated — `EU_MDD` alone outputs 338 heading blocks (2 hits, 336 false positives), and `GDPR` outputs only 2 blocks, both false positives. It is equally ineffective on Chinese regulations: `医疗器械经营监督管理办法` has 80 GT headings, of which it hits 1, with 6 false positives and 79 misses. Its only respectable result is `resnet` (18 tp / 9 fp / 0 fn), an English paper with clear layout levels. This also shows that its "Chinese official documents" positioning cannot be directly exchanged for score. Its nesting consistency is computed on only 25 adjacent pairs (`resnet` alone accounts for 16), so it shares the small-sample caveat with pandoc / markitdown.

**Results — table recognition P/R/F**:

| Tool | tp | fp | fn | Precision P | Recall R | F1 | Scored files | Page-unverified pairs |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| **allmarkdown** | **67** | **5** | **6** | 0.93 | 0.92 | **0.92** | 15/15 | 61 |
| pandoc | 14 | 0 | 2 | **1.000** | 0.875 | 0.933 | **7/15** | 9 |
| anydoc | 58 | 66 | 15 | 0.468 | 0.795 | 0.589 | 15/15 | 52 |
| anymd | 71 | 84 | 2 | 0.458 | 0.973 | 0.623 | 15/15 | 66 |
| docforge | 51 | 43 | 5 | 0.543 | 0.911 | 0.680 | 7/15 | 51 |
| markitdown | 71 | 442 | 2 | 0.138 | 0.973 | 0.242 | 15/15 | 65 |

> **`Page-unverified pairs`** counts matched table pairs where at least one side has no page number, so the pair was aligned by sequence order only. These pairs count as TP by sequence position, but the page correspondence is unverified and should not be read as passing the page-tolerance check. In this run most PDF output has no usable page numbers, and only the spreadsheet samples can verify sheet index — so the ±1 page rule rarely binds. The per-sample counts are printed by the evaluation script.

> **Read pandoc's table row with care**: its P=1.000 / F1=0.933 is computed on only 7 of the 15 table-scored files. It has no PDF reader, so 57 of the 73 GT table blocks (56 of them on the 7 PDF files it cannot open, plus `bench_xls.xls`) never enter its denominator. Against the same 15 files, allmarkdown, anydoc, and anymd score 0.92 / 0.589 / 0.623 respectively, so allmarkdown has the highest table F1 among tools that attempt the full set in this evaluation set.

> **docforge's tables are "high recall, mid precision", scored on only 7 PDFs**: tp 51 / fp 43 / fn 5, recall 0.911 slightly below anymd's 0.973, precision 0.543 higher than anymd's 0.458. Its false positives concentrate in `gov_nist` (9 tp / 39 fp), while real-layout tables do well — `resnet` 13/0/1, `中芯` 18/4/0, `paper_bert` 5/0/3 (it misses `EU_MDD`'s amendments table). In other words, on the one format it actually declares, its table-structure recognition is genuinely usable; but 7/15 coverage means this 0.680 cannot be ranked alongside allmarkdown's 0.92 (15/15).

> **anymd and markitdown share a 0.973 table recall but for different reasons**: both slice body/image regions into many table blocks (fp 84 / 442), with anymd's extra table blocks about 1/5 of markitdown's. anydoc's table coverage is complete (15/15), at the cost of 15 misses (mainly resnet's 8 and 中芯's 4) and 66 extra blocks (33 of them on `EU_MDD`'s amendments table alone).

**Results — per-sample detail (headings)**: each cell is `detection tp/fp/fn`, with `nesting consistent/adjacent pairs` in parentheses; `extra` is that sample's extra-detail count. `n/a` = no scored GT headings in that sample; `✗` = format not supported; `fail` = supported but conversion failed, all GT counted as misses; `ext` = converted successfully but outside docforge's declared scope, not scored under the coverage rule.

| Sample (format) | Scored GT headings | allmarkdown | markitdown | pandoc | anydoc | anymd | docforge |
| --- | --- | --- | --- | --- | --- | --- | --- |
| bench_docx (docx) | 3 | 3/0/0 (2/2) | 3/0/0 (2/2) | 3/0/0 (2/2) | 3/0/0 (2/2) | 3/0/0 (2/2) | ext |
| bench_pdf (pdf) | 0 | n/a | n/a | ✗ | n/a | n/a | n/a |
| bench_txt (txt) | 4 | 4/0/0 (3/3) | 0/0/4 (0/0) | 0/0/4 (0/0) | ✗ | 0/0/4 (0/0) | ext |
| bench_xls (xls) | 1 | 1/0/0 (0/0) | 1/0/0 (0/0) | ✗ | 0/0/1 (0/0) | 1/0/0 (0/0) | ✗ |
| bench_xlsx (xlsx) | 2 | 2/0/0 (1/1) | 2/0/0 (1/1) | 2/0/0 (1/1) | 2/0/0 (1/1) | 2/0/0 (1/1) | ext |
| messy.docx (docx) | 2 | 2/0/0 (1/1) | 0/0/2 (0/0) | 0/0/2 (0/0) | 0/0/2 (0/0) | 0/0/2 (0/0) | ext |
| messy.pdf (pdf) | 6 | 6/0/0 (5/5) | 0/0/6 (0/0) | ✗ | fail | 0/0/6 (0/0) | 6/0/0 (4/5) |
| messy.txt (txt) | 2 | 2/0/0 (1/1) | 0/0/2 (0/0) | 0/0/2 (0/0) | ✗ | 0/0/2 (0/0) | ext |
| messy.xlsx (xlsx) | 1 | 1/0/0 (0/0) | 1/0/0 (0/0) | 1/0/0 (0/0) | 0/0/1 (0/0) | 1/0/0 (0/0) | ext |
| EU_MDD (pdf) | 123 | 117/6/6 (116/116, extra 5) | 0/0/123 (0/0) | ✗ | 2/276/121 (1/1) | 51/15/72 (47/50) | 2/336/121 (1/1) |
| GDPR_2016_679 (pdf) | 126 | 124/1/2 (123/123) | 0/0/126 (0/0) | ✗ | 0/241/126 (0/0) | 0/4/126 (0/0) | 0/2/126 (0/0) |
| autogen_paper (docx) | 4 | 4/0/0 (2/2) | 3/0/1 (2/2) | 3/0/1 (2/2) | 4/0/0 (2/2) | 4/0/0 (2/2) | ext |
| gan (pdf) | 13 | 13/3/0 (11/11) | 0/0/13 (0/0) | ✗ | 12/9/1 (8/10, extra 5) | 13/2/0 (11/11) | 2/10/11 (1/1) |
| gov_nist_digital_identity (pdf) | 49 | 48/1/1 (46/46) | 0/0/49 (0/0) | ✗ | 11/191/38 (8/10, extra 2) | 41/15/8 (40/40) | 0/7/49 (0/0) |
| paper_attention (pdf) | 27 | 27/0/0 (25/25) | 0/0/27 (0/0) | ✗ | 25/14/2 (22/24) | 25/1/2 (23/23) | 3/9/24 (2/2) |
| paper_bert (pdf) | 33 | 32/1/1 (30/30) | 0/0/33 (0/0) | ✗ | 28/14/5 (15/26) | 22/1/11 (19/20) | 0/14/33 (0/0) |
| resnet (pdf) | 18 | 14/1/4 (12/12) | 0/0/18 (0/0) | ✗ | 17/6/1 (15/15, extra 3) | 14/1/4 (12/12) | 18/9/0 (12/16, extra 7) |
| rfc2616 (txt) | 252 | 251/15/1 (250/250, extra 3) | 0/0/252 (0/0) | 0/0/252 (0/0) | ✗ | 0/0/252 (0/0) | ext |
| rfc791 (txt) | 20 | 20/0/0 (18/18) | 0/0/20 (0/0) | 0/0/20 (0/0) | ✗ | 0/0/20 (0/0) | ext |
| rfc793 (txt) | 31 | 30/0/1 (28/28) | 0/0/31 (0/0) | 0/0/31 (0/0) | ✗ | 0/0/31 (0/0) | ext |
| sample1 (docx) | 17 | 17/0/0 (15/15) | 16/0/1 (15/15) | 16/0/1 (15/15) | 17/0/0 (15/15) | 17/0/0 (15/15) | ext |
| sample_spreadsheet (xlsx) | 2 | 2/0/0 (1/1) | 2/0/0 (1/1) | 2/0/0 (1/1) | 2/0/0 (1/1) | 1/0/1 (0/0) | ext |
| 中芯国际2026Q3 (pdf) | 26 | 14/0/12 (12/12) | 0/0/26 (0/0) | ✗ | 0/2/26 (0/0) | 0/1/26 (0/0) | 0/2/26 (0/0) |
| 医疗器械经营监督管理办法 (pdf) | 80 | 80/0/0 (78/78) | 0/0/80 (0/0) | ✗ | 0/0/80 (0/0) | 1/0/79 (0/0) | 1/6/79 (0/0) |
| 医疗器械经营质量管理规范 (docx) | 11 | 11/0/0 (9/9) | 0/0/11 (0/0) | 0/0/11 (0/0) | 9/155/2 (7/7, extra 143) | 9/155/2 (7/7, extra 143) | ext |
| 政府工作报告2026 (txt) | 18 | 17/1/1 (16/16) | 0/0/18 (0/0) | 0/0/18 (0/0) | ✗ | 0/0/18 (0/0) | ext |

> In the table, `—` means the sample produced no comparable adjacent heading pairs (mostly 0 or 1 matched headings), so it does not enter the nesting-consistency denominator. The scored GT heading count includes the main title where the document has one (e.g. EU_MDD has 123 GT entries, the first of which is the main title); when scoring, the main title is still checked separately and removed from body comparison.

**Results — per-sample detail (table blocks)**: each cell is `tp/fp/fn`. Only the 15 samples with GT table blocks are listed; the other 11 samples (`bench_pdf`, `bench_txt`, `messy.pdf`, `messy.txt`, GDPR, the three RFCs, the two 医疗器械 documents, 政府工作报告) have no GT table blocks and are marked n/a.

| Sample (format) | Scored GT table blocks | allmarkdown | markitdown | pandoc | anydoc | anymd | docforge |
| --- | --- | --- | --- | --- | --- | --- | --- |
| bench_docx (docx) | 2 | 2/0/0 | 2/0/0 | 2/0/0 | 2/0/0 | 2/0/0 | ext |
| bench_xls (xls) | 1 | 1/0/0 | 1/0/0 | ✗ | 1/0/0 | 1/0/0 | ✗ |
| bench_xlsx (xlsx) | 2 | 2/0/0 | 2/0/0 | 2/0/0 | 2/0/0 | 2/0/0 | ext |
| messy.docx (docx) | 2 | 1/0/1 | 1/0/1 | 1/0/1 | 1/0/1 | 1/0/1 | ext |
| messy.xlsx (xlsx) | 1 | 1/0/0 | 1/0/0 | 1/0/0 | 1/0/0 | 1/0/0 | ext |
| EU_MDD (pdf) | 1 | 1/0/0 | 1/9/0 | ✗ | 1/33/0 | 1/13/0 | 0/0/1 |
| autogen_paper (docx) | 1 | 1/0/0 | 1/0/0 | 1/0/0 | 1/0/0 | 1/0/0 | ext |
| gan (pdf) | 2 | 2/0/0 | 2/24/0 | ✗ | 2/1/0 | 2/8/0 | 2/0/0 |
| gov_nist_digital_identity (pdf) | 9 | 5/0/4 | 9/7/0 | ✗ | 9/24/0 | 9/14/0 | 9/39/0 |
| paper_attention (pdf) | 4 | 4/2/0 | 4/9/0 | ✗ | 3/0/1 | 4/10/0 | 4/0/0 |
| paper_bert (pdf) | 8 | 8/2/0 | 8/126/0 | ✗ | 8/8/0 | 8/15/0 | 5/0/3 |
| resnet (pdf) | 14 | 14/1/0 | 14/214/0 | ✗ | 6/0/8 | 14/19/0 | 13/0/1 |
| sample1 (docx) | 6 | 5/0/1 | 5/0/1 | 5/0/1 | 5/0/1 | 5/0/1 | ext |
| sample_spreadsheet (xlsx) | 2 | 2/0/0 | 2/0/0 | 2/0/0 | 2/0/0 | 2/0/0 | ext |
| 中芯国际2026Q3 (pdf) | 18 | 18/0/0 | 18/53/0 | ✗ | 14/0/4 | 18/5/0 | 18/4/0 |

> `sample1` has 6 GT table blocks and all five tools hit only 5 — the same single failure (the nested inner table is absorbed into its outer table instead of being emitted as its own block).

> allmarkdown's 6 table misses are 4 framed tables in `gov_nist` (Tables 5-1/5-2/5-3 are single-column ruled boxes and Table 6-1 shares one frame with body prose) plus 1 table at the end of `messy.docx` and 1 nested inner table in `sample1`; its 5 extra blocks are 2 figure-label grids in `paper_attention`, 2 fragments of tables split by layout in `paper_bert` (Table 2 across two columns, Table 7 into two sub-blocks) and 1 in `resnet`.

> docforge's `ext` cells mean the same as in the heading table: output kept but outside the declared scope, so not scored. Its actually scored files are only the 7 PDF samples, which together exactly equal the summary row's tp 51 / fp 43 / fn 5.

### 5.4 Runtime (input throughput)

**Test point**: total wall time over a whole suite cannot be compared across tools that convert different numbers of files, so the unit is **input throughput** — total input megabytes divided by total wall time, summed over the files each tool actually converted.

**Results**:

| Tool | Input throughput | Wall time | Input size | Files converted |
| --- | --- | --- | --- | --- |
| anydoc | **3.71 MB/s** | 2.5s | 9.24 MB | 19 |
| anymd | 2.18 MB/s | 4.6s | 10.05 MB | 26 |
| pandoc | 0.33 MB/s | 7.1s | 2.34 MB | 14 |
| allmarkdown | 0.13 MB/s | 75.7s | 10.05 MB | 26 |
| docforge | 0.13 MB/s | 77.4s | 10.04 MB | 25 |
| markitdown | 0.04 MB/s | 234.2s | 10.05 MB | 26 |

> **Caveats, because this number is a reference rather than a pure algorithm benchmark:**
> 1. **Throughput depends on document content, not just format.** A text-only PDF parses far faster than an image-heavy or table-dense one, so two tools covering different file sets are not measuring the same workload. allmarkdown, markitdown, and anymd all cover all 26 files (10.05 MB); docforge covers 25 (10.04 MB, its only failure `rfc2616.txt` exceeds its 500-page limit); pandoc's 14 files and anydoc's 19 files are different, smaller subsets (2.34 MB and 9.24 MB), so the cross-tool comparison is indicative only. anydoc and anymd are the two fastest but cover different file sets (19 vs 26 files), so no speed ranking can be read from that.
> 2. **Small files are dominated by process start-up.** `sample_spreadsheet.xlsx` is 11 KB, yet markitdown takes 6.8s on it and docforge takes 0.9s, while allmarkdown and anydoc finish in 0.0s, anymd in 0.1s, and pandoc in 0.2s — that gap more likely comes from library loading than from conversion itself, and it inflates the per-megabyte cost of any tool that pays a fixed start-up fee. anymd is a prebuilt Rust binary with almost no interpreter start-up cost, which is one reason for its high throughput. docforge is likewise a Python CLI, and its 0.13 MB/s is dragged by the same start-up cost.
> 3. **Fast is not the same as good.** anydoc finishes EU_MDD (271 KB) in 0.3s while allmarkdown takes 14.4s, but anydoc's heading detection on that file is 2 tp / 276 fp and its table output is 1 tp / 33 fp: this may be related to it doing less layout analysis on that file. Read this table together with 5.3, never alone.
> 4. **Single-run timing fluctuates noticeably, and across machines even more.** On this run's machine allmarkdown's total time is about 75.7s (previous run on the same machine 111.2s), while an earlier report on a faster machine recorded 20.8s for the same suite; markitdown floats between 80–234s across runs and machines. This table is therefore only good for order-of-magnitude judgment, not for ranking two adjacent tools.

## 6. Conclusion

- **Format coverage**: allmarkdown, markitdown, and anymd all support 5/6 (only lacking legacy .doc); pandoc lacks pdf/xls/.doc, only 3/6; anydoc supports .doc but lacks txt. docforge shows 4/6 on the table, but it only **declares** pdf support — its docx/xlsx/txt "successes" are PyMuPDF's text fallback (the xlsx output is even a 0-byte empty file), and under this run's rules they are not scored, so its actually scored format in 5.2 / 5.3 is pdf only (1/6).
- **Content fidelity**: on the 26 preset checks over 5 synthetic samples, allmarkdown passes all of them (26/26); this only means these assertions hold, not that the whole file is intact. anymd 18/26, anydoc 17/23, pandoc 15/19, markitdown 14/26 — the losses concentrate in inline code, xlsx/xls table line breaks, PDF inline styles, and txt heading inference; the single link check is 1/1 for all five tools. docforge has only PDF's 4 assertions in its denominator and passes 1 (1/4), with all three PDF inline styles lost.
- **Semantic recognition (headings)**: heading detection F1 = 0.97 (tp 842 / fp 29 / fn 29) and nesting consistency 1.00 (805/805) — the only tool in this evaluation set with both high detection recall and high structure consistency. anymd's detection F1 is 0.323 but its nesting consistency is 0.98 — its weakness is "not producing headings" (many PDF/txt files output 0 headings), not "ordering levels wrong"; anydoc's detection F1 is 0.167 and its nesting consistency 0.85, weak on both. markitdown and pandoc have detection precision 1.000 but recall only 0.032 / 0.073. docforge's detection F1 is 0.069 (tp 32 / fp 395 / fn 469, 10 scored files), with false positives almost entirely from `EU_MDD` alone (338 heading blocks, 336 false positives) and only 1/80 headings hit on the Chinese regulation `医疗器械经营监督管理办法`, showing its "Chinese official documents" positioning did not translate into actual heading ability.
- **Semantic recognition (tables)**: table P/R/F1 = 0.93 / 0.92 / 0.92, covering all 15 files with GT table blocks, the highest F1 among tools that attempt the full set. docforge is 0.543 / 0.911 / 0.680 on its 7 scored PDFs — recall slightly below anymd, precision higher, and its real-layout tables (resnet 13/0/1, 中芯 18/4/0) come close to allmarkdown.
- **Beware of coverage-driven rankings**: pandoc's table F1=0.933 comes from 7/15 scored files only — it has no PDF reader, so 57 of the 73 GT table blocks are excluded from its denominator. Its high number measures a narrower capability, not better table parsing. docforge's 7/15 is the same: its 0.680 cannot be ranked alongside allmarkdown's 0.92.
- **Metric design orientation**: headings are split into "detection" and "structure" so that "not finding headings" and "ordering levels wrong" are exposed separately instead of masking each other. Under the legacy merged metric, anymd's F1 is only 0.135, looking barely better than anydoc's 0.061; but split apart, the two are completely different problems (anymd structure 0.98 vs anydoc 0.85). This is also why this report sets no single total score.
- **Heading residual error**: allmarkdown has 29 false positives — 15 from rfc2616, 6 from EU_MDD, 3 from gan, and 1 each from GDPR, gov_nist, paper_bert, resnet, and 政府工作报告2026 — and 8 of them are "finer granularity nested under a matched section" (5 in EU_MDD, 3 in rfc2616). This shows that numbering-dense plain-text standards still turn some non-heading lines into headings, but the error is a small residual rather than a deliberate recall/precision trade-off.
- **Runtime (input throughput)**: allmarkdown converts 0.13 MB/s, higher than markitdown (0.04 MB/s) and close to docforge (0.13 MB/s), but lower than pandoc (0.33 MB/s), anymd (2.18 MB/s), and anydoc (3.71 MB/s). Because the tools convert different file subsets, and because throughput depends on document content, machine speed, and fixed start-up cost, this is a reference point only and should always be read together with the accuracy tables.
- **To improve**: allmarkdown's table recall (R=0.92) loses mainly to 4 framed tables in `gov_nist` (single-column ruled boxes and a table sharing its frame with body prose) plus 1 table at the end of `messy.docx` and 1 nested inner table in `sample1`; its precision (P=0.93) loses 5 blocks: 2 figure-label grids in `paper_attention`, 2 layout-split fragments in `paper_bert`, 1 in `resnet`. Heading misses are concentrated in 中芯国际2026Q3 (12), EU_MDD (6), resnet (4), and GDPR (2), with 1 each in the remaining 5 files (paper_bert, gov_nist, rfc2616, rfc793, 政府工作报告2026).
- **Scope boundary**: DOCX `VerbatimChar` inline-code styling can be emitted as backticks; general code blocks, math formulas, and block quotes have no dedicated structural conversion. This evaluation does not measure those capabilities.
