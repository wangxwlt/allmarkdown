# allmarkdown Benchmark Report

> [中文版点击这里](benchmark.zh-CN.md)

> **Disclosure**: This report is written by the allmarkdown developers. The samples and checks relate to the project's optimization direction, so the results may be biased in favor of allmarkdown; please do not treat this as a neutral third-party evaluation. allmarkdown has no dedicated branch for any individual sample: heading recognition combines numbering patterns, context, and whatever layout/style cues the format provides, and PDF table recognition uses generic cues such as page ruling lines, text alignment, and cell geometry. Sample selection, ground-truth definition, and matching rules all affect every tool's score, so the numbers only describe this sample set under the current rules, not general capability on all documents. The evaluation script and ground truth are open; the synthetic samples can be regenerated, while the real originals other than `sample1.docx` and `sample_spreadsheet.xlsx` are not shipped with the repository and an exact rerun requires obtaining the same files (see 1.5).

## 1. Overview

### 1.1 Subject

This report evaluates allmarkdown, a document-to-Markdown tool, and compares it with markitdown, pandoc, and anydoc. Comparison results depend on tool versions, dependencies, arguments, and input files; this run's environment and the positioning of the four tools are described in "2. Test environment" and "3. Tools under test".

### 1.2 Purpose

Using fixed samples and a public scoring script, observe allmarkdown's behavior and known weaknesses in the document-to-Markdown scenario, and provide a reviewable snapshot of the project. The evaluation has four independent dimensions:

| Dimension | Measurement | Output |
| --- | --- | --- |
| Format support (gate capability) | Whether conversion succeeds | Support matrix + supported count |
| Content fidelity | Boolean checks on synthetic samples | Counts grouped by capability (denominator = assertions on formats marked supported in this evaluation) |
| Semantic recognition | Instance-by-instance comparison against ground truth | Heading/table precision, recall, F1 |
| Runtime | Input throughput (MB/s) over the files each tool converted | Throughput comparison |

### 1.3 Method

The evaluation uses a two-layer design of "synthetic sample checks + real sample comparison":

- **Synthetic samples** (9): content is precisely predictable, and boolean checks verify whether a feature is correctly reproduced.
- **Real samples** (17): heading and table recognition are compared against ground truth (GT) using Precision (P), Recall (R), and F1 (the harmonic mean of P and R).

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

## 2. Test environment

| Item | Version |
| --- | --- |
| allmarkdown | 0.0.1 |
| markitdown | 0.1.9 |
| pandoc | 3.14 |
| anydoc (firecrawl-anydoc) | 0.2.5 |
| Python | 3.12.3 (macOS) |

## 3. Tools under test

| Tool | Positioning |
| --- | --- |
| allmarkdown | The subject of this project, with semantic heading-level inference; this evaluation's samples are mainly Chinese regulations and standards |
| markitdown | Microsoft open source, focused on text/table extraction |
| pandoc | General-purpose document converter with broad format coverage |
| anydoc | Document parsing for the crawler ecosystem; its project description includes OCR fallback and legacy `.doc` support. This report does not separately evaluate the recognition quality of either capability, and `.doc` is not tested at all |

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

**Test point**: verify which formats each tool can successfully convert. Convert each of the 6 formats one by one; success counts as support. The legacy binary `.doc` is not tested with a generated sample; its support status is statically annotated based on each tool's actual capability (allmarkdown, markitdown, and pandoc do not support it; anydoc does).

**Results**:

| Tool | docx | pdf | xlsx | txt | xls | doc | Supported |
| --- | --- | --- | --- | --- | --- | --- | --- |
| allmarkdown | ✓ | ✓ | ✓ | ✓ | ✓ | ✗ | 5/6 |
| markitdown | ✓ | ✓ | ✓ | ✓ | ✓ | ✗ | 5/6 |
| pandoc | ✓ | ✗ | ✓ | ✓ | ✗ | ✗ | 3/6 |
| anydoc | ✓ | ✓ | ✓ | ✗ | ✓ | ✓ | 5/6 |

> ✓ = convertible in this run; ✗ = unsupported in this run or conversion failed. The `.doc` column is a static annotation and was not tested with a sample; this table shows the format range available to this evaluation, not a certification of each tool's full format capability.

**This table is not just documentation — it is the operational definition used downstream.** The same per-tool extension list (`SUPPORTED_EXTS` in the evaluation script) decides which files enter the denominators of 5.2 and 5.3: a format marked ✗ here contributes no assertions and no GT items to that tool, while a format marked ✓ that still fails at runtime does contribute and is scored as a miss. Section 5.1 therefore defines the capability boundary; sections 5.2 and 5.3 measure quality only inside that boundary.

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

| Capability group | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| Heading levels | **5/5** | 3/5 | 3/5 | 3/3 |
| Inline styles | **7/7** | 3/7 | 3/4 | 3/7 |
| Table structure | **11/11** | 5/11 | 7/8 | 9/11 |
| Links | 1/1 | 1/1 | 1/1 | 1/1 |
| Body fallback | 2/2 | 2/2 | 1/1 | 1/1 |
| **Total** | **26/26** | 14/26 | 15/19 | 17/23 |

### 5.3 Semantic recognition (headings and tables)

**Test point**: use all 26 samples (9 synthetic + 17 real) for an instance-based comparison, evaluating how accurately each tool recognizes headings and tables.

**Ground truth (GT) source**: taken directly from the original documents themselves (e.g., document table of contents, heading styles, native table structure), not from any tool's conversion output, to keep the comparison fair. The rules are:

- **Headings**: entries in a document's table of contents are treated as heading ground truth; for PDF/docx without a TOC, headings are determined by large-font or heading-style standalone lines; numbered clause headings inside annexes (ANNEX/APPENDIX), at section/clause/sub-clause level, are counted consistent with the system's parsing scope; for txt, headings are determined by numbered lines at paragraph start. The document's main title counts as one level-1 heading; xlsx/xls sheet names count as level-2 headings; the Title in PDF metadata is not counted as a heading.
- **Tables**: xlsx/xls are counted by sheets that contain table data; docx by native tables; pdf by the visual table regions in the original, excluding header/footer decorative lines. The evaluation only checks whether an original table corresponds to an output table block; it does not compare row/column counts, cell content, or formatting fidelity.

**Scoring** (instance matching, not count matching):

- The document main title is excluded from both sides; only section headings are compared.
- Headings are matched 1:1 in order: a match requires the same *relative* level (levels are normalized so the minimum becomes 1, so a tool that starts at `##` is not punished), a non-conflicting numbering prefix, and the normalized output text starting with the full GT heading text.
- Table blocks are matched 1:1 preserving order; when both sides carry a page number they must be within ±1 page, and when pages are unknown the match falls back to order and is flagged as *page-unverified*.
- Hit (tp) = a matched pair; Extra (fp) = an output item with no GT counterpart; Miss (fn) = a GT item with no output counterpart.
- Precision P = `tp / (tp + fp)`, Recall R = `tp / (tp + fn)`, F1 = `2·P·R / (P + R)`.

**Coverage rule — the denominators differ by tool, and this is stated explicitly**:

- **Unsupported format** (the tool has no reader for it at all, e.g. pandoc has no PDF or `.xls` reader, anydoc has no txt reader): the file is excluded from that tool's denominator entirely. This is a capability boundary already measured by 5.1, so it is not charged twice as a miss.
- **Format marked supported in this evaluation but failed to convert** (e.g. anydoc crashing on `messy.pdf`): every GT item in that file is counted as a miss. This keeps scores from being inflated by skipping hard files.
- Each result row therefore reports `scored N/M files`, so a reader can see how much of the suite the number covers. Concretely, pandoc's table score covers only 7/14 scored files (it cannot open any PDF), while allmarkdown and anydoc cover 14/14.

**On allmarkdown's heading results**: this run has 23 extra headings, 14 of them from rfc2616. The pattern shows that numbering-dense plain-text standards still cause some non-heading lines to be recognized as headings; it cannot be generalized into an error distribution for all documents. On this evaluation set, heading precision is 0.973 and recall is 0.965.

**Results — heading recognition P/R/F** (scored files = files with scored GT that the tool's format support covers):

| Tool | tp | fp | fn | Precision P | Recall R | F1 | Scored files |
| --- | --- | --- | --- | --- | --- | --- | --- |
| **allmarkdown** | **824** | 23 | 30 | **0.973** | **0.965** | **0.969** | 25/25 |
| markitdown | 28 | 0 | 826 | 1.000 | 0.033 | 0.064 | 25/25 |
| pandoc | 27 | 0 | 334 | 1.000 | 0.075 | 0.139 | 14/25 |
| anydoc | 42 | 992 | 490 | 0.041 | 0.079 | 0.054 | 19/25 |

**Results — table recognition P/R/F**:

| Tool | tp | fp | fn | Precision P | Recall R | F1 | Scored files | Page-unverified pairs |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| **allmarkdown** | 60 | 3 | 12 | 0.952 | **0.833** | **0.889** | 14/14 | 54 |
| markitdown | 70 | 433 | 2 | 0.139 | 0.972 | 0.244 | 14/14 | 64 |
| pandoc | 14 | 0 | 2 | **1.000** | 0.875 | 0.933 | **7/14** | 9 |
| anydoc | 57 | 33 | 15 | 0.633 | 0.792 | 0.704 | 14/14 | 51 |

> **`Page-unverified pairs`** counts matched table pairs where at least one side has no page number, so the pair was aligned by sequence order only. These pairs count as TP by sequence position, but the page correspondence is unverified and should not be read as passing the page-tolerance check. In this run most PDF output has no usable page numbers, and only the spreadsheet samples can verify sheet index — so the ±1 page rule rarely binds. The per-sample counts are printed by the evaluation script.

> **Read pandoc's table row with care**: its P=1.000 / F1=0.933 is computed on only 7 of the 14 table-scored files. It has no PDF reader, so 56 of the 72 GT table blocks (55 of them on the 6 PDF files it cannot open, plus `bench_xls.xls`) never enter its denominator. Against the same 14 files, allmarkdown and anydoc score 0.889 / 0.704, so allmarkdown has the highest table F1 among tools that attempt the full set in this evaluation set. anydoc's table coverage is complete (14/14); it also misses many headings in files it can process, e.g. GDPR has 125 misses and EU_MDD 120, so its low heading score is not merely a result of format coverage.

**Results — per-sample detail** (headings / table blocks, each cell is `tp/fp/fn`; `n/a` = no GT in that dimension; `✗` = format not supported; `fail` = supported but conversion failed, all GT counted as misses):

| Sample (format) | Scored GT headings / tables | allmarkdown h / t | markitdown h / t | pandoc h / t | anydoc h / t |
| --- | --- | --- | --- | --- | --- |
| bench_docx (docx) | 3 / 2 | 3/0/0 · 2/0/0 | 3/0/0 · 2/0/0 | 3/0/0 · 2/0/0 | 3/0/0 · 2/0/0 |
| bench_pdf (pdf) | 0 / 0 | n/a | n/a | ✗ | n/a |
| bench_txt (txt) | 4 / 0 | 4/0/0 | 0/0/4 | 0/0/4 | ✗ |
| bench_xls (xls) | 1 / 1 | 1/0/0 · 1/0/0 | 1/0/0 · 1/0/0 | ✗ | 0/0/1 · 1/0/0 |
| bench_xlsx (xlsx) | 2 / 2 | 2/0/0 · 2/0/0 | 2/0/0 · 2/0/0 | 2/0/0 · 2/0/0 | 2/0/0 · 2/0/0 |
| messy.docx (docx) | 2 / 2 | 2/0/0 · 1/0/1 | 0/0/2 · 1/0/1 | 0/0/2 · 1/0/1 | 0/0/2 · 1/0/1 |
| messy.pdf (pdf) | 6 / 0 | 6/0/0 | 0/0/6 | ✗ | fail |
| messy.txt (txt) | 2 / 0 | 2/0/0 | 0/0/2 | 0/0/2 | ✗ |
| messy.xlsx (xlsx) | 1 / 1 | 1/0/0 · 1/0/0 | 1/0/0 · 1/0/0 | 1/0/0 · 1/0/0 | 0/0/1 · 1/0/0 |
| EU_MDD (pdf) | 122 / 0 | 117/1/5 | 0/0/122 | ✗ | 2/276/120 |
| GDPR_2016_679 (pdf) | 125 / 0 | 120/5/5 | 0/0/125 | ✗ | 0/241/125 |
| autogen_paper (docx) | 3 / 1 | 3/0/0 · 1/0/0 | 3/0/0 · 1/0/0 | 3/0/0 · 1/0/0 | 3/0/0 · 1/0/0 |
| gan (pdf) | 12 / 2 | 12/1/0 · 1/0/1 | 0/0/12 · 2/24/0 | ✗ | 0/20/12 · 2/1/0 |
| gov_nist_digital_identity (pdf) | 48 / 9 | 47/0/1 · 9/3/0 | 0/0/48 · 9/7/0 | ✗ | 2/200/46 · 9/24/0 |
| paper_attention (pdf) | 26 / 4 | 26/0/0 · 3/0/1 | 0/0/26 · 4/9/0 | ✗ | 0/39/26 · 3/0/1 |
| paper_bert (pdf) | 32 / 8 | 31/0/1 · 1/0/7 | 0/0/32 · 8/126/0 | ✗ | 4/37/28 · 8/8/0 |
| resnet (pdf) | 17 / 14 | 12/1/5 · 13/0/1 | 0/0/17 · 14/214/0 | ✗ | 0/22/17 · 6/0/8 |
| rfc2616 (txt) | 251 / 0 | 251/14/0 | 0/0/251 | 0/0/251 | ✗ |
| rfc791 (txt) | 18 / 0 | 18/1/0 | 0/0/18 | 0/0/18 | ✗ |
| rfc793 (txt) | 30 / 0 | 29/0/1 | 0/0/30 | 0/0/30 | ✗ |
| sample1 (docx) | 16 / 6 | 16/0/0 · 5/0/1 | 16/0/0 · 5/0/1 | 16/0/0 · 5/0/1 | 16/0/0 · 5/0/1 |
| sample_spreadsheet (xlsx) | 2 / 2 | 2/0/0 · 2/0/0 | 2/0/0 · 2/0/0 | 2/0/0 · 2/0/0 | 2/0/0 · 2/0/0 |
| 中芯国际2026Q3 (pdf) | 25 / 18 | 13/0/12 · 18/0/0 | 0/0/25 · 18/53/0 | ✗ | 0/2/25 · 14/0/4 |
| 医疗器械经营监督管理办法 (pdf) | 79 / 0 | 79/0/0 | 0/0/79 | ✗ | 0/0/79 |
| 医疗器械经营质量管理规范 (docx) | 10 / 0 | 10/0/0 | 0/0/10 | 0/0/10 | 8/155/2 |
| 政府工作报告2026 (txt) | 17 / 0 | 17/0/0 | 0/0/17 | 0/0/17 | ✗ |

### 5.4 Runtime (input throughput)

**Test point**: total wall time over a whole suite cannot be compared across tools that convert different numbers of files, so the unit is **input throughput** — total input megabytes divided by total wall time, summed over the files each tool actually converted.

**Results**:

| Tool | Input throughput | Wall time | Input size | Files converted |
| --- | --- | --- | --- | --- |
| anydoc | **3.58 MB/s** | 2.6s | 9.24 MB | 19 |
| pandoc | 0.70 MB/s | 3.4s | 2.34 MB | 14 |
| allmarkdown | 0.17 MB/s | 59.6s | 10.05 MB | 26 |
| markitdown | 0.12 MB/s | 87.0s | 10.05 MB | 26 |

> **Caveats, because this number is a reference rather than a pure algorithm benchmark:**
> 1. **Throughput depends on document content, not just format.** A text-only PDF parses far faster than an image-heavy or table-dense one, so two tools covering different file sets are not measuring the same workload. allmarkdown and markitdown both cover all 26 files (10.05 MB); pandoc's 14 files and anydoc's 19 files are different, smaller subsets (2.34 MB and 9.24 MB), so the comparison is indicative only.
> 2. **Small files are dominated by process start-up.** `sample_spreadsheet.xlsx` is 11 KB, yet markitdown takes 1.2s on it while allmarkdown, pandoc and anydoc each finish in 0.0–0.1s — that gap more likely comes from library loading than from conversion itself, and it inflates the per-megabyte cost of any tool that pays a fixed start-up fee.
> 3. **Fast is not the same as good.** anydoc finishes EU_MDD (271 KB) in 0.3s while allmarkdown takes 13.8s, but anydoc's heading precision on that file is 2/278: this may be related to it doing less layout analysis on that file. Read this table together with 5.3, never alone.

## 6. Conclusion

- **Format coverage**: allmarkdown and markitdown both support 5/6 (only lacking legacy .doc); pandoc lacks pdf/xls/.doc, only 3/6; anydoc supports .doc but lacks txt.
- **Content fidelity**: on the 26 preset checks over 5 synthetic samples, allmarkdown passes all of them (26/26); this only means these assertions hold, not that the whole file is intact. The other three fall short on heading levels, inline styles, and table structure; the single link check is 1/1 for all four tools. markitdown and pandoc lose points on inline code, table line breaks/pipe escaping, and txt heading inference.
- **Semantic recognition**: under this evaluation set and the current matching rules, allmarkdown's F1 is higher than the other three on both dimensions; heading P/R/F1 = 0.973/0.965/0.969, table P/R/F1 = 0.952/0.833/0.889. allmarkdown covers every file with scored GT that its format support covers (25/25 headings, 14/14 tables); scores across tools are still affected by format coverage and this report's matching rules. markitdown and pandoc have low recall under this heading metric (0.033 / 0.075), and markitdown produces many table false positives (P=0.139); anydoc's table F1 is 0.704 and its heading output has many false positives (992 fp against 42 tp). These judgments apply only to the current evaluation set.
- **Beware of coverage-driven rankings**: pandoc's table F1=0.933 comes from 7/14 scored files only — it has no PDF reader, so 56 of the 72 GT table blocks are excluded from its denominator. Its high number measures a narrower capability, not better table parsing.
- **Heading design orientation**: allmarkdown tolerates a few extra headings on borderline lines, which shows up as 23 false positives (14 of them in rfc2616); precision remains 0.973, so this is a small residual rather than a deliberate recall/precision trade-off.
- **Runtime (input throughput)**: allmarkdown converts 0.17 MB/s, faster than markitdown (0.12 MB/s) and slower than pandoc (0.70 MB/s) and anydoc (3.58 MB/s). Because the tools convert different file subsets, and because throughput depends on document content and on fixed start-up cost, this is a reference point only and should always be read together with the accuracy tables.
- **To improve**: allmarkdown's table recall (R=0.833) trails pandoc's 0.875 (on its narrower PDF-free subset) and is affected by missed real tables in complex PDFs such as paper_bert (7 misses) and resnet (1 miss); heading misses are concentrated in 中芯国际2026Q3 (12) and resnet / EU_MDD / GDPR (5 each).
- **Scope boundary**: DOCX `VerbatimChar` inline-code styling can be emitted as backticks; general code blocks, math formulas, and block quotes have no dedicated structural conversion. This evaluation does not measure those capabilities.