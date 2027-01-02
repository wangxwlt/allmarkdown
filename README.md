# allmarkdown

[![CI](https://github.com/wangxwlt/allmarkdown/actions/workflows/test.yml/badge.svg)](https://github.com/wangxwlt/allmarkdown/actions/workflows/test.yml)
[![License: AGPL v3 or later](https://img.shields.io/badge/License-AGPL%20v3%20or%20later-blue.svg)](https://github.com/wangxwlt/allmarkdown/blob/main/LICENSE)
[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-blue.svg)](https://www.python.org/downloads/)

> [中文版点击这里](https://github.com/wangxwlt/allmarkdown/blob/main/README.zh-CN.md)

A command-line tool and Python library that converts `docx` / `pdf` / `xlsx` / `xls` / `txt` files to Markdown in one step.

Restores heading levels from common numbering such as `Chapter 1` / `Section 1.1` / `1.1.1`, escapes table pipes and line breaks, and reproduces PDF bold/italic/bold-italic as `**` / `*` / `***`.

## Why allmarkdown

On the 26 samples in this report (9 synthetic + 17 real), compared with markitdown / pandoc / anydoc:

| Metric | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| Heading F1 | **0.97** | 0.062 | 0.136 | 0.167 |
| Table F1 | **0.92** | 0.242 | 0.933 | 0.589 |
| Content fidelity | **26/26** | 14/26 | 15/19 | 17/23 |

In this evaluation's 26 content-fidelity checks, allmarkdown passes all of them (the checks only cover preset items in 5 synthetic samples and do not mean any document converts losslessly); on this evaluation set, heading precision is 0.97 and recall is 0.97.

> Note on denominators: content fidelity is scored only on formats a tool can convert in this evaluation (pandoc has no pdf/xls reader, anydoc has no txt reader). Semantic recognition follows the same rule — an unsupported format is excluded from the denominator, but a format declared supported that then fails to convert is counted as a miss; the report lists the actual number of scored files per tool. For example, pandoc's table F1=0.933 covers only 7 of 15 scored files because it does not process PDF. The evaluation was designed and run by the allmarkdown developers, and the samples and rules relate to the project's optimization direction, so the results should be read as a reference under this sample set and these rules — not a third-party conclusion, and not generalizable to all documents.

See the full report (format support matrix, per-sample metrics, input throughput) in [docs/benchmark.md](https://github.com/wangxwlt/allmarkdown/blob/main/docs/benchmark.md).

## Background

Large language models (LLMs) often take Markdown as input, and heading levels enable document chunking and information extraction. allmarkdown focuses on preserving document structure as far as possible: besides reading the structure a format already provides, it also infers heading levels from numbering patterns, paragraph position, and layout cues. It handles the chapter numbering common in regulations, standards, and technical documents (in Chinese and English) while keeping whatever structural information each format exposes.

Heading recognition is heuristic inference: the goal is to recall real headings while limiting how often body text and list items are mistaken for headings; numbering, short-line shape, surrounding levels, and layout evidence all contribute. Layout differences between documents still cause misses or false positives, and the evaluation report lists these errors.

## Features

- Supports five input formats: docx, pdf, xlsx, xls, txt; see the table below for per-format details and limits
- Cross-format heading inference: shared numbering recognition and relative-level inference covering Chinese structural words, English structural words, and common numeric/alphabetic/Roman numbering; format adapters then combine native heading styles, paragraph position, or PDF font size, weight, and layout cues
- Table output: Word and spreadsheet files are read from native tables/cells; PDF tables are located from ruling lines, text alignment, and cell geometry, with structural cleanup for columns, continued tables, and merged headers. Pipes and cell line breaks are escaped in Markdown tables; merged cells in DOCX tables support selectable fill strategies
- Format preservation: DOCX and PDF support inline styles such as bold and italic; DOCX external hyperlinks keep their URLs; PDF supports two-column text reconstruction and repeated header/footer filtering
- Concise CLI and programmable API

## Current scope

- **Headings and tables depend on document structure**: DOCX/Excel expose in-file structure; PDF relies on an extractable text layer and page graphics, so heading and table recognition are layout heuristics and do not guarantee coverage of every layout.
- **Images and OCR**: text is not recognized from images, and scanned PDFs are not OCR-converted. Images in a page are not fully exported as Markdown image content.
- **Code and formulas**: DOCX `VerbatimChar` inline-code styling can be emitted as backticks; general code blocks, formulas, and block quotes have no dedicated structural conversion support.
- **Testing scope**: the public benchmark is a limited sample set and in particular does not represent all scanned files, borderless PDF tables, complex multi-column layouts, or corrupted files. Reproducible samples and bug reports are welcome.

## Supported formats

| Format | Dependency | Description |
| --- | --- | --- |
| docx | python-docx | Paragraphs, headings, tables, rich text, hyperlinks |
| pdf | pymupdf | Text and inline styles from a text layer, two-column reconstruction, repeated header/footer filtering, table detection from page geometry cues; no OCR |
| xlsx | openpyxl | Multiple sheets, cell values; formulas are read as their computed values (the file must have saved values) |
| xls | xlrd | Legacy binary spreadsheets with their sheets and cells |
| txt | none | Heading-level inference |

> The legacy binary `.doc` format is not supported yet. To convert such files, first save them as `.docx` with Word/WPS, then convert.

## Installation

From PyPI:

```bash
pip install allmarkdown
```

From source:

```bash
git clone https://github.com/wangxwlt/allmarkdown.git
cd allmarkdown
pip install .
```

Development install (with test dependencies):

```bash
pip install -e ".[test]"
```

### Docker

The image ships the `allmarkdown` CLI. Mount the directory you want to convert and pass paths relative to the mount point:

```bash
docker run --rm -v "$PWD":/data ghcr.io/wangxwlt/allmarkdown:0.0.4 /data/file.pdf -o /data/out
docker run --rm -v "$PWD":/data ghcr.io/wangxwlt/allmarkdown:0.0.4 /data/docs -o /data/markdown
```

Image tags follow releases (`0.0.4`, `v0.0.4`, plus `sha-<commit>`). If `docker pull` is denied, set the package visibility to public under the repository's Packages settings. To build locally instead:

```bash
docker build -t allmarkdown .
docker run --rm -v "$PWD":/data allmarkdown /data/file.pdf -o /data/out
```

## Command line

```bash
# Convert a single file, output next to it
allmarkdown file.pdf

# Convert a whole directory to a target directory
allmarkdown ./docs -o ./markdown

# Show help
allmarkdown --help

# Show the version
allmarkdown --version

# Module entry point, equivalent to the console script
python -m allmarkdown file.pdf
```

Command-line arguments:

| Argument | Description |
| --- | --- |
| `input` | Input file or directory path (required) |
| `--version` | Print the version and exit |
| `-o`, `--output-dir` | Output directory; for a single file defaults to the source file's directory, for a directory defaults to in-place output |
| `--add-toc` | Generate a table of contents with GitHub anchors |
| `--keep-original-toc` | Keep the original Word auto-generated TOC in docx (skipped by default) |
| `--fill-merged-cells` | Merged-cell fill strategy for DOCX tables: `v` (default, fill vertically and leave horizontal blank), `h` (fill horizontally and leave vertical blank), `both` (fill all), `none` (blank all); has no effect on xls/xlsx |
| `--force` | Force re-conversion, ignoring the cache |

Single-file and batch conversion both use `report.md` for `report.txt` by default.
When `report.pdf` and `report.txt` share a folder, they produce `report.pdf.md`
and `report.txt.md`, leaving any existing `report.md` untouched.
If the remaining name still ends in a supported extension after stripping the
final extension, the full filename is also kept to avoid collisions.
For example, `report.pdf.txt` becomes `report.pdf.txt.md`.

## Python API

```python
from pathlib import Path
from allmarkdown import convert_to_md, convert_all, SUPPORTED_EXTENSIONS

print(SUPPORTED_EXTENSIONS)  # supported suffixes

# Single file: returns (output path, Markdown text)
md_path, markdown = convert_to_md(Path("file.pdf"))

# Directory: converts each file, returns a list of results
results = convert_all(Path("directory/"))
for r in results:
    if r["error"] is None:
        print(r["file_path"])
```

`convert_to_md(file_path, output_dir=None, add_toc=False, keep_original_toc=False, fill_merged_cells="v")` returns `(md_path, md_content)`: when `output_dir` is given, `md_path` is the written Markdown file; when it is omitted, no file is written and `md_path` is only the source path echoed back, not an output path. `md_content` is the Markdown text:

| Argument | Description |
| --- | --- |
| `file_path` | Source file path (`Path`) |
| `output_dir` | Output directory; when omitted, no file is written and only the content is returned |
| `add_toc` | Generate a table of contents with GitHub anchors |
| `keep_original_toc` | Keep the original Word auto-generated TOC in docx (skipped by default) |
| `fill_merged_cells` | Merged-cell fill strategy for DOCX tables: `none` / `h` / `v` / `both` (default `v`); has no effect on xls/xlsx |

`convert_all(input_dir, output_dir=None, force_reconvert=False, add_toc=False, keep_original_toc=False, fill_merged_cells="v", progress_callback=None)` returns `[{file_path, abs_path, md_content, error}, ...]`:

| Argument | Description |
| --- | --- |
| `input_dir` | Source directory |
| `output_dir` | Output directory; when omitted, no file is written and only results are returned |
| `force_reconvert` | Force re-conversion, ignoring the cache |
| `add_toc` | Generate a table of contents with GitHub anchors |
| `keep_original_toc` | Keep the original Word auto-generated TOC in docx |
| `fill_merged_cells` | Merged-cell fill strategy for DOCX tables: `none` / `h` / `v` / `both`; has no effect on xls/xlsx |
| `progress_callback` | Progress callback with signature `(msg, current, total)` |

Where `error` being `None` means the conversion succeeded.

## License

[AGPL-3.0-or-later](https://github.com/wangxwlt/allmarkdown/blob/main/LICENSE). You may use, modify and distribute this software, including commercially, as long as you comply with the AGPL: conveying the software or a modified version, or making a modified version available to others over a network, requires offering the corresponding source under the same license (see sections 5 and 13 of the license text). The full terms are in the LICENSE file.