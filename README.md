# allmarkdown

[![CI](https://github.com/wangxwlt/allmarkdown/actions/workflows/test.yml/badge.svg)](https://github.com/wangxwlt/allmarkdown/actions/workflows/test.yml)
[![License: AGPL v3](https://img.shields.io/badge/License-AGPL%20v3-blue.svg)](https://github.com/wangxwlt/allmarkdown/blob/main/LICENSE)
[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-blue.svg)](https://www.python.org/downloads/)

> [中文版点击这里](https://github.com/wangxwlt/allmarkdown/blob/main/README.zh-CN.md)

A command-line tool and Python library that converts `docx` / `pdf` / `xlsx` / `xls` / `txt` files to Markdown in one step.

Deeply optimized for Chinese documents: automatically recognizes numbering such as 「第X条 / 第一章 / 1.1」 and restores them as Markdown heading levels, escapes table pipes and line breaks correctly, and faithfully reproduces PDF bold/italic/bold-italic as `**` / `*` / `***`.

## Why allmarkdown

On 24 documents (9 synthetic + 15 real) compared with markitdown / pandoc / anydoc:

| Metric | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| Heading F1 | **0.93** | 0.05 | 0.07 | 0.52 |
| Heading recall | **0.99** | 0.02 | 0.03 | 0.81 |
| Table F1 | **0.78** | 0.19 | 0.67 | 0.43 |
| Content fidelity | **26/26** | 14/26 | 15/19 | 17/23 |

allmarkdown is the only tool that fully reproduces heading levels, inline styles, table structure, and links, and it recognizes nearly every heading (recall 0.99).

> Content-fidelity totals use different denominators per tool: pandoc (no pdf/xls) and anydoc (no txt) are scored only on the formats they can convert. The benchmark is written by the allmarkdown developers and favors allmarkdown; treat it as a reproducible reference, not a neutral third-party evaluation.

See the full report (format support matrix, per-sample metrics, runtime) in [docs/benchmark.md](https://github.com/wangxwlt/allmarkdown/blob/main/docs/benchmark.md).

## Background

Large language models (LLMs) process input more efficiently when it is in Markdown, and heading levels are among the most important information in a structured document—they enable document chunking and precise information extraction. However, existing document-to-Markdown tools generally cannot recognize and preserve heading levels well, which motivated the development of allmarkdown.

allmarkdown extracts headings on the principle of "prefer false positives over misses": an extra recognized heading can be corrected afterwards, but a missed heading is hard to discover.

## Features

- Full coverage of 5 formats: docx, pdf, xlsx, xls, txt
- Semantic heading levels: Chinese structural words (第X条, 第X章), English structural words (Article N), decimal numbering (1.1), and list numbering (一、 / （1） / 1、) are automatically mapped to `#` / `##` / `###`
- Table escaping: pipe `|` and line break `<br>` handled correctly; merged cells support multiple fill strategies
- PDF rich text: bold / italic / bold-italic, two-column layout, header filtering
- Concise CLI and programmable API

## Current scope

- **Target**: the first release targets ordinary documents, with dedicated optimization for heading-level inference.
- **Not yet covered**: special formats such as images, code blocks, math formulas, and block quotes are not handled with dedicated logic, and OCR is not supported yet. These will be improved based on feedback in future releases.
- **Testing & feedback**: allmarkdown has been tested on hundreds of files, but real-world documents vary far beyond that coverage. Bug reports and feedback are very welcome and will drive future improvements.

## Supported formats

| Format | Dependency | Description |
| --- | --- | --- |
| docx | python-docx | Paragraphs, headings, tables, rich text, hyperlinks |
| pdf | pymupdf | Text, rich text, two columns, header filtering |
| xlsx | openpyxl | Multiple sheets, merged cells, formula values |
| xls | xlrd | Legacy binary spreadsheet |
| txt | none | Heading-level inference |

> The legacy binary `.doc` format is not supported yet. To convert such files, first save them as `.docx` with Word/WPS, then convert.

## Installation

Install from source:

```bash
git clone https://github.com/wangxwlt/allmarkdown.git
cd allmarkdown
pip install .
```

Development install (with test dependencies):

```bash
pip install -e ".[test]"
```

## Command line

```bash
# Convert a single file, output next to it
allmarkdown file.pdf

# Convert a whole directory to a target directory
allmarkdown ./docs -o ./markdown

# Show help
allmarkdown --help
```

Command-line arguments:

| Argument | Description |
| --- | --- |
| `input` | Input file or directory path (required) |
| `-o`, `--output-dir` | Output directory; for a single file defaults to the source file's directory, for a directory defaults to in-place output |
| `--add-toc` | Generate a table of contents with GitHub anchors |
| `--keep-original-toc` | Keep the original Word auto-generated TOC in docx (skipped by default) |
| `--fill-merged-cells` | Merged-cell fill strategy: `v` (default, fill vertically and leave horizontal blank), `h` (fill horizontally and leave vertical blank), `both` (fill all), `none` (blank all) |
| `--force` | Force re-conversion, ignoring the cache |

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

`convert_to_md(file_path, output_dir=None, add_toc=False, keep_original_toc=False, fill_merged_cells="v")` returns `(md_path, md_content)`, where `md_path` is the output file path (the source file path when `output_dir` is omitted) and `md_content` is the Markdown text:

| Argument | Description |
| --- | --- |
| `file_path` | Source file path (`Path`) |
| `output_dir` | Output directory; when omitted, no file is written and only the content is returned |
| `add_toc` | Generate a table of contents with GitHub anchors |
| `keep_original_toc` | Keep the original Word auto-generated TOC in docx (skipped by default) |
| `fill_merged_cells` | Merged-cell fill strategy: `none` / `h` / `v` / `both` (default `v`) |

`convert_all(input_dir, output_dir=None, force_reconvert=False, add_toc=False, keep_original_toc=False, fill_merged_cells="v", progress_callback=None)` returns `[{file_path, abs_path, md_content, error}, ...]`:

| Argument | Description |
| --- | --- |
| `input_dir` | Source directory |
| `output_dir` | Output directory; when omitted, no file is written and only results are returned |
| `force_reconvert` | Force re-conversion, ignoring the cache |
| `add_toc` | Generate a table of contents with GitHub anchors |
| `keep_original_toc` | Keep the original Word auto-generated TOC in docx |
| `fill_merged_cells` | Merged-cell fill strategy: `none` / `h` / `v` / `both` |
| `progress_callback` | Progress callback with signature `(msg, current, total)` |

Where `error` being `None` means the conversion succeeded.

## License

[AGPL-3.0](https://github.com/wangxwlt/allmarkdown/blob/main/LICENSE). Free for personal use; commercial use or distribution of derivative works must also be open-sourced under AGPL-3.0.