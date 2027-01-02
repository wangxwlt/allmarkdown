# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.0.4] - 2027-01-02

### Added

- Borderless and ruleless PDF table detection, grid reconstruction with merged cells and wrapped rows, two-column table handling, and false-positive suppression for formulas and body text.
- Expanded tests covering PDF layout partitioning and table heuristics.

### Changed

- Speed up PDF conversion by replacing recursive column probing with band-based layout partitioning and extracting page words once per page.
- Re-run the self-built and third-party benchmarks and update `docs/benchmark*.md`, `docs/third_party_bench.zh-CN.md`, and both READMEs.

### Fixed

- Batch conversion (`convert_all`) no longer lets same-stem files (e.g. `may.txt` and `may.docx`) share one Markdown output path and cache entry.
- Heading and table recognition regressions on dense regulations, papers, and multi-column layouts.

## [0.0.3] - 2026-12-14

### Added

- Borderless-table fallback detection for PDFs (`_detect_borderless_tables`).
- `anydoc` and `docforge` tools to the benchmark comparison.

### Changed

- Disable the ONNX layout analyzer for PDF table extraction (`use_layout=False`) for a large speedup.
- Decouple heading evaluation into detection (text/order) and structure (nesting direction) metrics.
- Bump `pymupdf` requirement to `>=1.28.2,<3`.
- Single source of truth for the version number: `pyproject.toml` now reads it dynamically from `allmarkdown.__version__`.

### Fixed

- Converter layout and heading-level inference.

## [0.0.2] - 2026-12-02

### Added

- `--version` flag for the command-line tool.
- `python -m allmarkdown` module entry point.

## [0.0.1] - 2026-12-02

Initial release.

### Added

- Convert `docx` / `pdf` / `xlsx` / `xls` / `txt` to Markdown (CLI + Python API).
- Semantic heading-level inference for Chinese and English numbering.
- Table pipe and line-break escaping, plus merged-cell fill strategies.
- PDF rich text (bold / italic / bold-italic), two-column layout, header filtering.
- Command-line tool `allmarkdown` with output caching and `--force` re-conversion.
- Regression test suite (pytest) covering unit, generation, and corner-case layers.
- Docker image build and publish workflow (GHCR).
- Benchmark report comparing markitdown / pandoc / anydoc.