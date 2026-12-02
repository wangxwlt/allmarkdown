# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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