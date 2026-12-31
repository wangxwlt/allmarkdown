"""Conversion orchestration and format registration: iterate/dispatch conversion, plus the format registry."""

import logging
from collections import Counter
from pathlib import Path
from typing import Callable, Optional

from .common import _build_toc

logger = logging.getLogger(__name__)

SKIP_PATTERNS = {".DS_Store", "Thumbs.db", "~$", "._"}
SUPPORTED_EXTENSIONS: set[str] = set()
_CONVERTERS: dict[str, Callable] = {}


def _should_skip(file_path: Path) -> bool:
    name = file_path.name
    return any(name.startswith(p) for p in SKIP_PATTERNS) or name.startswith(".")


def register(ext: str):
    """Decorator that registers a conversion function for an extension and maintains SUPPORTED_EXTENSIONS."""

    def deco(fn: Callable) -> Callable:
        e = ext.lower()
        _CONVERTERS[e] = fn
        SUPPORTED_EXTENSIONS.add(e)
        return fn

    return deco


def _write_md(md_path: Path, content: str) -> None:
    md_path.parent.mkdir(parents=True, exist_ok=True)
    md_path.write_text(content, encoding="utf-8")


def convert_to_md(file_path: Path, output_dir: Optional[Path] = None,
                  add_toc: bool = False, keep_original_toc: bool = False,
                  fill_merged_cells: str = "v") -> tuple[Path, str]:
    ext = file_path.suffix.lower()
    if ext == ".doc":
        raise ValueError("Unsupported .doc format; convert to .docx with Word/WPS first")
    converter = _CONVERTERS.get(ext)
    if converter is None:
        raise ValueError(f"Unsupported file format: {ext}")

    md_content = converter(file_path, keep_original_toc=keep_original_toc,
                           fill_merged_cells=fill_merged_cells)

    if add_toc:
        md_content = _build_toc(md_content)

    if output_dir:
        md_path = _md_path(file_path, output_dir)
        _write_md(md_path, md_content)
        return md_path, md_content

    return file_path, md_content


def _md_path(source: Path, output_dir: Path, shared_stem: Optional[bool] = None) -> Path:
    if shared_stem is None:
        stem = source.stem.casefold()
        shared_stem = any(
            other != source and other.stem.casefold() == stem
            and other.suffix.lower() in _CONVERTERS
            and not _should_skip(other) and not other.is_dir()
            for other in source.parent.iterdir()
        )
    # Reserve report.pdf.md for report.pdf, even if report.pdf.txt is present.
    if shared_stem or Path(source.stem).suffix.lower() in _CONVERTERS:
        return output_dir / f"{source.name}.md"
    return output_dir / f"{source.stem}.md"


def _can_reuse(source: Path, target: Path) -> bool:
    return target.is_file() and target.stat().st_mtime > source.stat().st_mtime


def convert_all(input_dir: Path, output_dir: Optional[Path] = None,
                force_reconvert: bool = False,
                add_toc: bool = False,
                keep_original_toc: bool = False,
                fill_merged_cells: str = "v",
                progress_callback=None) -> list[dict]:
    """
    Walk a directory and convert all supported files. Caching is enabled by
    default: an existing .md file is skipped if it is newer than the source.
    Files in the same directory sharing a stem keep their source extensions
    before .md so each file has its own output and cache entry.

    Args:
        input_dir: Source directory.
        output_dir: Output directory for .md files; nothing is written if None.
        force_reconvert: Force re-conversion, ignoring the cache.
        add_toc: Whether to generate an anchored table of contents (off by default).
        keep_original_toc: Whether to keep the original Word auto-TOC in docx (skipped by default).
        fill_merged_cells: Merged-cell fill strategy: none|h|v|both (default v: fill vertically, leave horizontal blank).
        progress_callback: Progress callback (msg, current, total).

    Returns:
        [{file_path, abs_path, md_content, error}, ...]
    """
    input_dir = Path(input_dir)
    files_to_convert = []
    for file_path in sorted(input_dir.rglob("*")):
        if file_path.is_dir():
            continue
        if _should_skip(file_path):
            continue
        ext = file_path.suffix.lower()
        if ext not in _CONVERTERS:
            continue
        files_to_convert.append(file_path)

    total = len(files_to_convert)
    stems = Counter((p.parent, p.stem.casefold()) for p in files_to_convert) if output_dir else {}
    results = []
    success_count = 0
    skip_count = 0
    fail_count = 0

    for i, file_path in enumerate(files_to_convert):
        rel_path = file_path.relative_to(input_dir)
        md_path = None
        if output_dir:
            shared = stems[file_path.parent, file_path.stem.casefold()] > 1
            md_path = _md_path(file_path, output_dir / rel_path.parent, shared)

        if not force_reconvert and md_path:
            if _can_reuse(file_path, md_path):
                md_content = md_path.read_text(encoding="utf-8")
                results.append({
                    "file_path": str(rel_path),
                    "abs_path": str(file_path),
                    "md_content": md_content,
                    "error": None,
                })
                skip_count += 1
                logger.info(f"  ○ {rel_path} (cached)")
                continue

        try:
            _, md_content = convert_to_md(
                file_path,
                add_toc=add_toc, keep_original_toc=keep_original_toc,
                fill_merged_cells=fill_merged_cells)
            if md_path:
                _write_md(md_path, md_content)
            results.append({
                "file_path": str(rel_path),
                "abs_path": str(file_path),
                "md_content": md_content,
                "error": None,
            })
            success_count += 1
            logger.info(f"  ✓ {rel_path}")
        except Exception as e:
            logger.warning(f"  ✗ {rel_path}: {e}")
            results.append({
                "file_path": str(rel_path),
                "abs_path": str(file_path),
                "md_content": "",
                "error": str(e),
            })
            fail_count += 1

        if progress_callback and i % 5 == 0:
            progress_callback(f"Progress: {i + 1}/{total} (✓{success_count} ○{skip_count} ✗{fail_count})", i + 1, total)

    if progress_callback:
        progress_callback(f"Done: {success_count} succeeded, {skip_count} cached, {fail_count} failed", total, total)

    return results