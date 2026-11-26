"""Conversion orchestration and format registration: iterate/dispatch conversion, plus the format registry."""

import logging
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
        output_dir.mkdir(parents=True, exist_ok=True)
        md_path = output_dir / f"{file_path.stem}.md"
        md_path.write_text(md_content, encoding="utf-8")
        return md_path, md_content

    return file_path, md_content


def convert_all(input_dir: Path, output_dir: Optional[Path] = None,
                force_reconvert: bool = False,
                add_toc: bool = False,
                keep_original_toc: bool = False,
                fill_merged_cells: str = "v",
                progress_callback=None) -> list[dict]:
    """
    Walk a directory and convert all supported files. Caching is enabled by
    default: an existing .md file is skipped if it is newer than the source.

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
    results = []
    success_count = 0
    skip_count = 0
    fail_count = 0

    for i, file_path in enumerate(files_to_convert):
        rel_path = file_path.relative_to(input_dir)

        if not force_reconvert and output_dir:
            md_path = output_dir / rel_path.with_suffix(".md")
            if md_path.exists() and md_path.stat().st_mtime > file_path.stat().st_mtime:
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
            out_subdir = output_dir / rel_path.parent if output_dir else None
            md_path, md_content = convert_to_md(
                file_path, out_subdir,
                add_toc=add_toc, keep_original_toc=keep_original_toc,
                fill_merged_cells=fill_merged_cells)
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