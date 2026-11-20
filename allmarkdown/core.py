"""流程编排与格式注册：遍历/分发转换，以及格式注册表。"""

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
    """装饰器：把转换函数注册到某个扩展名，并自动维护 SUPPORTED_EXTENSIONS。"""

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
        raise ValueError("不支持 .doc 格式，请先用 Word/WPS 转换为 .docx 后再转换")
    converter = _CONVERTERS.get(ext)
    if converter is None:
        raise ValueError(f"不支持的文件格式: {ext}")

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
    遍历目录转换所有支持的文件。默认启用缓存：已生成的 md 文件若比源文件新则跳过。

    Args:
        input_dir: 源文件目录
        output_dir: md 输出目录，为空则不写盘
        force_reconvert: 强制重新转换，忽略缓存
        add_toc: 是否生成带锚点的目录（默认不生成）
        keep_original_toc: 是否保留 docx 原 Word 自动目录（默认跳过）
        fill_merged_cells: 合并单元格填充策略，none|h|v|both（默认 v：垂直填充、水平留空）
        progress_callback: 进度回调 (msg, current, total)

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
                logger.info(f"  ○ {rel_path} (缓存)")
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
            progress_callback(f"转换进度: {i + 1}/{total} (✓{success_count} ○{skip_count} ✗{fail_count})", i + 1, total)

    if progress_callback:
        progress_callback(f"转换完成: {success_count} 成功, {skip_count} 缓存, {fail_count} 失败", total, total)

    return results