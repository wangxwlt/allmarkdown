"""allmarkdown command-line entry point."""

import argparse
import sys
from pathlib import Path

from . import __version__
from .core import convert_all, convert_to_md


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="allmarkdown",
        description="Convert docx / pdf / xlsx / xls / txt files to Markdown",
    )
    parser.add_argument("input", help="Input file or directory path")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument("-o", "--output-dir", help="Output directory; defaults to the source file's directory")
    parser.add_argument("--add-toc", action="store_true", help="Generate a table of contents with GitHub anchors")
    parser.add_argument("--keep-original-toc", action="store_true", help="Keep the original Word auto-generated TOC in docx")
    parser.add_argument(
        "--fill-merged-cells", choices=["none", "h", "v", "both"], default="v",
        help="Merged-cell fill strategy: v=fill vertically + leave horizontal blank (default), h=fill horizontally + leave vertical blank, both=fill all, none=blank all",
    )
    parser.add_argument("--force", action="store_true", help="Force re-conversion, ignoring the cache")
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.exists():
        parser.error(f"Path does not exist: {input_path}")

    output_dir = Path(args.output_dir) if args.output_dir else None

    if input_path.is_file():
        md_path, _ = convert_to_md(
            input_path,
            output_dir=output_dir or input_path.parent,
            add_toc=args.add_toc,
            keep_original_toc=args.keep_original_toc,
            fill_merged_cells=args.fill_merged_cells,
        )
        print(f"Converted: {md_path}")
        return 0

    results = convert_all(
        input_path,
        output_dir=output_dir or input_path,
        force_reconvert=args.force,
        add_toc=args.add_toc,
        keep_original_toc=args.keep_original_toc,
        fill_merged_cells=args.fill_merged_cells,
    )
    ok = sum(1 for r in results if not r["error"])
    bad = sum(1 for r in results if r["error"])
    print(f"Done: {ok} succeeded, {bad} failed")
    for r in results:
        if r["error"]:
            print(f"  ✗ {r['file_path']}: {r['error']}")
    return 0 if bad == 0 else 1


if __name__ == "__main__":
    sys.exit(main())