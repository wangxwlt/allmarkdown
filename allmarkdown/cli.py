"""allmarkdown 命令行入口。"""

import argparse
import sys
from pathlib import Path

from .core import convert_all, convert_to_md


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="allmarkdown",
        description="将 docx / pdf / xlsx / xls / txt 文件转换为 Markdown",
    )
    parser.add_argument("input", help="输入文件或目录路径")
    parser.add_argument("-o", "--output-dir", help="输出目录，默认为源文件所在目录")
    parser.add_argument("--add-toc", action="store_true", help="生成带 GitHub 锚点的目录")
    parser.add_argument("--keep-original-toc", action="store_true", help="保留 docx 原 Word 自动目录")
    parser.add_argument(
        "--fill-merged-cells", choices=["none", "h", "v", "both"], default="v",
        help="合并单元格填充策略: v=垂直填充+水平留空(默认), h=水平填充+垂直留空, both=都填充, none=都留空",
    )
    parser.add_argument("--force", action="store_true", help="强制重新转换，忽略缓存")
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.exists():
        parser.error(f"路径不存在: {input_path}")

    output_dir = Path(args.output_dir) if args.output_dir else None

    if input_path.is_file():
        md_path, _ = convert_to_md(
            input_path,
            output_dir=output_dir or input_path.parent,
            add_toc=args.add_toc,
            keep_original_toc=args.keep_original_toc,
            fill_merged_cells=args.fill_merged_cells,
        )
        print(f"已转换: {md_path}")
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
    print(f"转换完成: {ok} 成功, {bad} 失败")
    for r in results:
        if r["error"]:
            print(f"  ✗ {r['file_path']}: {r['error']}")
    return 0 if bad == 0 else 1


if __name__ == "__main__":
    sys.exit(main())