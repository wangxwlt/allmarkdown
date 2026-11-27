# allmarkdown

[![CI](https://github.com/wangxwlt/allmarkdown/actions/workflows/test.yml/badge.svg)](https://github.com/wangxwlt/allmarkdown/actions/workflows/test.yml)
[![License: AGPL v3](https://img.shields.io/badge/License-AGPL%20v3-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-blue.svg)](https://www.python.org/downloads/)

> [Click here for the English version](README.md)

将 `docx` / `pdf` / `xlsx` / `xls` / `txt` 一键转换为 Markdown 的命令行工具与 Python 库。

针对中文文档做了深度优化：自动识别「第X条 / 第一章 / 1.1」等编号并还原为 Markdown 标题层级，表格竖线与换行自动转义，PDF 粗体/斜体/粗斜体忠实还原为 `**` / `*` / `***`。

## 背景

大语言模型（LLM）以 Markdown 为输入时处理更高效，而标题层级是结构化文档最重要的信息之一——可以据此进行文档切分与信息精确提取。但现有文档转 Markdown 工具普遍无法很好地识别并保留标题层级，因此开发了 allmarkdown。

allmarkdown 提取标题的原则是「宁错勿漏」：多识别出一个标题可以事后修正，漏掉一个标题却很难被发现。

## 特性

- 5 种格式全覆盖：docx、pdf、xlsx、xls、txt
- 语义化标题层级：中文结构词（第X条、第X章）、英文结构词（Article N）、小数编号（1.1）、列举编号（一、/（1）/1、）自动映射为 `#` / `##` / `###`
- 表格转义：竖线 `|` 与换行 `<br>` 正确处理，合并单元格支持多种填充策略
- PDF 富文本：粗体 / 斜体 / 粗斜体、双栏布局、页眉过滤
- 简洁 CLI 与可编程 API

## 支持的格式

| 格式 | 依赖 | 说明 |
| --- | --- | --- |
| docx | python-docx | 段落、标题、表格、富文本、超链接 |
| pdf | pymupdf | 文本、富文本、双栏、页眉过滤 |
| xlsx | openpyxl | 多 sheet、合并单元格、公式值 |
| xls | xlrd | 老式二进制表格 |
| txt | 无 | 标题层级推断 |

> 老式二进制 `.doc` 格式暂不支持。如需转换，请先用 Word/WPS 将文档另存为 `.docx` 后再转换。

## 安装

从源码安装：

```bash
git clone https://github.com/wangxwlt/allmarkdown.git
cd allmarkdown
pip install .
```

开发安装（含测试依赖）：

```bash
pip install -e ".[test]"
```

## 命令行用法

```bash
# 转换单个文件，输出到同目录
allmarkdown 文件.pdf

# 转换整个目录，输出到指定目录
allmarkdown ./docs -o ./markdown

# 查看帮助
allmarkdown --help
```

命令行参数：

| 参数 | 说明 |
| --- | --- |
| `input` | 输入文件或目录路径（必填） |
| `-o`, `--output-dir` | 输出目录；单文件默认与源文件同目录，目录输入默认就地输出 |
| `--add-toc` | 生成带 GitHub 锚点的目录 |
| `--keep-original-toc` | 保留 docx 中原有的 Word 自动目录（默认跳过） |
| `--fill-merged-cells` | 合并单元格填充策略：`v`（默认，纵向填充、横向留空）、`h`（横向填充、纵向留空）、`both`（全部填充）、`none`（全部留空） |
| `--force` | 强制重新转换，忽略缓存 |

## Python API

```python
from pathlib import Path
from allmarkdown import convert_to_md, convert_all, SUPPORTED_EXTENSIONS

print(SUPPORTED_EXTENSIONS)  # 支持的后缀列表

# 单文件：返回 (输出路径, Markdown 文本)
md_path, markdown = convert_to_md(Path("文件.pdf"))

# 目录：逐个文件转换，返回结果列表
results = convert_all(Path("目录/"))
for r in results:
    if r["error"] is None:
        print(r["file_path"])
```

`convert_to_md(file_path, output_dir=None, add_toc=False, keep_original_toc=False, fill_merged_cells="v")` 返回 `(md_path, md_content)`，其中 `md_path` 为输出文件路径（未指定 `output_dir` 时为源文件路径）、`md_content` 为 Markdown 文本：

| 参数 | 说明 |
| --- | --- |
| `file_path` | 源文件路径（`Path`） |
| `output_dir` | 输出目录；省略则不写文件，只返回内容 |
| `add_toc` | 生成带 GitHub 锚点的目录 |
| `keep_original_toc` | 保留 docx 原有的 Word 自动目录（默认跳过） |
| `fill_merged_cells` | 合并单元格填充策略：`none` / `h` / `v` / `both`（默认 `v`） |

`convert_all(input_dir, output_dir=None, force_reconvert=False, add_toc=False, keep_original_toc=False, fill_merged_cells="v", progress_callback=None)` 返回 `[{file_path, abs_path, md_content, error}, ...]`：

| 参数 | 说明 |
| --- | --- |
| `input_dir` | 源目录 |
| `output_dir` | 输出目录；省略则不写文件，只返回结果 |
| `force_reconvert` | 强制重新转换，忽略缓存 |
| `add_toc` | 生成带 GitHub 锚点的目录 |
| `keep_original_toc` | 保留 docx 原有的 Word 自动目录 |
| `fill_merged_cells` | 合并单元格填充策略：`none` / `h` / `v` / `both` |
| `progress_callback` | 进度回调，签名为 `(msg, current, total)` |

其中 `error` 为 `None` 表示转换成功。

## 横向评测

与 markitdown / pandoc / anydoc 的完整对比（格式支持、质量检查点、真实样本指标）见 [docs/benchmark.zh-CN.md](docs/benchmark.zh-CN.md)。

## 许可证

[AGPL-3.0](LICENSE)。个人使用免费；商用或分发衍生作品需同样以 AGPL-3.0 开源。