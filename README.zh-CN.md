# allmarkdown

[![CI](https://github.com/wangxwlt/allmarkdown/actions/workflows/test.yml/badge.svg)](https://github.com/wangxwlt/allmarkdown/actions/workflows/test.yml)
[![License: AGPL v3 or later](https://img.shields.io/badge/License-AGPL%20v3%20or%20later-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-blue.svg)](https://www.python.org/downloads/)

> [Click here for the English version](README.md)

将 `docx` / `pdf` / `xlsx` / `xls` / `txt` 一键转换为 Markdown 的命令行工具与 Python 库。

可识别「第X条 / 第一章 / 1.1」等常见编号并还原为 Markdown 标题层级，表格竖线与换行会做转义，PDF 粗体/斜体/粗斜体可还原为 `**` / `*` / `***`。

## 为什么选择 allmarkdown

在本报告的 26 份样本（9 份合成样本 + 17 份真实样本）上，与 markitdown / pandoc / anydoc 对比：

| 指标 | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| 标题识别 F1 | **0.97** | 0.064 | 0.139 | 0.054 |
| 表格识别 F1 | **0.90** | 0.244 | 0.933 | 0.704 |
| 内容保真度 | **26/26** | 14/26 | 15/19 | 17/23 |

在本次评测的 26 项内容保真检查中，allmarkdown 全部通过（检查只覆盖 5 个合成样本中的预设项目，并不表示任意文档都能无损转换）；标题识别在本评测集上的精确率为 0.97、召回率为 0.97。

> 指标口径说明：内容保真度的分母因工具而异，pandoc（本评测中没有 pdf/xls 读取能力）与 anydoc（本评测中没有 txt 读取能力）仅在其可转换格式上的检查点计分。语义识别同理——格式不支持的样本不计入分母，但声明支持而转换失败的样本按漏检计；报告列出了各工具实际计分文件数。比如 pandoc 的表格 F1=0.933 只覆盖 14 个计分文件中的 7 个，因为它未处理 PDF。评测由 allmarkdown 开发者设计和运行，样本及规则与项目优化方向相关，结果应视为这组样本和当前口径下的参考，不是第三方结论，也不能外推到所有文档。

完整报告（格式支持矩阵、逐样本指标、运行速度）见 [docs/benchmark.zh-CN.md](docs/benchmark.zh-CN.md)。

## 背景

大语言模型（LLM）常以 Markdown 作为输入，标题层级可用于文档切分与信息提取。allmarkdown 的重点是尽量保留文档结构：除读取格式本身已有的结构外，也会结合编号模式、段落位置和版面线索推断标题层级。它对法规、标准和技术文档中常见的章节编号（中英文）做了适配，同时保留各格式自身可用的结构信息。

标题识别是启发式推断，目标是在召回真实标题的同时控制把正文、列表项误判成标题的情况；编号、短句形态、前后层级和版面证据共同参与判断。不同文档的排版差异仍会造成漏检或误检，评测报告列出了这些误差。

## 特性

- 支持 docx、pdf、xlsx、xls、txt 五种输入格式；具体格式与限制见下表
- 跨格式标题推断：共享编号识别和相对层级推断逻辑，覆盖中文结构词、英文结构词、数字/字母/罗马数字等常见编号；格式适配器再结合原生标题样式、段落位置或 PDF 字号、字重和版面线索判断
- 表格输出：Word 与电子表格读取原生表格/单元格；PDF 根据线条、文本对齐和单元格几何位置寻找表格区域，并对分栏、续表、合并表头等情况做结构整理。Markdown 表格中的竖线和单元格换行会转义；DOCX 表格中的合并单元格可选择填充策略
- 格式保留：DOCX 与 PDF 支持粗体、斜体等行内样式；DOCX 外部超链接保留 URL；PDF 支持双栏文本重建与重复页眉页脚过滤
- 简洁 CLI 与可编程 API

## 当前范围

- **标题与表格依赖文档结构**：DOCX/Excel 能读取文件内的结构；PDF 依赖可提取的文本层和页面图形信息，标题与表格识别属于版面启发式，不保证覆盖所有排版。
- **图像与 OCR**：不从图片中识别文字，也不支持扫描版 PDF 的 OCR 转换。页面中的图片本身不会作为 Markdown 图片内容完整导出。
- **代码与公式**：DOCX 的 `VerbatimChar` 行内代码样式可输出为反引号；通用代码块、公式和引用块没有专门的结构化转换支持。
- **测试范围**：公开基准是有限样本集，尤其不能代表所有扫描件、无边框 PDF 表格、复杂多栏排版或损坏文件。欢迎提交可复现样例和问题。

## 支持的格式

| 格式 | 依赖 | 说明 |
| --- | --- | --- |
| docx | python-docx | 段落、标题、表格、富文本、超链接 |
| pdf | pymupdf | 有文本层的文本与行内样式、双栏重建、重复页眉页脚过滤、基于页面几何线索的表格识别；不含 OCR |
| xlsx | openpyxl | 多 sheet、单元格值；公式读取计算结果（文件须已保存计算值） |
| xls | xlrd | 老式二进制电子表格及其 sheet/单元格 |
| txt | 无 | 标题层级推断 |

> 老式二进制 `.doc` 格式暂不支持。如需转换，请先用 Word/WPS 将文档另存为 `.docx` 后再转换。

## 安装

从 PyPI 安装：

```bash
pip install allmarkdown
```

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

### Docker

镜像内置 `allmarkdown` 命令行。把要转换的目录挂载进容器，参数里使用挂载后的路径：

```bash
docker run --rm -v "$PWD":/data ghcr.io/wangxwlt/allmarkdown:0.0.3 /data/文件.pdf -o /data/out
docker run --rm -v "$PWD":/data ghcr.io/wangxwlt/allmarkdown:0.0.3 /data/docs -o /data/markdown
```

镜像标签跟随发布版本（`0.0.3`、`v0.0.3`，另有 `sha-<commit>`）。若 `docker pull` 被拒绝，需在仓库的 Packages 设置里把该镜像可见性改为 Public。也可以本地构建：

```bash
docker build -t allmarkdown .
docker run --rm -v "$PWD":/data allmarkdown /data/文件.pdf -o /data/out
```

## 命令行用法

```bash
# 转换单个文件，输出到同目录
allmarkdown 文件.pdf

# 转换整个目录，输出到指定目录
allmarkdown ./docs -o ./markdown

# 查看帮助
allmarkdown --help

# 查看版本号
allmarkdown --version

# 模块入口，等价于命令行脚本
python -m allmarkdown 文件.pdf
```

命令行参数：

| 参数 | 说明 |
| --- | --- |
| `input` | 输入文件或目录路径（必填） |
| `--version` | 显示版本号并退出 |
| `-o`, `--output-dir` | 输出目录；单文件默认与源文件同目录，目录输入默认就地输出 |
| `--add-toc` | 生成带 GitHub 锚点的目录 |
| `--keep-original-toc` | 保留 docx 中原有的 Word 自动目录（默认跳过） |
| `--fill-merged-cells` | DOCX 表格的合并单元格填充策略：`v`（默认，纵向填充、横向留空）、`h`（横向填充、纵向留空）、`both`（全部填充）、`none`（全部留空）；对 xls/xlsx 不生效 |
| `--force` | 强制重新转换，忽略缓存 |

单文件和批量转换默认都将 `report.txt` 写入 `report.md`。如果同一目录中同时存在
`report.pdf` 和 `report.txt`，则分别生成 `report.pdf.md` 和 `report.txt.md`，
不改动原有的 `report.md`。如果去掉最后一个扩展名后，剩余文件名仍以受支持的
扩展名结尾，也会保留完整文件名以避免重名。例如，`report.pdf.txt` 生成 `report.pdf.txt.md`。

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

`convert_to_md(file_path, output_dir=None, add_toc=False, keep_original_toc=False, fill_merged_cells="v")` 返回 `(md_path, md_content)`：指定 `output_dir` 时 `md_path` 为写出的 Markdown 文件路径；未指定时不写任何文件，`md_path` 只是回显的源文件路径，并非输出路径。`md_content` 为 Markdown 文本：

| 参数 | 说明 |
| --- | --- |
| `file_path` | 源文件路径（`Path`） |
| `output_dir` | 输出目录；省略则不写文件，只返回内容 |
| `add_toc` | 生成带 GitHub 锚点的目录 |
| `keep_original_toc` | 保留 docx 原有的 Word 自动目录（默认跳过） |
| `fill_merged_cells` | DOCX 表格的合并单元格填充策略：`none` / `h` / `v` / `both`（默认 `v`）；对 xls/xlsx 不生效 |

`convert_all(input_dir, output_dir=None, force_reconvert=False, add_toc=False, keep_original_toc=False, fill_merged_cells="v", progress_callback=None)` 返回 `[{file_path, abs_path, md_content, error}, ...]`：

| 参数 | 说明 |
| --- | --- |
| `input_dir` | 源目录 |
| `output_dir` | 输出目录；省略则不写文件，只返回结果 |
| `force_reconvert` | 强制重新转换，忽略缓存 |
| `add_toc` | 生成带 GitHub 锚点的目录 |
| `keep_original_toc` | 保留 docx 原有的 Word 自动目录 |
| `fill_merged_cells` | DOCX 表格的合并单元格填充策略：`none` / `h` / `v` / `both`；对 xls/xlsx 不生效 |
| `progress_callback` | 进度回调，签名为 `(msg, current, total)` |

其中 `error` 为 `None` 表示转换成功。

## 许可证

[AGPL-3.0-or-later](LICENSE)。你可以使用、修改和分发本软件（包括商业用途），前提是遵守 AGPL 条款：分发本软件或修改版，或通过网络向他人提供修改版服务时，需按同一许可证提供相应源码（见许可证正文第 5、13 条）。完整条款见 LICENSE 文件。