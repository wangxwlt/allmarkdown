# allmarkdown

将 `docx` / `pdf` / `xlsx` / `xls` / `txt` 一键转换为 Markdown 的命令行工具与 Python 库。

针对中文文档做了深度优化：自动识别「第X条 / 第一章 / 1.1」等编号并还原为 Markdown 标题层级，表格竖线与换行自动转义，PDF 粗体/斜体/粗斜体忠实还原为 `**` / `*` / `***`。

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

## Python API

```python
from allmarkdown import convert_to_md, SUPPORTED_EXTENSIONS

print(SUPPORTED_EXTENSIONS)  # 支持的后缀列表

ok, markdown = convert_to_md("文件.pdf")  # 单文件
ok, markdown = convert_to_md("目录/")      # 整个目录，合并输出
```

## 横向评测

与 markitdown / pandoc / anydoc 的完整对比（格式支持、质量检查点、真实样本指标）见 [docs/benchmark.md](docs/benchmark.md)。

## 许可证

[AGPL-3.0](LICENSE)。个人使用免费；商用或分发衍生作品需同样以 AGPL-3.0 开源。