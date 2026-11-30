# allmarkdown 横向评测报告

> [Click here for the English version](benchmark.md)

> **披露声明**：本报告由 allmarkdown 开发者编写，评测用例与 allmarkdown 的优化方向高度相关，结果对 allmarkdown 存在主场偏向，请勿视为第三方中立评测。allmarkdown 采用通用启发式规则（如「段首编号行 + 空行分隔」推断标题、真表网格检测表格），未针对具体测试文件做特殊分支处理；对照组工具（markitdown / pandoc / anydoc）的失分项是其客观行为，不受此偏向影响。评测脚本、真值与样本均已开放，可复现。

## 1. 概述

### 1.1 评测对象

本报告评测的是 allmarkdown 这一文档转 Markdown 工具，并将其与三款主流工具 markitdown、pandoc、anydoc 做横向对比。四款工具的定位详见「3. 被测工具」。

### 1.2 评测目的

量化 allmarkdown 在「文档转 Markdown」场景下相对主流工具的能力水平，识别优势与短板，为项目质量提供一份可复现的快照。评测分四个独立维度：

| 维度 | 度量方式 | 产出 |
| --- | --- | --- |
| 格式支持（准入能力） | 能否成功转换 | 支持度矩阵 + 支持数 |
| 内容保真 | 合成样本布尔检查 | 按能力分组计数 |
| 语义识别 | 真实样本真值对照 | 标题/表格精确率、召回率、F1 |
| 运行时长 | 全部样本总耗时 | 时长对比 |

### 1.3 评测方法

采用「合成样本检查 + 真实样本对照」两层设计：

- **合成样本**（9 个）：内容可精确预期，用布尔检查项验证某个特性是否被正确还原。
- **真实样本**（15 个）：用数量级真值（Ground Truth，GT）做标题识别与表格识别的精确率（Precision，P）/ 召回率（Recall，R）/ F1 值（P 与 R 的调和平均）对照。

### 1.4 评测脚本与产物

- 评测脚本：[examples/benchmark_tools.py](../examples/benchmark_tools.py)
- 真值文件：[examples/benchmark_gt.json](../examples/benchmark_gt.json)
- 转换产物：每次评测输出到 `examples/benchmark_output/<时间戳>/`

### 1.5 如何复现

真实评测文档因版权与体积原因不进仓库。如需复现，可按下列公开来源获取同类文档后放入 `examples/samples/real/`（合成样本可直接运行评测脚本生成）：

| 样本 | 获取方式 |
| --- | --- |
| EU_MDD_93_42_EEC_Medical_Device_Directive.pdf | 欧盟法规，在 EUR-Lex 检索「93/42/EEC」 |
| GDPR_2016_679.pdf | 欧盟法规，在 EUR-Lex 检索「2016/679」 |
| gov_nist_digital_identity.pdf | NIST 出版物，在 NIST 官网检索「SP 800-63-3」 |
| paper_attention / paper_bert / resnet / gan | 学术论文，在 arXiv（arxiv.org）按题名检索 |
| autogen_paper.docx | 学术论文（arXiv） |
| rfc2616 / rfc791 / rfc793.txt | IETF 标准，在 rfc-editor.org 下载 |
| 医疗器械经营监督管理办法 / 医疗器械经营质量管理规范 | 国家药品监督管理局（NMPA）官网 |
| 政府工作报告2026.txt | 中国政府网（gov.cn） |


## 2. 测试环境

| 项目 | 版本 |
| --- | --- |
| allmarkdown | 0.0.1 |
| markitdown | 0.1.9 |
| pandoc | 3.14 |
| anydoc（firecrawl-anydoc） | 0.2.5 |
| Python | 3.12.3（macOS） |

## 3. 被测工具

| 工具 | 定位 |
| --- | --- |
| allmarkdown | 本项目的评测对象，面向中文/法律/标准类文档，具备标题层级语义推断 |
| markitdown | 微软开源，偏向文本/表格抽取 |
| pandoc | 通用文档转换器，格式覆盖面广 |
| anydoc | 面向爬虫生态的文档解析，支持光学字符识别（OCR）回退与老式 .doc |

## 4. 测试用例

### 4.1 合成样本（9 个）

位于 `examples/samples/synthetic/`，由 [examples/benchmark_tools.py](../examples/benchmark_tools.py) 与 [examples/gen_messy_samples.py](../examples/gen_messy_samples.py) 生成。

| 样本 | 格式 | 覆盖的测试点 |
| --- | --- | --- |
| bench_docx.docx | docx | 三级标题、加粗/斜体/粗斜/行内代码、超链接、两个表格（竖线转义、换行、合并单元格） |
| bench_pdf.pdf | pdf | 普通文本、粗体/斜体/粗斜（分别用 hebo/heit/hebi 字体） |
| bench_xlsx.xlsx | xlsx | 表头、竖线转义、换行、多 sheet、空单元格 |
| bench_txt.txt | txt | 章标题推断、条标题推断、正文保留 |
| bench_xls.xls | xls | 表头、竖线转义、换行 |
| messy.docx | docx | 无 Heading 样式的手工编号标题、自动编号/项目符号列表、嵌套表格、特殊字符 |
| messy.pdf | pdf | 双栏、中文标题、编号混用（`1)` / `（一）` / `第1节`）、每页不同页眉 |
| messy.xlsx | xlsx | 合并单元格、公式、前导零、竖线/换行、超长文本 |
| messy.txt | txt | 无空行段落、缩进、编号混用 |

其中 `bench_*` 用于内容保真布尔检查；`messy_*` 为边界情况（corner case），主要用于语义识别的边界覆盖。

### 4.2 真实样本（15 个）

位于 `examples/samples/real/`，覆盖 PDF / docx / txt / xlsx 四类真实文档：

| 样本 | 格式 | 类别 |
| --- | --- | --- |
| EU_MDD_93_42_EEC_Medical_Device_Directive | pdf | 欧盟法规 |
| GDPR_2016_679 | pdf | 欧盟法规 |
| 医疗器械经营监督管理办法 | pdf | 中文法规 |
| 医疗器械经营质量管理规范 | docx | 中文法规 |
| 政府工作报告2026 | txt | 中文报告 |
| rfc2616 / rfc791 / rfc793 | txt | 技术规范 |
| paper_attention / paper_bert / resnet / gan / autogen_paper | pdf / docx | 学术论文 |
| gov_nist_digital_identity | pdf | 技术标准 |
| sample_spreadsheet | xlsx | 表格文档 |

## 5. 评测结果

### 5.1 格式支持度（准入能力）

**测试点**：验证各工具能成功转换哪些格式。对 6 种格式逐一转换，成功即视为支持。老式二进制 `.doc` 不生成样本实测，仅按各工具实际能力静态标注支持状态（allmarkdown、markitdown、pandoc 暂不支持，anydoc 支持）。

**结果**：

| 工具 | docx | pdf | xlsx | txt | xls | doc | 支持数 |
| --- | --- | --- | --- | --- | --- | --- | --- |
| allmarkdown | ✓ | ✓ | ✓ | ✓ | ✓ | ✗ | 5/6 |
| markitdown | ✓ | ✓ | ✓ | ✓ | ✓ | ✗ | 5/6 |
| pandoc | ✓ | ✗ | ✓ | ✓ | ✗ | ✗ | 3/6 |
| anydoc | ✓ | ✓ | ✓ | ✗ | ✓ | ✓ | 5/6 |

> ✓ = 可转换；✗ = 不支持或转换失败。`.doc` 列为静态标注。

### 5.2 内容保真

**测试点**：验证转换后内容是否被正确还原。用 5 个合成样本（bench_docx.docx、bench_pdf.pdf、bench_xlsx.xlsx、bench_txt.txt、bench_xls.xls）共 26 个布尔检查项，分 5 个能力组。检查项明细与所用样本如下：

| 能力组 | 检查项 | 测试样本 |
| --- | --- | --- |
| 标题层级（5 项） | 标题一级 `#`、标题二级 `##`、标题三级 `###` | bench_docx.docx |
| | 章标题推断 `##`、条标题推断 `###` | bench_txt.txt |
| 行内样式（7 项） | 加粗 `**`、斜体 `*`、粗斜 `***`、行内代码 `` ` `` | bench_docx.docx |
| | 粗体 `**`、斜体 `*`、粗斜 `***` | bench_pdf.pdf |
| 表格结构（11 项） | 表格竖线转义、表格换行 `<br>`、合并单元格 | bench_docx.docx |
| | 表头、竖线转义、换行 `<br>`、多 sheet、空单元格 | bench_xlsx.xlsx |
| | 表头、竖线转义、换行 `<br>` | bench_xls.xls |
| 链接（1 项） | 超链接 URL 保留 | bench_docx.docx |
| 正文保底（2 项） | 普通文本 | bench_pdf.pdf |
| | 正文保留 | bench_txt.txt |

> 内容保真只统计**工具能成功转换的格式**，分母随工具实际支持范围动态变化（如 pandoc 不支持 pdf，其行内样式分组只算 docx 的 4 项，故为 3/4；anydoc 不支持 txt，其标题层级分组只算 docx 的 3 项，故为 3/3）。

**结果**（N/M = 通过项数 / 该工具可转换格式的总项数）：

| 能力组 | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| 标题层级 | **5/5** | 3/5 | 3/5 | 3/3 |
| 行内样式 | **7/7** | 3/7 | 3/4 | 3/7 |
| 表格结构 | **11/11** | 5/11 | 7/8 | 9/11 |
| 链接 | 1/1 | 1/1 | 1/1 | 1/1 |
| 正文保底 | 2/2 | 2/2 | 1/1 | 1/1 |
| **合计** | **26/26** | 14/26 | 15/19 | 17/23 |

### 5.3 语义识别（标题与表格）

**测试点**：用全部 24 个样本（9 个合成 + 15 个真实）做数量级对照，评估各工具识别标题和表格的准确程度。

**真值（GT）来源**：直接来自原始文档本身（如文档目录、标题样式、原生表格结构），而非任何工具的转换结果，以确保对照公平。判定规则为：

- **标题**：文档目录条目视为标题事实；无目录的 PDF/docx 按大字或标题样式独立行判定；附录（ANNEX/APPENDIX）内部的编号条款标题（Section/条款/子条款级）与系统解析口径一致，均计入真值；txt 按段首编号行判定。文档主标题算 1 个一级标题；xlsx/xls 的 sheet 名算二级标题；PDF 元数据中的 Title 不算标题。
- **表格**：xlsx/xls 按 sheet 计；docx 按原生表格结构计；pdf 按真实表格网格计（排除页眉页脚装饰线）。

**计分方式**（标题与表格一致，基于「命中 / 漏检 / 多余」三类数量）：

- 命中 = `min(GT, 工具输出数)`：工具识别出的结果里与真值吻合的数量
- 漏检 = `max(0, GT - 工具输出数)`：真值里有、但工具没识别出来的数量
- 多余 = `max(0, 工具输出数 - GT)`：工具识别了、但真值里没有的数量（误报）
- 精确率 P = `命中 / (命中 + 多余)`，召回率 R = `命中 / (命中 + 漏检)`，F1 = `2·P·R / (P + R)`

**关于标题识别，allmarkdown 采取了「宁错勿漏」的设计取向**：宁可多识别出一些标题（容忍少量误报），也尽量不漏掉任何真实标题。因此其标题召回率接近满分，精确率相应有所牺牲。这一取向适合目录生成、全文检索等「宁可多、不可漏」的场景。

**结果——标题识别 P/R/F**：

| 工具 | 精确率 P | 召回率 R | F1 |
| --- | --- | --- | --- |
| allmarkdown | 0.87 | **0.99** | **0.93** |
| markitdown | 1.00 | 0.02 | 0.05 |
| pandoc | 1.00 | 0.03 | 0.07 |
| anydoc | 0.38 | 0.81 | 0.52 |

**结果——表格识别 P/R/F**：

| 工具 | 精确率 P | 召回率 R | F1 |
| --- | --- | --- | --- |
| allmarkdown | 0.85 | 0.72 | **0.78** |
| markitdown | 0.10 | 0.98 | 0.19 |
| pandoc | **1.00** | 0.50 | 0.67 |
| anydoc | 0.29 | 0.79 | 0.43 |

**结果——逐样本明细**（标题数 / 表块数，`✗` = 未转换）：

| 样本（格式） | GT 标题/表块 | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- | --- |
| bench_docx（docx） | 4 / 2 | 4 / 2 | 3 / 2 | 3 / 0 | 3 / 2 |
| bench_pdf（pdf） | 1 / 0 | 1 / 0 | 0 / 0 | ✗ | 4 / 0 |
| bench_txt（txt） | 5 / 0 | 5 / 0 | 0 / 0 | 0 / 0 | ✗ |
| bench_xls（xls） | 2 / 1 | 2 / 1 | 1 / 1 | ✗ | 0 / 1 |
| bench_xlsx（xlsx） | 3 / 2 | 3 / 2 | 2 / 2 | 2 / 2 | 2 / 2 |
| messy.docx（docx） | 3 / 2 | 3 / 1 | 0 / 1 | 0 / 0 | 0 / 1 |
| messy.pdf（pdf） | 7 / 0 | 7 / 0 | 0 / 0 | ✗ | ✗ |
| messy.txt（txt） | 3 / 0 | 3 / 0 | 0 / 0 | 0 / 0 | ✗ |
| messy.xlsx（xlsx） | 2 / 1 | 2 / 1 | 1 / 1 | 1 / 0 | 0 / 1 |
| EU_MDD（pdf） | 111 / 0 | 107 / 0 | 0 / 10 | ✗ | 278 / 34 |
| GDPR_2016_679（pdf） | 126 / 0 | 126 / 0 | 0 / 0 | ✗ | 241 / 0 |
| autogen_paper（docx） | 4 / 1 | 4 / 1 | 3 / 1 | 3 / 1 | 4 / 1 |
| gan（pdf） | 13 / 2 | 13 / 1 | 0 / 26 | ✗ | 22 / 3 |
| gov_nist_digital_identity（pdf） | 46 / 8 | 46 / 14 | 0 / 16 | ✗ | 202 / 33 |
| paper_attention（pdf） | 26 / 4 | 26 / 2 | 0 / 13 | ✗ | 39 / 3 |
| paper_bert（pdf） | 32 / 8 | 30 / 0 | 5 / 134 | ✗ | 42 / 16 |
| resnet（pdf） | 14 / 14 | 14 / 13 | 0 / 228 | ✗ | 23 / 6 |
| rfc2616（txt） | 252 / 0 | 316 / 0 | 2 / 0 | 1 / 0 | ✗ |
| rfc791（txt） | 19 / 0 | 24 / 0 | 0 / 0 | 0 / 0 | ✗ |
| rfc793（txt） | 30 / 0 | 83 / 0 | 0 / 0 | 0 / 0 | ✗ |
| sample_spreadsheet（xlsx） | 3 / 2 | 3 / 2 | 2 / 2 | 2 / 2 | 2 / 2 |
| 医疗器械经营监督管理办法（pdf） | 80 / 0 | 80 / 0 | 0 / 10 | ✗ | 0 / 22 |
| 医疗器械经营质量管理规范（docx） | 11 / 0 | 11 / 0 | 0 / 0 | 0 / 0 | 164 / 0 |
| 政府工作报告2026（txt） | 18 / 0 | 18 / 0 | 0 / 0 | 0 / 0 | ✗ |

### 5.4 运行时长

**测试点**：统计各工具处理全部样本（9 个合成 + 15 个真实）的总耗时，作为性能参考。

**结果**：

| 工具 | 总耗时 |
| --- | --- |
| allmarkdown | 51.5s |
| markitdown | 81.2s |
| pandoc | 3.7s |
| anydoc | 1.9s |

> anydoc 最快，但对不支持的格式（txt）直接快速失败、纯文本 PDF 不做 OCR 回退；pandoc 次快，但不处理 PDF；allmarkdown 与 markitdown 处理全部格式，耗时相对较长。

## 6. 结论

- **格式覆盖**：allmarkdown 与 markitdown 均支持 5/6（仅缺老式 .doc）；pandoc 缺 pdf/xls/.doc 仅 3/6；anydoc 支持 .doc 但缺 txt。
- **内容保真**：allmarkdown 26/26 全通过，是唯一能完整还原标题层级、行内样式、表格结构与链接的工具；markitdown 与 pandoc 均在行内代码、表格换行/竖线转义、txt 标题推断上失分。
- **语义识别**：allmarkdown 标题召回率 0.99、F1=0.93，表格 F1=0.78，综合最优；markitdown/pandoc 几乎不识别标题（召回 0.02/0.03），markitdown 表格误检严重（P=0.10）；anydoc 标题/表格均大量误检（多余项多）。
- **标题识别的「宁错勿漏」取向**：allmarkdown 以召回率优先，换来近乎零漏检，代价是精确率 0.87（少量误报）；适合「宁可多、不可漏」的场景。
- **运行时长**：allmarkdown 51.5s，慢于 pandoc/anydoc 但快于 markitdown（81.2s）；考虑到其处理全部格式且语义输出更完整，性价比可接受。
- **待改进**：allmarkdown 表格召回率（R=0.72）低于 pandoc/anydoc，主要受 resnet、paper_bert 等复杂 PDF 真表漏检影响；标题精确率（P=0.87）受 rfc2616/rfc793 等 txt 的过度标题推断影响。
- **当前侧重**：allmarkdown 当前主要优化标题层级；代码块、公式、引用等特殊格式尚未做针对性处理，将在后续版本中优化。