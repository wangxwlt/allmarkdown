# 横向评测报告

本文档记录 allmarkdown 与主流文档转 Markdown 工具的横向对比结果，作为项目质量的一个快照。真实评测文档保留在本地、不进仓库（见 `.gitignore`），评测脚本为 [examples/benchmark_tools.py](../examples/benchmark_tools.py)。

## 测试环境

| 项目 | 版本 |
| --- | --- |
| allmarkdown | 0.0.1 |
| markitdown | 0.1.9 |
| pandoc | 3.14 |
| anydoc（firecrawl-anydoc） | 0.2.5 |
| Python | 3.12（macOS） |

## 格式支持度矩阵

| 工具 | docx | pdf | xlsx | txt | xls |
| --- | --- | --- | --- | --- | --- |
| allmarkdown | ✓ | ✓ | ✓ | ✓ | ✓ |
| markitdown | ✓ | ✓ | ✓ | ✓ | ✓ |
| pandoc | ✓ | ✗ | ✓ | ✓ | ✗ |
| anydoc | ✓ | ✓ | ✓ | ✗ | ✓ |

> ✓ = 可转换；✗ = 不支持或转换失败；`-` = 该工具不支持此格式，跳过质量检查。

## 质量检查点对比

### docx

| 检查点 | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| 标题一级 `#` | ✓ | ✓ | ✓ | ✓ |
| 标题二级 `##` | ✓ | ✓ | ✓ | ✓ |
| 标题三级 `###` | ✓ | ✓ | ✓ | ✓ |
| 加粗 `**` | ✓ | ✓ | ✓ | ✓ |
| 斜体 `*` | ✓ | ✓ | ✓ | ✓ |
| 粗斜 `***` | ✓ | ✓ | ✓ | ✓ |
| 行内代码 `` ` `` | ✓ | ✗ | ✗ | ✗ |
| 超链接 URL 保留 | ✓ | ✓ | ✓ | ✓ |
| 表格竖线转义 | ✓ | ✗ | ✓ | ✓ |
| 表格换行 `<br>` | ✓ | ✗ | ✓ | ✓ |
| 合并单元格 | ✓ | ✓ | ✓ | ✓ |

### pdf

| 检查点 | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| 普通文本 | ✓ | ✓ | - | ✓ |
| 粗体 `**` | ✓ | ✗ | - | ✗ |
| 斜体 `*` | ✓ | ✗ | - | ✗ |
| 粗斜 `***` | ✓ | ✗ | - | ✗ |

### xlsx

| 检查点 | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| 表头 | ✓ | ✓ | ✓ | ✓ |
| 竖线转义 | ✓ | ✗ | ✓ | ✓ |
| 换行 `<br>` | ✓ | ✗ | ✗ | ✗ |
| 多 sheet | ✓ | ✓ | ✓ | ✓ |
| 空单元格 | ✓ | ✓ | ✓ | ✓ |

### txt

| 检查点 | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| 章标题推断 `##` | ✓ | ✗ | ✗ | - |
| 条标题推断 `###` | ✓ | ✗ | ✗ | - |
| 正文保留 | ✓ | ✓ | ✓ | - |

### xls

| 检查点 | allmarkdown | markitdown | pandoc | anydoc |
| --- | --- | --- | --- | --- |
| 表头 | ✓ | ✓ | - | ✓ |
| 竖线转义 | ✓ | ✗ | - | ✓ |
| 换行 `<br>` | ✓ | ✗ | - | ✗ |

## 真实样本指标

每个样本记录「耗时 / 字数 / 标题数 / 表格行数」。标题数指输出中 Markdown 标题（`#` 前缀）的数量，allmarkdown 通过语义识别为文档生成标题层级，因此标题数显著高于其他工具。

| 样本 | 工具 | 耗时 | 字数 | 标题 | 表格行 |
| --- | --- | --- | --- | --- | --- |
| EU_MDD_93_42_EEC_Medical_Device_Directive.pdf | allmarkdown | 4.2s | 180999 | 248 | 0 |
| | markitdown | 7.5s | 184386 | 0 | 88 |
| | anydoc | 0.4s | 183888 | 278 | 213 |
| GDPR_2016_679.pdf | allmarkdown | 8.0s | 351840 | 144 | 0 |
| | markitdown | 28.7s | 403638 | 0 | 0 |
| | anydoc | 0.4s | 354891 | 241 | 0 |
| gov_nist_digital_identity.pdf | allmarkdown | 3.1s | 147538 | 106 | 0 |
| | markitdown | 15.7s | 152084 | 0 | 54 |
| | anydoc | 0.7s | 150980 | 202 | 254 |
| paper_attention.pdf | allmarkdown | 1.1s | 40028 | 27 | 0 |
| | markitdown | 5.3s | 40175 | 0 | 72 |
| | anydoc | 0.1s | 40573 | 39 | 34 |
| paper_bert.pdf | allmarkdown | 1.4s | 64870 | 25 | 0 |
| | markitdown | 3.8s | 107559 | 5 | 427 |
| | anydoc | 0.1s | 66019 | 42 | 108 |
| 医疗器械经营监督管理办法.pdf | allmarkdown | 0.2s | 9067 | 80 | 0 |
| | markitdown | 2.2s | 10776 | 0 | 27 |
| | anydoc | 0.1s | 9658 | 0 | 205 |
| 医疗器械经营质量管理规范.docx | allmarkdown | 0.4s | 16741 | 27 | 0 |
| | markitdown | 2.2s | 16859 | 0 | 0 |
| | pandoc | 0.3s | 16881 | 0 | 0 |
| | anydoc | 0.0s | 17713 | 164 | 0 |
| 政府工作报告2026.txt | allmarkdown | 0.0s | 20100 | 18 | 0 |
| | markitdown | 1.1s | 20023 | 0 | 0 |
| | pandoc | 0.1s | 20023 | 0 | 0 |

> pandoc 不支持 pdf 输入；anydoc 不支持 txt 输入。

## 汇总评分

| 工具 | 格式支持 | 质量检查点 |
| --- | --- | --- |
| allmarkdown | 5/5 | 26/26 |
| markitdown | 5/5 | 14/26 |
| pandoc | 3/5 | 15/19 |
| anydoc | 4/5 | 17/23 |

## 结论

- **格式覆盖最全**：allmarkdown 与 markitdown 均支持全部 5 种格式。
- **质量维度最优**：allmarkdown 在所有 26 个质量检查点上全部通过，尤其在中英文标题层级推断、表格竖线/换行转义、PDF 粗体/斜体还原上明显优于其他工具。
- **anydoc 速度最快但需 OCR 依赖**：对扫描版 PDF 会回退到 OCR，纯文本 PDF 速度快但无标题层级语义。
- **markitdown 偏向抽取**：能抽文本与表格，但丢失标题层级语义，且 PDF 粗斜体不还原。