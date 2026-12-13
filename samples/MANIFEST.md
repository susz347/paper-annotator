# 使用自己的批注样本

日常生成直接使用 [写作与排版规则](../references/style-profile.md)，无需提供样本。本仓库不含原始论文、私人讲稿或逐段分析结果。

若要学习自己的风格，可将具有“左栏原文截图、右栏文字批注”结构的 Word 文件放在仓库外，在技能目录运行以下命令。

```bash
python scripts/analyze_table_annotations.py "/path/to/sample.docx" --out-dir "/path/to/analysis"
```

建议分别分析精读稿和汇报稿。`table_style.json` 汇总格式，`*.cells.json` 记录右栏结构，`*.narrative.json` 记录表格外的文字与图、公式位置。核对样本后再调整规则文件。分析结果包含样本原文，请勿随代码发布。
