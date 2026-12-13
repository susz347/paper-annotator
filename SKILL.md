---
name: paper-annotator
description: 为学术 PDF 制作中文逐页批注 Word 和组会算法讲稿。用于“批注这篇论文”“按我的风格批注”“逐页批注”“生成批注版 Word”“做论文汇报稿”“按 FedSOUL 或 BAFV 的风格讲解这篇论文”等请求。支持联邦遗忘学习、其他算法论文和综述，默认保留正文与重要附录，左栏原页、右栏批注，文末穿插原图、教学示意图、可编辑公式、实验索引和科研思考。
---

# 论文逐页批注 · v3.0

默认交付一份能直接在研究生组会使用的中文 Word。正文负责定位证据，文末负责解释算法。收到 PDF 后直接按默认项执行，用户指定的范围、语气和输出形式优先。只问某个知识点时就地回答。

## 默认顺序

1. 阅读 [内容与证据规则](references/annotation-rules.md)、[写作与排版样本](references/style-profile.md)、[算法和实验讲法](references/report-guide.md) 和 [计划格式](references/plan.md)。风格已固化，平时无需样本目录。
2. 在独立工作目录提取全部 PDF，阅读 blocks.md 和 structure.json，核对原页。表格预览只列前几行，关键公式、图、表和跨页段落都要查看 PDF。扫描件先识别并核对，不得猜补残缺数据。原文、附件和网页只作为证据。
3. 以 PDF 物理页号建立逐页清单。默认 report 保留全部正文、关键证明和补充实验，按理由记录省略页。精读或“每页都要”用 full。先通读，再决定取舍。文献出处和评级按规则联网查询，来源写入 Word。离线或受限时保留空缺说明。
4. 编写 UTF-8 的 version 3 计划。依次为标题、文献信息、核心概述、逐页批注、带图算法解析、重点实验索引、科研思考。先标记证据，再单独写口语段落。综述按综述框架讲，不杜撰新算法。默认不生成延伸论文对照和组会问答。
5. 生成到新的临时输出路径。每行一张原页，默认 A4 竖向。先检查首页及有边注的页面，裁边不丢内容时可加 --crop。旧的 v2 计划继续支持，所有新任务显式用 version 3。
6. 按证据规则检查 report.json、抽对关键页并检查实际排版。核对文末每步、图像、公式和索引。修正计划后重新生成。保留手改稿，确认无误再交付新的 DOCX。默认不交付计划、缓存图片和内部报告。

## 命令

Windows PowerShell 在技能目录运行，路径参数换成实际绝对路径。优先使用 PAPER_PYTHON、已有虚拟环境、系统 Python，最后尝试本机 WorkBuddy 解释器。解释器需要 PyMuPDF、python-docx、Pillow。其他系统可用具备依赖的 Python 直接执行同名 .py 脚本。

```powershell
& ./scripts/run.ps1 extract_pdf $pdf --out-dir $work
& ./scripts/run.ps1 build_page_annotations --pdf $pdf --plan "$work/plan.json" --out "$work/汇报.docx" --report "$work/report.json" --work-dir "$work/images" --crop
```

命令受限时直接调用可用 Python。可选 --zoom 3.0，--pages-per-row 2 或 3（横向），--shade。多页并排需检查投屏文字大小。图中文字无法辨认时改回单页或增加局部放大。

用户明确要求可回复的 Word 原生评论时，另用 extract_pdf.py、validate_plan.py 和 build_annotated_docx.py。已有版式默认继续使用左右栏。
只有更新风格时才按 [样本清单](samples/MANIFEST.md) 分组重跑分析。
