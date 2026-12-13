# v3 计划格式

由阅读论文的助手填写语义和数据，生成器负责检查及排版。新任务用 version 3。以下是虚构的三页格式示例，图号、数值和裁剪框必须按实际论文替换。不要将示例语句直接写入交付物。

```json
{
  "version": 3,
  "mode": "report",
  "title": "论文原题",
  "meta": "中文短标题",
  "publication": {
    "date": "待确认",
    "venue": "待确认",
    "type": "期刊论文",
    "lookup": "offline",
    "extra": [{"label": "DOI", "value": "待确认"}, {"label":"JIF","value":"待确认"}],
    "sources": []
  },
  "header_block": [
    {"head":"研究问题","body":"先前方法遇到的具体困难。"},
    {"head":"方法与证据","body":"作者如何改进，以及实验支持的范围。"}
  ],
  "pages": [
    {"page":1,"label":"摘要 · 图 1","sections":[
      {"head":"框架图怎么读","body":["按照箭头定位第一步。","说明输出交给谁。"]}
    ]},
    {"page":2,"label":"图 2 · 保持能力","sections":[
      {"ref":"图 2","head":"图 2 跟踪了谁","body":"说明控制变量、指标定义及方向、基线、趋势、关键数字与局限。"}
    ]}
  ],
  "omitted":[{"pages":[3],"reason":"仅含参考文献"}],
  "lesson":[
    {"kind":"text","head":"背景","body":"简要交代原有方法的不足和接下来要解决的难点。"},
    {"kind":"figure","page":1,"ref":"图 1","clip":[50,80,540,260],"caption":"从左向右看清输入与输出。"},
    {"kind":"step","head":"第一阶段","page":1,"why":"交代动机。","body":["按顺序说清动作。","解释关键参数。"],"result":"交代输出及下一阶段为什么需要它。"},
    {"kind":"diagram","lines":["确定同一个观察对象","记录初始状态","在下一轮检查变化"],"caption":"每一步都在观察同一对象。"},
    {"kind":"math","page":2,"label":"式（1）","expr":["r = ",{"frac":[[{"sub":["A","0"]}," − ",{"sub":["A","t"]}],{"sub":["A","0"]}]}],"symbols":"A₀ 和 Aₜ 分别为基准值与时刻 t 的观测值。","meaning":"基准非零时，这个比值衡量相对下降幅度。"},
    {"kind":"example","head":"跟踪同一对象","body":"假设初始值为 100，后续变为 80，则相对降幅为 20%。"}
  ],
  "experiments":[{"priority":"必讲","page":2,"ref":"图 2","focus":"检验此前效果能否保持","metrics":{"准确率":"依条件"}}],
  "research":[{"head":"待验证的判断","body":["指出具体设计及其假设。","给出能验证该假设的对照方案。"]}]
}
```

## 字段和检查

- publication.lookup 默认联网，核实用 checked，部分核实用 partial，查询不可用或未能证实用 offline，用户禁止联网用 disabled。前两种提供 sources。每项含 name、url、accessed（YYYY-MM-DD），例如 name 为“中国计算机学会目录”，url 为实际查阅的 https 完整链接。extra 的已核实评级须在 value 写版次年份，并以 source 匹配 sources 中的 name，使用不同的来源名区分不同网页。无来源的评级标待确认。日期、平台、类型不可留空。
- 页码为整数。pages 按顺序，omitted 枚举省略的页码数组和理由，两者不重叠，合起来覆盖全篇。full 时 omitted 为空。sections 每项给 head 和 body，body 为字符串或字符串列表，标题不带竖线。多个实验可在同页分节。
- lesson 为有序数组，允许同类重复并自由交错。应有 text 和 step。step 的 why、result 各为一句自然过渡，body 为过程，page 为依据页，跨页补充出处写在段内。综述可设 lesson_heading 为“方法分类与阅读思路”，用 step 讲分类依据、内容和意义。每个实际阶段均应出现。适合时加 example、数学公式和教学图。
- 原图用 figure，clip 为 PyMuPDF 原页坐标点 [左,上,右,下]，先看对应区域。diagram 自动绘制 2–6 条单行内容的流程图。复杂自绘图用 {"kind":"image","file":"figures/demo.png","caption":"图注"}，路径相对计划。三种图都支持 width_cm，按版心限制等比缩放。辅助数值图注明假设。禁止把图片当公式。
- math.expr 使用字符串、数字、数组串接和嵌套对象，支持 frac[分子,分母]、sub[底,下标]、sup[底,上标]、subsup[底,下标,上标]、sum[下限,上限,表达式] 和 matrix 的二维数组，如 {"matrix":[[1,0],[0,1]]}。运算符直接用 Unicode，勿将 LaTeX 源码直接作为公式。公式过长拆为多行数学块。
- experiments 各项的 page 和 ref 必须对应 pages 中该页的同名 sections[].ref。priority 取必讲或选讲。metrics 的值为 ↑、↓、接近重训、依条件、无方向，后两类在右栏说明条件。无关键实验给空数组和 no_experiments_reason。优先使用图表正式编号。图表跨页、子图或扫描件无法按文本定位时，先目视校验，再在 figure 或实验项目写 visual_check，注明图注内容和位置。
- research 写有依据的思考，不设条数。确实证据有限，可说明还缺哪种验证。一般不用旧的 summary、conclusion、postscript，新版一律写入 lesson 和 research。
- 保留旧版无 version 或 version 2 的兼容入口，允许旧 postscript、caption 和多页并排。新版额外章节统一用 lesson，无需依赖旧格式。
