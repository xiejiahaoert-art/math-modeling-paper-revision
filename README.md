# 数学建模论文修改

[五段改稿示范](references/coaching.md) · [逐项修改与验收](references/revision.md) · [博士论文排版样例](examples/doctoral-layout/README.md) · [五段排版口播](examples/doctoral-layout/narration.md)

## 先改一句

**初稿第 5 页**

> 图 2 给出两轴对齐结果。

**结合第 6 页图 2 和图 3 的改写示例**

> 校时前，两套观测在两个坐标方向上的峰谷均有错位。校时后，共同覆盖时段内的峰谷基本重合。结合图 3 的残差量级，可以判断，在本组无噪观测中，两套位置记录统一到同一时标后已高度一致。

“本组无噪观测”这几个字值得保留。第一问的图能说明时间对齐的效果，含噪条件下的融合精度仍要由第二问的留出验证和仿真实验回答。

## 按修改对象查证

| 想查什么 | 到哪里找 |
| --- | --- |
| 老师说过什么，后来又改过几次 | [五段录音时间线](references/recording-map.md) · [11 组对话、79 轮记录](references/dialogues.md) |
| 哪一版开始改行距、分段、字距与注释 | [40 条版本记录](references/versions.csv) · [24 份正文 Word 的 308 组参数样本](references/style-history.csv) |
| 终版某一段的真实设置 | [7,181 段逐段明细](references/paragraph-detail.csv) · [字形、字距、上下标](references/font-detail.csv) |
| 图表具体补了哪句话 | [逐图逐表改写和文献用途](references/evidence.md) · [题注和解读位置](references/caption-check.csv) · [表格列宽、边线和内边距](references/table-layout.csv) |
| 旧式号现在变成了什么，引用指到哪里 | [77 个公式对象与式号](references/equations.csv) · [79 处引用与 PDF 跳转页](references/crossrefs.csv) |
| 图片和附录是否对应支撑包 | [13 张图片逐项核对](references/image-check.csv) · [31 个模块逐行核对](references/module-check.csv) |

[终版差异与待核对项](references/audit.md) · [修订沿革](references/history.md) · [Word 版式对比](references/layout.md) · [段落参数](references/paragraphs.csv) · [逐页对照](references/page-map.md) · [双向页码索引](references/page-index.csv)

## 选对样例

建模论文可查 Word 的实际样式和局部例外。博士论文只保留匿名扫描几何数据，适合练习判断缩进、留白、公式和题注的位置。两份稿件各用自己的格式要求。

## 检查自己的稿件

> 请用 $math-modeling-paper-revision 对照初稿和我最新改过的 Word，检查老师提到的第二问图表。先定位图表，再指出哪些判断已有数据支持，哪些还缺证据。给出可以直接替换的段落，暂时保留原文件。

[Skill 使用说明](SKILL.md) · [检查 Word 结构](scripts/inspect_docx.py) · [导出逐段参数](scripts/export_layout.py)
