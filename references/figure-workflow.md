# 图表执行说明

## 先判断是否需要提醒

不在简介、口播或常规改稿中列举环境。只改文字或图题时跳过此流程。由 Skill 根据原稿、数据和指定交付物选择图种，脚本只接收已选定的类型。先用同一 Python 解释器运行下列预检，仅在确有需要时转述结果。

```text
python scripts/figures.py line --plan
python scripts/figures.py compare --engine origin --plan
python scripts/figures.py table --verify --plan
```

1. 只需通用图片且本地已有合适路径，直接制作，不逐项汇报未选中的程序。可优先指定 python 或 xml，避免启动不必要的桌面程序。预检仅查模块、可执行文件或 COM 注册，不能证明授权有效。
2. 原生工程、指定软件、桌面渲染或保存依赖特定环境时，执行前用一句话告知用途与实际条件。示例“这次要保留可编辑的 .opju 工程，需要已激活的 Origin。当前检测到程序，还要确认许可可用。”
3. 缺少依赖、许可未激活、启动超时、导出失败或实际文件缺失时，及时说明影响与下一步。示例“工程没有保存成功。当前可以先交付曲线图和数据，激活后才能补齐原生工程。”若用户未限定工具且替代路径满足要求，可用新目录继续。用户点名的软件或原生格式必须显式传 --engine，不得自动替换、改后缀或把预览当成工程。保留已生成文件，不重复启动待激活程序，不代为注册或购买。
4. 环境检查通过后再运行。脚本返回非零时读具体错误，区分源数据、权限、程序依赖和版面问题。不要把所有失败都解释为缺软件。只有确需用户处理时才提问。禁止把数据发送到在线转换服务。
5. 可用的专用技能按环境清单查找并先读其 SKILL.md。技术路线与分支流程可用 4drawio，复杂曲线与工程可用 originplot 或 matlab，文稿处理用 documents。没有相应技能时使用下方脚本。不要把建议或手写的源文件描述为已启动相应程序。

## 输入与执行

使用 Python 3.10+，从本 Skill 根目录执行。每次给出新的输出目录。示例中的路径要替换为当前工作区的真实文件。输入与用户要求不明确时先核对原图、单位和源数据，不从截图编造数值。

```text
python scripts/figures.py flow steps.txt --out work/route
python scripts/figures.py model shapes.json --out work/model
python scripts/figures.py line series.csv --ylabel "位移 (mm)" --out work/line
python scripts/figures.py compare series.csv --engine origin --out work/compare
python scripts/figures.py heatmap grid.csv --ylabel "时间 (s)" --out work/map
python scripts/figures.py panel photo.png --other model.png --out work/panel
python scripts/figures.py table scores.csv --caption "表 2 误差对比" --out work/table
python scripts/figures.py line series.csv --engine python --docx draft.docx --anchor "[[FIGURE]]" --caption "图 3 位移响应" --width 145 --verify --out work/proof
```

- line 和 compare 接受 UTF-8 CSV，首行表头，首列横坐标，后面 1–6 个数值序列，至少两行。保留输入顺序，缺失值先回查。compare 默认多曲线比较。heatmap 首格是横轴名，其余表头为列标签，首列为行标签，内部为数值矩阵。对规则网格按行列等距绘制，非均匀网格或真实等值线需按实际物理坐标定制。
- flow 接受每行一个短标签的纯文本，2–12 个节点，只画单链。复杂分支使用专用技能并保留连线语义。model 接受 JSON，例如 `{"shapes":[["box",5,38,33,62,"A"],["arrow",33,50,65,50,""],["ellipse",65,32,86,68,"B"]]}`。box、ellipse 用左上和右下角，line、arrow 用起终点。坐标相对画布宽高各自为 0–100，原点左上，非等比例物理坐标。力学图核对方向、约束、量纲和标注。
- panel 接受两张本地位图，先准备好照片和模型图。左右保持比例，标签独立。PPTX 中两幅图可移动，位图内部不能直接改线条。table 读取矩形 CSV，首行为表头，创建 Word 原生三线表。多层表头另行合并并检查分页。
- 传 --caption 时生成 revision.docx。指定 --docx 时仅在副本中替换唯一独立占位段，保留原稿。只有现有图或无占位段时，先在工作副本中定位并准备占位，保留原图和图题引用关系。不要将多栏、浮动对象、域或表格中的复杂对象强行转换成占位段。新题注是静态文本，原稿使用编号域时须保留原域并去掉重复题注。
- --verify 由本机 Word 导出 revision.pdf，检查题注唯一性和同页图片或表头。仍须渲染查看实际对象和相邻页，查错配、遮挡、空白、断行及交叉引用。不能渲染时在用户允许的范围内去掉此选项另做副本，并注明未验页。

## 内部适配与依赖

按任务使用已有环境，缺什么再提示什么。完整探测命令为 `python scripts/figures.py check`。桌面 COM 路径需要 Windows、pywin32 及对应程序。仅对可信本地输入运行，避免在用户正在编辑的工程中操作。

| 路径 | 条件及交付 |
|---|---|
| python / xml | numpy、matplotlib 3.6+。输出 PNG、PDF、SVG。xml 另写可编辑 drawio，预览为独立绘制，需核对源图。 |
| drawio / visio | 前者查 PATH 或 DRAWIO_EXE，导出 PNG、PDF 和 drawio。后者通过 Visio 自动化创建 VSDX 和 PNG。 |
| matlab / origin | MATLAB_EXE 或 PATH 中的 matlab，使用批处理生成 FIG、PDF、PNG，保留脚本与输入。Origin 另需 originpro、OriginExt 和已激活的许可，保存 OPJU 和 PNG。 |
| illustrator | 另需 Python 绘图依赖及 Pillow，导入生成的 SVG 并另存 AI。须复查字体与位图链接。 |
| pptx / powerpoint | python-pptx 和 Pillow 创建双图源稿。后者调用 PowerPoint 导出 PNG 和 PDF。仅生成 PPTX 时不需要桌面程序，加题注时另需 Python 绘图预览。 |
| docx / word | python-docx 创建文稿和表格。可选的桌面验页需要 Word 和 PyMuPDF。 |

执行后核对图例顺序、颜色和线型、字体及单位、坐标方向、缩放后字号和线宽。按原模板调整，检查原生文件能否重新打开。输出目录中的 spec.json 含源数据，勿直接公开或混入对外稿件。仅交付本轮要求的源文件、必要数据与预览。
