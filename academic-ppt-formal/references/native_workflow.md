# 原生制作

Python 3.10+。将本技能 scripts 的绝对路径 S 加入 sys.path。p 为原生页，box 为 (x,y,w,h)，单位 pt。

## 先查材料再调用

运行 `python -B -X utf8 "<S>/run.py" design` 查看[部件表](#按用途选部件)。用 --task 加用途键或中文关键词查参数，用 --api 模块.函数 查详解。--paper 文件.pdf 查图表和引用页，--focus 按词筛选。--prose 可指定 background、strategy、mechanism、contribution 或 sketch 定位原句。取材已有索引时直接回原页核对。

## 从解释到构图

- studio.states 的 items 给 (短条件, 绘制函数, 短观察)。studio.aligned_panels 等高放图，用返回对象的 left.pt、width.pt 对齐图题。核对物理比例尺。
- studio.table_widths 按字宽分列，equal 列序从 0 起。p.table 标红按行名和列名定位。
- studio.explain(p,box,items) 逐项给整句或含 text 的字典。支持 marker、bold_prefix 和 highlight，前缀与强调不相交。紧跟同宽组题或主、分题签默认 `align="top"`，独立图旁默认 `"center"`。gap 默认 12 pt。共同解释可用 [compact](layout_metrics.md)。WPS --fit 按实高重排，跨栏对齐单独定位。

## 按科研关系组合区域

[native](research.md#从科学关系直接绘制) 内用 linked_sections(p,box,parts)。每区给 (题名可空,权重,draw)，draw 接收 (p,box)。axis 默认 y，左右用 x。题名默认 section，仅画主签。可追加第四项 role，开放标题用 open。多图见 [evidence_band](#逐组构图)。

studio.flow 每列传 (role, 节点名列表)，跨列、反馈用 flow_link。native 的 edges 对应节点原文。独立用 studio.Talk 时以 d.page(页眉, 总述或None, 页注) 新建页面，在 p.area() 绘制后 d.save(路径)。

## 单个部件与同级题签

studio.labels(p, [(x,y,w), ...], 题名列表, role=用途) 统一同级外观，返回原生节点。peers 传 (x,y,w,h) 列表，可设 frame=True，返回题下内容区。role 按[层级表](authoring.md#题签与关系标记)选，嵌套用 parent 指明上级用途或样式。签放不下就扩区或精简。

stages 用于有先后的短阶段，普通浅色步骤用 process。图上同号用 note_rows，方号传 square=True。

- 配套版与通用版为 960 × 540 pt。p.area() 按总述分配正文，用灰条时传 summary=True 预留底栏。[自带模板](templates.md#自带模板正文实施)按实际可用区定位。grid 的 cell 从 0 编号，可跨行列。p.slide 是原生幻灯片。
- p.text(角色,文字,x,y,w,h=None) 支持 center=True、highlight=正文中唯一的原词、bold_prefix=段首。自然折行，正文可用换行符分行。p.panel(题名,x,y,w,h) 画框和顶签。p.picture(路径,x,y,w,h) 等比居中。p.arrow(x,y,w,h) 画宽箭头。图下带箭头的正文结论用 p.finding(结论,x,y,w,highlight=重点)，跨组灰条用 p.summary。
- figure(p,区域,图片路径,title=主分区题,finding=短发现,note=解释) 等比放图。后三项可省。title 用深色主签，与 note 同用时默认加框，frame 可调整。需要特殊构图时用 p.picture 配原生线条和标记。
- p.table(含表头的二维字符串数组,x,y,各列宽数组,总高,emphasize=[(行名,列名)]) 按首列名和表头原文定位，可再带格内数值。重名时用 (行号,列号,单元格文本)，行列从 1 起且含表头。bars 的 categories 为类别列表，series 为 [(系列名,数值列表)]，fmt 指定数字格式。旧稿沿用[现成组合](native_story.md)。

## 从原句到图

studio.Sketch 以左上为原点。line 支持 arrow、dash，path 填色即闭合，arc 向右为零度、正角向上。部件名唯一。对照图可用 base.copy().change(name, points=coords) 局部修改，保持画布与比例。

annotated 的 items 为 ((x,y),短题,说明) 列表，成对编号预留直径 36 pt。符号用 v.symbol。密排时 correspondence 的 art 列可传 sketch.view。移动主图后核对符号和编号。

## 主图与标注

locate_region 用未旋转、未翻转、未二次裁剪的图。注意[框选与放大坐标](research.md#加工与组合)不同。多处纵向放大给 (bounds, 条件, 观察)。核对比例尺、方向、误差、图例和裁边。

diagrams.aligned_traces 用于共轴原理示意，line 按节点、step 按区间给高度。定量结论用原图或真实数据。

## 正文取舍和返工

design --draft 文件.pptx 查看可提取的文字、数据和图表提示，加 --basis 原段.txt --page 实体页码 可对照原文。图中关系和讲解效果直接看实页。

## 按用途选部件

按实际关系选用，可组合。

|用途键|要表达的关系|可组合的部件|
|---|---|---|
|regions|独立证据分组、栏宽分配、跨组结论|research.spread research.group research.native|
|labels|题签、填充、分框、上下级标题|studio.labels studio.peers studio.open_heading studio.linked_sections|
|detail|全图到局部放大、框选、点位标注|research.guide research_layout.zoom_pair studio.locate_region studio.feature_pin|
|focus|多处放大、读数参照和引线定位|research_layout.focus_stack studio.axis_guides evidence_parts.point_to|
|match|多图与同名表列、图下读数|studio.matched_evidence research_layout.column_readings evidence_parts.readings|
|aligned|共轴趋势、等高对读、共用装置|whole_page.shared_plots studio.aligned_panels research_layout.panel_row research_layout.linked_panels|
|text|公式、推导、变量与图旁解释|research_layout.equation_reading research_layout.calculation_row studio.explain|
|process|步骤、流程、分支汇合与连接线|studio.flow studio.stages evidence_parts.process evidence_parts.flow_link|
|effects|过程和并列后果、总量分解|studio.path_effects evidence_parts.partition|
|sketch|定义、原理示意、同底图对照与编号|studio.Sketch diagrams.annotated diagrams.aligned_traces|
|dense|图表逐行对齐、表格列宽、分隔线|studio.correspondence research.row_readings studio.table_widths evidence_parts.divider|
|background|背景与缺口、各图独立发现|studio.evidence_band studio.correspondence|
|strategy|研究思路与多段分区|studio.linked_sections studio.grid studio.flow|
|mechanism|同图多项解读、竞争机制|studio.shared_evidence evidence_parts.mechanism_pair|
|contribution|贡献、局限、改动对读|studio.correspondence studio.matched_evidence|
|test|同一解释的多种检验|studio.linked_sections studio.evidence_band|
|state|离散状态、交叉条件、小图矩阵|evidence_parts.category_grid evidence_parts.comparison_matrix studio.states|
|compare|条件对照、组内差、跨情境变号|research.contrast visual_data.contrast visual_data.compare_points visual_data.paired_differences studio.Page.table|
|bars|柱图、配对柱图、整页柱图|evidence_parts.bars evidence_parts.paired_bars whole_page.direct_bars|
|trend|曲线、轨迹与原始散点|research.trajectory visual_data.trend composition.scatter|
|uncertainty|范围、区间误差与阈值|composition.twin_ranges evidence_parts.interval_plot evidence_parts.threshold_plot|
|figure|原图分区、图题、编号说明|studio.figure studio.figure_title whole_page.figure_keys evidence_parts.note_rows|

## 实页与回读

research.produce 已调用 proof。其他新稿用 `python -B -X utf8 "<S>/proof.py" 初排.pptx 新目录 --engine wps --fit`。--fit 用 WPS 实测并另存调整副本。局改、只查看或用 LibreOffice（--engine office）时去掉 --fit。file 模式无实页，不能定稿。

用 `report.json` 的 file、sha256 确认实稿。保留同版 .layout.json，原记录丢失或不符时找回或重建。按登记回读字号、字体、行距和项目符号。表格强调与登记不符会阻断，标红行与旁文不符只提示。

按[入口](../SKILL.md#复核与交付)先看 screen，再逐页看初检目录的全尺寸 PNG，含隐藏页。用已有的 reading-review.md 对照强调、收束和展示重点。回到[实图与原件](tools.md)核实样式差异、未匹配项及备注独有读数，另查[题签与裁边](technical_validation.md)、组合和图表工作簿。内存试改仅覆盖顶层非空文字、表格非空单元格和已有备注，按需用 [WPS 抽验](diagnostics.md)。改稿后换新目录复核。

## 共同坐标

共轴比较核类别、参照、单位及复算依据。见[样式迁移](style_transfer.md)、[间距测量](layout_metrics.md)、[检查工具](diagnostics.md)。

## 图内定位和证据分组

scatter、trend 用 marks 指定实测点，重复 x 时给 (x,y)。studio.feature_pin 可按最终裁图的像素、比例或实测坐标轴定位。tip 用页内 pt。避开数据和图例。

## 逐组构图

evidence_band 按原图比例和文字实宽分配。每项给 title、art 和 finding，自绘用 draw(p,区域) 替代 art。默认 subtopic，独立主分区传 `role="section"`，需围合时传 frame=True。
