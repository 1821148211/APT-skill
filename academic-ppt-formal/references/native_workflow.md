# 可编辑原生稿从制作到验收

按下表选一行。熟悉环境可先看[正文与部件](#按内容组合原生部件)，保存时查[对象登记](#每页怎样登记)。首次使用查[环境](#第一次运行)与[完整示例](#一个能运行的正文示例)。所有模板共用正文部件，原件与校验分开。一般任务不依赖特定学校的模板。自带模板沿用原件主题，只有受保护蓝稿需要对应外置原件。

| 使用条件 | Python 构造 | 合并检查的 `--mode` |
| --- | --- | --- |
| 无指定模板，正文节选 | `Deck(portable=True)` | `portable` |
| 无指定模板，完整报告 | `Deck("实际标题", portable=True)`，可选 `kicker`（报告类型）、`presenter`、`affiliation`、`date`、`cover_notes`（封面讲稿） | `portable` |
| 受保护正文 | `Deck()` | `sample` |
| 受保护整稿 | `Deck("实际标题")`，完整单篇另传 `paper` | `research`，单篇 `paper` |
| 自有模板或已有稿 | open_template、Page.on_template、save_template | `custom` [核实页并结案](tools.md#自带模板验收)，局改按[范围验收](tools.md#严格文件检查) |

通用整稿生成独立封面，要求每页讲稿时在 Deck 传 cover_notes，各正文页在 body 传 notes。正文按需安排引入、讨论、结论和结束页。单篇可用普通正文呈现题录及科学问题。未提供的封面信息省略。配套整稿须核[外置原件](templates.md#找到正确的原件)，单篇用固定导读，保存时自动拼接原生致谢，未给姓名或日期保留可填对象。

配套整稿如交逐页讲稿，Deck 传 cover_notes 和 closing_notes，完整单篇另传 opening_notes。三个参数都是与 paper 并列的非空讲稿字符串。正文在 body 传 notes。验收前逐页回读备注，尤其检查自动追加的致谢页。

## 第一次运行

Python 3.10+。在解压后的技能目录用终端试跑，命令末尾是新建的工作目录。Windows 可用 python，macOS 或 Linux 常用 python3。使用绝对路径也可以在其他可写工作区运行。

    python -B -X utf8 scripts/run.py start ../我的第一次试排

依赖齐全时生成 trial.pptx、脚本、提纲、教学用 trial.csv 和工作稿检查记录。核两项计时原值及两项错误率的分子、分母和百分比，保存 source-check.json，另在内存中试改文字与原生表并回读。正式任务直接使用用户提供的源文件，不从成稿反造数据。无 WPS 也能运行。目录已存在时不覆盖。仅诊断用 `run.py doctor`，按需加 --mode custom、blue 或 paper。缺包时按 install 所示的当前解释器命令补装，优先用项目虚拟环境。在[独立环境](fieldwork.md#新电脑使用)实际导入并试跑，再记录可用的依赖版本。已有可用环境无需变更。WPS 后台另需 Windows、pywin32 和已安装的 WPS 演示。注册信息不能代替导出实测。

正式制作用 `run.py flow build`，它已加载本份 scripts。以下仅用于单独试排。PowerShell 用 `$s = (Resolve-Path "实际的技能目录").Path` 和 `$env:PYTHONPATH = "$s/scripts"`。Bash 用 `s="/path/to/academic-ppt-formal"` 和 `export PYTHONPATH="$s/scripts"`。无 WPS 见[其他排版应用实测](diagnostics.md#文本框自然高度)。

## 一个能运行的正文示例

运行 `run.py example trial-work` 只会写入脚本和提纲。进入这个新目录，按本节末三行用同一解释器执行，不要提前写入 trial.pptx。正式制作使用自己的研究资料和脚本。生成成功后打开文件，检查表格单元格和说明能否分别编辑。不要把此例的简短内容和单页结构沿用于正式精读或答辩。

以下是教学模拟。两种算法处理同一批 500 条记录，甲错 30 条、耗时 8 s，乙错 20 条、耗时 12 s。要求错误率不超过 5%，整批耗时不超过 10 s。若只比较错误率会给出错误的选型建议。示例提纲为 `trial.story.json`。正式任务由制作者从原材料提取，不要求用户填写。

```json
{
  "question":"哪一种算法达到两个上限？",
  "answer":"两者均未同时达标。乙至少还需节省 2 s。",
  "evidence":[
    {"source":"同批 500 条的错误计数","point":"甲的错误率为 6%，超过 5% 上限，乙的 4% 达标","ask":"仅按错误率筛选，哪种算法能过关？","link":"再查耗时","keep":["500 条","30 / 500","20 / 500","5%","6%","4%"],"need":["table"],"cells":[["甲","错误率","30 / 500 = 6%"],["乙","错误率","20 / 500 = 4%"]],"visual":{"number":2,"divider":1}},
    {"source":"整批计时和耗时上限","point":"乙用时比甲多 4 s，超过时限 2 s","link":"先分步计时再决定优化位置","keep":["8 s","12 s","10 s","2 s"],"cells":[["甲","整批耗时","8 s"],["乙","整批耗时","12 s"]]}
  ]
}
```

下方是 `trial.py`。示例用表查原始数，用右栏解释约束。提纲的 visual 只锁定这次两项解读的编号和组间线，直接移植示例前须按实际材料重定。具体任务按证据选择主图与分组。

```python
from rich_deck import Deck
from evidence_parts import numbered, divider

d = Deck(portable=True)
p = d.body('研究结果：准确性与处理时间','算法乙少错 10 条记录，但处理同一批数据多用 4 s',
           'finding','教学模拟数据　错误率按各算法的错误数除以总记录数计算。',
           structure='notes', notes='乙的错误率为 4%，已达到要求。下一轮将分别记录各步骤的耗时，定位耗时最长的环节。',
           focus=['500 条','6%','4%','8 s','12 s','10 s'],
           read='左表按甲乙两行比较错误率和整批耗时，右上核甲多错 5 条，右下核乙超时 2 s。')
limits = p.text('independent_condition','两种算法处理同一批 500 条记录，错误率上限为 5%，整批耗时上限为 10 s',42.2,116,883)
p.text('dark_label','同一批记录的测试结果',34,172,478)
a = p.table([['算法','错误率','整批耗时'],['甲','30 / 500 = 6%','8 s'],
             ['乙','20 / 500 = 4%','12 s']],34,214,[97,223,158],218,emphasize=[(2,2),(3,3)])
numbered(p,1,'算法甲超过错误率上限',544,177,380)
b = p.text('body','最多允许错 25 条，甲错了 30 条，至少还要少错 5 条。',588,217,338,76)
numbered(p,2,'算法乙超过耗时上限',544,321,380)
circle = p.slide.shapes[-2]
divider(p,544,926,[b],[circle])
c = p.text('body','乙的错误率低于上限，但处理这批记录至少还要缩短 2 s。',588,361,338,76)
p.claim(a, claim=p.lead)
end = p.summary('两种算法均未同时达标，下一步可对乙分步计时，查找耗时环节')
p.claim(limits,a,b,c, claim=end)
d.save('trial.pptx')
```

```powershell
# 在 trial-work 中运行。默认读取同名 trial.story.json
python -B -X utf8 "$s/scripts/run.py" flow begin 试排记录 --request "把模拟数据做成一页教学示例" --scene teach
python -B -X utf8 "$s/scripts/run.py" flow plan 试排记录 trial.story.json
python -B -X utf8 "$s/scripts/run.py" flow build 试排记录 trial.py trial.pptx --wps trial-check
```

若用其他软件，按[外部重排与导出](tools.md#外部重排与导出)将 talk 换为 trial，核同稿 PDF、框高和结案路径。只有 Python 且已安装所需包时先执行 `python -B -X utf8 "$s/scripts/check_pptx_style.py" trial.pptx --delivery --work-file-only --contract trial.json --output file-check.json`。此时只完成文件检查，不能代替实页。修订时先换输出文件名和检查目录。生成失败立即停止，避免误导出上轮同名文件。

## 共同坐标

从 evidence_parts 导入 axis_positions。给实际绘图区内的首末数据中心，单位 pt。分类取同一顺序的编号，连续量用真实值。只算位置，不改变数据或填补缺测。

~~~python
from evidence_parts import axis_positions
row_y = axis_positions(range(12), 188, 361)
freq_x = axis_positions([1000, 100, 1], 80, 520, log=True)
~~~

把同一组 row_y 交给主图和侧图，把同一组 freq_x 交给主图和下图。示例的 100 在横向三分之一处。转成对数须全部为正。对不同子集用同一个 domain=(起始值,终止值)，保持各自输入顺序。原图须先核轴和裁边。见[按证据构图](layout_choices.md#先定关系再排版)。

### 流程节点与回线

通用和配套蓝稿含试排一律用 rich_deck.Deck 和 d.save。自带模板通过 [Page.on_template](templates.md#在模板正文页使用同一套部件) 复用正文部件，按原件保护范围执行。标准部件能完成时必须调用，未覆盖的原生对象按真实角色登记。题签用 p.text 直接写在底形内部。局部结论可在所属图下用 p.text 的 body 和 highlight 突出有依据的短语，勿替换主题色。

从 evidence_parts 导入 process、stage、flow_link。单排用 process。分支、汇合与回线用 tag, out = stage(p,标题,x,y,宽,产物)，主签默认深色，浅色阶段短签用 kind='pale_label'，旧的长签参数在 stage 中自动转为半圆端。单排 process 和键值行 label_row 的短签同样执行。长说明条单独用 p.text('pale_long_label',...)。out 可省，给出时自动同轴居中。flow_link(p,起始签,目标签) 默认右出左入，直连须水平或竖直。横排后一个节点可传 align_to=前一个节点，按签的实际中轴定高（替代 y 坐标），说明随签定位。竖排按相同横向中心定位。轻微错位先移节点，确需跨行跨列再转弯。每条连接都是单个原生对象，两端绑定节点。折线必须用原生肘形连接符，不用分段直线拼接，也不把几根线组合冒充一条。折线从左右边接用 bend_x=转折横坐标，从上下边接用 exit='bottom', entry='top', bend_y=转折纵坐标，中线自动计算。多次折返用 via=[(x1,y1),(x2,y2)] 指定一至四个折角，水平与竖直交替，只有末端有箭头。Z 形用一条 bentConnector3，可调中段。超过四折先重排。移动节点后核自动改道和净空。下方有产物时从侧面或顶部进出。勿跨字、穿框、逆向重叠。接触探头等独立输入必须接到比较节点。p.claim 绑定实际产物 out 及支持判断的说明，不能只给标题或连接线。试排也交同名 .story.json 并执行 finish_blue。粗箭头仍是工艺步骤首选。分支用线时逐段核对传递量。未提供误差定义时不得擅定绝对值、平均或最大值。

## 按内容组合原生部件

**首稿先排最容易挤成一段的证据。** 一张原图旁同时有图例、比较值和解释时，图例紧邻图，主比较用可编辑表格、成对读数或两项带题解释。把个体轨迹与统计估计分开，两者来自不同图表时在来源分别标明。仅有一张主表和一段解释用 focus。open 只用于真正开放的对照。不要把所有备注塞入一个大框。

~~~python
# 同一观察的两行，用一个 body。另一个独立发现另起对象。
a = p.text('body', ('第一行写条件与比较对象。','第二行写这一比较的结果。'), x,y,w)
# 一幅主图带两项解读，用 structure='notes'。核实测字高和图例后调步距。
fig = p.picture(im,34,141,442,328,original=im)
notes = compose(p,[dict(title=t,detail=v) for t,v in two_findings],496,157,430,step=157)
p.claim(fig,*notes)
~~~

表格与图片下接说明时从图表下沿加间距起排。先看保存时的起排框相交提示，再按 WPS 实测框高核相邻文字。提醒不代替逐页目检。正文不要用普通换行符拼段，更不能把换行批量换成分号。标题、解释和读数应可按语义分别选择。封面以研究对象与内容命名，完整论文题名按原件留在导读。逐页 read 写出本页比较对象与依据，连续复用同一句读法会触发复核。

- `p = d.body("研究结果：选窗验证", 总述, "finding", 来源, structure=证据关系, focus=正文原词列表, read=读法, notes=讲稿, originals=原图路径列表)`。页眉以学术阶段起首，具体对象放在中文冒号后。来源可直接传入有 source 的 evidence 对象，复用显示文本。用途为 `context`、`method`、`finding`、`plan`。对已有证据作出结果或比较判断用 finding。拟议方案比较用 plan，注明尚未实施。每个判断用 `p.claim(证据对象1, 证据对象2, claim=判断对象, source=原始位置)`，默认指向总述与本页来源。符合[总述省略条件](authoring.md#强制与条件必做)时显式传 `lead=None`，上移主体利用空位，在 read 说明省略依据。有判断时用 claim 显式指向正文判断或结论条。勿用空串。证据要有实质内容。页注写简短出处，来源不明确先解决证据问题。
- `focus` 在写版面前选定。列能改变解读的最短原样文字片段。方法选输入、模型和实际输出，结果选换组条件、基准和主值，计划选待验证对象与判据。focus 从 PDF 核短词，可含页底灰条，不含页眉、常规总述和来源。提纲 keep 另查主体证据，排除灰条。两者都选同一行能读完的短词。图像、公式转曲和超长段落不宜用作字符串锚点，选配套可读短词，在 read 写清原图落点并人工复查，禁止用隐藏文字应付检查。read 同时写分组与读序。原图裁切或分图摘用时，originals 给未裁切的整图图片路径，导出后看 compare 对照。整页截图不能代替可编辑正文。

先按[内容关系](layout_choices.md#先定关系再排版)留出图间距离。短阶段名用 p.text('dark_label', 名称, x, y, 直径, 直径, oval=True)，核双居中与圆内净空。连续递进的标题带、斜切横拼、双折角和局部双弯箭头按实际角色登记原生对象；不要用普通双向宽箭头代替双弯箭头。现成部件不能表达时先用能完整呈现关系的标准形式，禁止自行换字体、颜色和外形。连续两步用 p.arrow(x,y,w,h) 并登记 flow，直接比较需要双向标记时用 p.arrow(x,y,w,h,compare=True) 并登记 parallel。趋势向下用 down=True。并排模块的箭头对齐模块中心。动作与读数分别调用 p.text，按实测框高分配步距。原论文图号只放在 source、panel 和复核记录中。

按刚定的 structure 选下列组合，从 evidence_parts 导入。通用和蓝稿 960 × 540 pt 先取左右 34 pt，双栏间隔约 13–22 pt。等权从对半起排，主图配解读可试 52∶48。图形按比例放大至刻度可读，先给最长文字留宽，按自然高度重排。题签、图内坐标区、图注首行、量值中心和框底分别拉齐。换画布或遇极端长短行再查[起排表](layout_metrics.md#按任务起排)。

**块状投影。** 新建填充签、编号、流程箭头和灰条自动带[原生柔和外阴影](authoring.md#图文层级与版式)。手绘实底块可调用 `rich_deck.block_shadow(形状)`。保留底色，灰条仍用 #F0F2F4。自动添加投影时页纲登记 block_shadows。终审出现 review_block_shadow 时，按对象编号复查原生效果及导出画面，避免丢影或叠影。

规格由原生角色实施，直接建对象和特殊样式核[规格表](authoring.md#强制与条件必做)。以下代码片段按需选用。

### 对齐、图题与图内定位

从 evidence_parts 导入所需函数。grid 只算位置，不加框、标题或说明。按版心给出左、上、宽、高，扣除间距后按权重分配。行列从 0 起，支持跨行、跨列与嵌套。单图、表、读数和说明可共用对齐线。

~~~python
from evidence_parts import grid, figure_title, locator
cell = grid(area, columns=[1, 1], rows=[1, 1], gap_x=18, gap_y=12)
# paths 是两行两列的整图路径。行名与列题另留位置。
pics = [[p.picture(path, *cell(i,j), original=path)
         for j,path in enumerate(row)] for i,row in enumerate(paths)]
figure_title(p, name, [row[0] for row in pics], title_y)
~~~

- 同一图占左侧两行时改用 `cell(0,0,rowspan=2)`，右侧上下放两组量名与读数，取各格的 x、y、宽传给 readings。左右镜像即可让两张图的数值在中央同行。图题按实际图组居中，可传 width。核图内坐标轴，等大图位不保证等尺度。
- `locator(p,pic,(u,v,w,h),含义,color=None)` 用无填充原生矩形圈出图内证据。四项为插入图内左、上、宽、高的比例。核原图后取点，保持读数可见。定位框与图题独立可编辑。移动、换图或裁图后重新定位并核实。
- 列题、行签、分组和收束由具体证据决定。按[关系](layout_choices.md#外框和标记各管什么)登记 structure，p.claim 绑定证据。画法不能替代主题、来源或读图依据。

### 图中定位与分项说明

~~~python
from evidence_parts import note_rows, point_to, paired_columns, readings, process

# locate，左侧一图，右侧两项。spots 逐项给 (图内横向比例, 纵向比例, 具体落点说明)
fig = p.picture(path,34,130,380,365,original=path)
rows = note_rows(p,[(title1,detail1),(title2,detail2)],452,152,474,175)
for row,spot in zip(rows,spots):
    point_to(p,row,fig,*spot)
p.claim(fig, *[row[2] for row in rows])
~~~

- point_to 按插入图片左上角到右下角的 0–1 比例定位。引线起点与编号外缘留 3 pt，圆号量到圆周，方号量到最近的边或角。箭头尖指向被解释的位置旁。先看图取点，换图、裁图、调行距后重看整条路径。线压过别的曲线时换行位、加近端标号或改作局部放大。只讲原图已标明的条件时，改用 notes 并逐项引用图内标识。
- 正文科学计数法如 `1.0 × 10⁻²¹`，指数符号和数字都用上标字符传入 p.text，工具将它们合在同一原生上标文本段。导出后看正负号和指数是否贴合、同高。
- 术语分项可用 `p.text("body", "定义：合格件数 ÷ 抽检件数", x,y,w, marker="Ø", bold_prefix="定义：")`。前缀原色加粗，可与不重叠的数值强调共用。
- 正文局部红粗体用 `p.text('body', '占比为 95.9%。', x,y,w, highlight='95.9%')`。编号说明可在 note_rows 传 `highlights={1:('95.9%', '82.1%')}`，行号从 1 起。每段须在该框内唯一、连续且不跨上下标或换行。按 emphasis_runs 核其余字仍用正文样式。
- process 将两侧上框 ID 记入箭头的 stage_label_ids。回读真实中线，三者最大差超过 0.01 pt 即退回。手排同型右箭头也要登记左右上框 ID。纵向关系链用 structure='flow'、numbered 与 p.arrow(...,down=True)，圆号和箭头同轴，说明对应两节点之间的动作。
- note_rows 返回编号、标题和正文。detail 为自然折行字符串，或同一判断的两行元组。body 与历史角色 short_body（默认行距 1.2 倍）同样支持元组，实测各行不得二次折行。step 可按行给列表。标题单行，同组统一圆号或方号（square=True）。有清晰边界或短行可用 lines=False。有分隔线的单行步距至少 90 pt，先试 100–110 pt，18 pt 正文两行先试 130 pt。tight_number_divider 需调距重导。单条短句用 p.text('body',短句,x,y,w,marker='Ø') 同列齐首，structure='rows'。

### 并列、读数与流程

- parallel 的同构双栏可用 groups = paired_columns(p,[(题签,图片路径,原图路径,分图说明,本组判断),第二组])。整图时分图说明用 None。每项返回题签、图、说明，证据登记图和说明。深浅层级更多时用下例 p.panel。
- 对读两个数用 readings(p,[(量名1,数值1),(量名2,数值2)],x,y,w)，两枚圆端签和两项结果各自同轴。若主表下要独立列出两个互补的判断，可用以下组合。量名与结果均从核过的提纲传入，单个补充值可贴到对应行。用 focus 时，普通量名配独立细框传 pale=False, framed=True，框内只放一个量名和其正下方一个结果。不要把同一位置同时用作独立分栏或结论条。

~~~python
from evidence_parts import readings
table = p.table(rows, x, y, widths, table_height)
values = readings(p, pairs, x, y + table_height + gap_y, sum(widths),
                  gap=gap_x, pale=False, framed=True)
p.claim(table, *values)
~~~

- 阶段用 process(p,[(输入,输入量),(处理,中间量),(输出,结果量)],x,y,w)，组名和产物要具体。无先后时改用普通分栏。

- `numbered(p,序号,组题,x,y,宽,square=False)` 后另排说明，True 用方号。两种编号都对齐标题首行字形。`divider(p,起点,终点,[上组对象],[下组对象])` 随实测框居中，竖线传 `axis='x'` 与左右两组。
- `label,first=label_row(p,左签,说明,x,y,整行宽,label_width=165,gap=12)` 用于单行首段，左签固定半圆端，旧 rect 参数仅兼容调用。长说明用独立的 pale_long_label。后续 body 传 parent=label。首段折行就调宽或整组改为 1.5 倍，复核首行。
- readings 自动登记区域，量名已由表头唯一标明时不用重复。原图流程可用 focus。共轴分图或单一开放读序可用 open: 加具体归属理由。分支、装置或特殊图示用 p.slide.shapes 直接建原生对象并按[合同](technical_validation.md#题签图片与边界)登记，区分实测与示意。

## 按证据试排

从 evidence_parts 导入。提纲先用 bind_figures 登记最终图文件，图片的原件和裁切范围在插图时保留。换图同步更新提纲。figure_space 的 image 和 other 均为 x、y、宽、高，取实际版心，不按像素直接设字号。`figure_title(p,标题,[图])` 省略 y 时自动在实际图底下方 6 pt 起排，仍要给整行题名留空间。

- 同一个总体分成互斥、覆盖全部的 2 至 5 组时，`partition(p,x,y,width,总题,总数,[(组名,数量),...],unit=' 组')` 创建总题、原生可编辑分组括号、各组题签及读数。预留约 170 pt 高。检查分组定义，函数只核整数合计与组名。重复测量、重叠类别、交叉抽样改成可回查的成员表。
- 同一行条件对应一图和两个量时用下文 measurement_rows 双指标。只有两个数且不需要分方法逐行回查时用 figure_readings。二者不可互相替代。前一种要求指标次序和横轴逐行相同，后一种强调一个比较口径。
- 原图配表时图保留过程，表保留能复算的原值。主图与原始材料选取范围一致。单一指标最优不能代表多目标占优。方向相反时保留改变判断的反例，读者应能从同页指出对象、条件与量。

## 首稿组合

单图和少量比较值、共同条件分组，优先直接传核过的内容。下面是两个独立页面的示意输入，数字仅作接口示例。都返回证据对象并调用 compose 登记。传入的 records 也可从提纲原样读取。

```python
from evidence_parts import figure_readings, comparison_rows
# p 为 structure='focus' 的页面。图看形态，读数按共同基准比较，标题给量名。
pairs = [dict(label='甲方案',value='6%'),dict(label='乙方案',value='4%')]
p.claim(*figure_readings(p,'curve.png','实线为甲，虚线为乙','同批样本的错误率',pairs,
    [('样本范围','为同一批 500 条记录。'),('差异','为 2 个百分点，尚未在新批次复测。')]))
# 另起 structure='rows' 的页面。共同条件留在主体，总述讲为何这样比。
groups = [dict(condition='甲方案',detail='逐条校验后再汇总',value='8 s'),
          dict(condition='乙方案',detail='全批汇总后统一校验',value='12 s')]
p.claim(*comparison_rows(p,'同一设备处理相同的 500 条记录，比较整批用时',groups,
    note='整批用时包含校验与汇总，两种方案都不计文件读取时间。'))
```

- figure_readings 配两个短量名和两个值。图下写一句线型或读法。两段说明若都换行，单靠上下留白容易混读。用不同对象作段首，分别给出区间或判断依据，勿把签下读数再抄一遍。末参为一至两对 (加粗开头,后文)，直接拼合。图片默认按原比例分栏，需要时传 picture_width 调整图宽。裁图同时传 original 和 panel。图内多处定位用 locate。只有一个有据的差值就单列，禁止为凑对添加数字或混用估计值与原始值。
- comparison_rows 排两三行。无同口径数值就用 term/detail，结论、建议和使用范围不能混作红字读数。note 可省，调列用 label_width、value_width。净高至少为 46 pt 加每行 72 pt，另有 note 再加 55 pt。若行内放不下一句，按复杂旁注分题展开。两者都可传 y、end 控制上下界，有灰条时 end 应在灰条上方。文字预算是起排估计，导出后核真实边界。

## 估计值与区间图

原文给出同口径估计值和上下界，想判断差距、反转或不确定度时，用原生类别图。每行按“类别、点估计、下界、上界”录入，不能把区间宽度当端点。使用真实单位和区间定义。原图足以回答问题就直接使用。示例中的 rows、轴范围、参照值和文字须由原件确定。

```python
from evidence_parts import interval_plot, figure_title
plot = interval_plot(p, (34,185,536,265), rows, metric=metric, interval=interval,
                     lower=axis_min, upper=axis_max, step=tick, reference=reference)
label = figure_title(p, caption, [plot], 456)
p.claim(plot, label)
```

- 轴标和图题写清量、单位及置信区间或其他范围，图边交代基准和减法方向。区间含零不能据以判等效。比较两次效应变化需另有相应检验。没有区间数据时不编造，不默认从标准差换算。写出实际参照值，例如差值为零、比值为一。按项目要求设置 font 和 exception。
- 类别等距，点间不连线。适合独立工况或明确标注的离散轮次。需要真实时间跨度、不等距演化、断轴、对数尺度或缺测时用对应坐标的原图或专门绘制。缺测不填零。多图对读核轴和顺序。
- 数据表 A–D 列依次为类别、点估计、上界减估计值、估计值减下界。修改区间须同步两侧偏差。提纲 points 绑定关键类别、系列与点估计，原始端点留在证据记录中。终检按 interval_plots 对照工作表与图表缓存，逐点还原区间并核坐标。另回源表核录入、实页核横线、点位与端帽。读数太挤时给图让位，右侧只写影响判断的对照或例外。

## 复杂旁注

B2 用 `evidence_parts.edge_badge(p,frame,1)`，圆心对准框左边中点，数字水平垂直居中。预留左侧半个圆的净空，正文内缩。E6 用 `evidence_parts.elbow_note(p,mark,x,y,side='bottom')`，mark 为 locator 或 frame 返回的对象，末端坐标单位为 pt，side 选起始边。下出向右时文字放在箭头右侧，下出向左时放在其左侧。移框后重建并看实际起点和路径，不用多段线拼箭头。

C6 两三行同量对照用 `evidence_parts.measurement_rows(p,data,x,y,width,step=193)`。每行依次传方法名、条件、图路径、原图路径、分图说明（整图传 None）、量名、读数和单位合成的字符串。行首两层等宽，曲线居中，量名与值同轴。相邻行由一条通长分隔线分开，预留 24 pt 行间净空。图中有双轴时核实读数来自哪条轴。双指标时将每行最后两项改为 (量名甲,量名乙)、(含单位读数甲,含单位读数乙)，各行量名顺序一致，按字宽设置 value_width（两列合计），structure 用 rows。手动核对单元格与量名，原图所有小字必须能读清，必要时裁取被讨论的分图。

G6 [分类状态矩阵](#分类状态矩阵)按列固定条件、按行固定对象。用 category_grid 同时排标题、符号与图例，缺测不能当作正常。

以本次证据选择组合。先确定一图多解、多图独立或同一指标跨条件比较，再调用对应部件。原稿的读法和形状以实际内容复核。

`from evidence_parts import compose`。同一组字典的键决定实际调用的原生函数。返回的是证据对象列表，可直接传入 `p.claim(*items)`，有关联主图同时传入。尺寸按真实空间预算分配，以下数字仅为调用示例，各行独立。

```python
notes = compose(p,[dict(title='同组参照',detail='同一批样本分两次测量'),dict(title='差异来源',detail='仅改变采样时长')],490,140,430,step=120)
values = compose(p,[dict(label='短窗',value='2 秒'),dict(label='长窗',value='8 秒')],34,375,425)
rows = compose(p,[dict(term='适用范围',detail='仅在室内样本上测试')],34,440,892)
steps = compose(p,[dict(stage='去除背景',output='净信号'),dict(stage='提取边缘',output='轮廓')],34,125,892)
# 逐工况对照，structure='rows'。末列单位一致，列名或总述交代含义。
rows = compose(p,[dict(condition=k,detail=d,value=v) for k,d,v in records],34,182,892,step=98)
# 两三幅小图逐行讲，structure='rows'，坐标密集时勿用
rows = compose(p,[dict(title=t,image=im,original=im,panel=None,detail=v) for t,im,v in cases],34,126,892,stack=True,step=126)
# 同一结论的两项判据，structure='shared'。每个 detail 为本栏解释，非图注。
proof = compose(p,[dict(title=t,image=im,original=im,panel=None,detail=v) for t,im,v in pair_data],34,125,892,shared_title='同时满足精度与速度的要求',picture_height=190,end=506)
# 两张独立图各带说明，structure='parallel'
columns = compose(p,[dict(title=t,image=im,original=im,panel=None,detail=v) for t,im,v in pair_data],34,128,892)
```

共题双栏登记 `"units":{"shared":2}` 和 `"visual":{"frame":1,"main":1,"picture":2,"pale_long_label":2}`。总题与两组图题文由 compose 一起创建。可传 highlights=[左栏重点,右栏重点]。三行说明需比两行多留一行高度，实测框底。不要和 stack 同用。

其余组合分别调用 note_rows、readings、label_row、process、tracks、strips、paired_columns。仅对独立图文记录，compose 默认两项 pair、三项 strip。两项逐行读用 stack=True，共轴对读或共享图例按原关系组合。track 用 label_width、value_width 调列宽。若一项决定判断，emphasize=2 只突出第 2 行，其余保留主题深色字。列头或总述交代指标和阈值，strip 用 image_width 调图宽。登记摘要写入原生合同，缺失或更改页纲 units 时重建。带引线定位、带框多层并列和分支按专用接口，另用 visual 核对。优先复用提纲里已核实的 records，直接调用 `compose(p,e["records"],x,y,width)`。每条是上述字典，适用于一个同类组的单行文字。最终核对同一组内真实条件、说明、数值和行序。图片、固定软换行或额外组合在对应 evidence 登记 units，例如 `"units":{"explain":2,"reading":2}` 表示本项的两条解读和两个读数。按本项所需填写，别照搬数量。程序回查同一命中页的部件、成员及配对，不能证明科学含义。不得把不同证据组写进一次调用。

review_missing_units 会按最终实测识别单一主图旁堆叠的三项及以上多行说明。这种情况下须重组后重验，普通说明不能结案。正文段首加粗只用于同一论点下的术语或局部强调，不能代替独立小标题、条件对照或流程。多行正文不要挤去图面，先减掉重复解释。整页长段落重复时，即便旋转布局、换左右、加粗首词或改结构名也须回到阅读任务重新组织。

## 每页怎样登记

通用及受保护新稿的 Deck.save 会按实际几何查找尚未显式登记的 frame 各列末项，写入 bottom_text_ids。若已调用 p.bottom 就严格沿用原声明。WPS 重排后仍独立核末项和净距，漏列、文字溢出、末行顶住边线都须修复。自带模板和手改文件仍核对实际对象，不能据此省略版面复查。

首次保存前自动核对提纲要求的部件、记录顺序、正文关联和重复构图；不通过时按报错重排再保存。特殊对读见[连续编号页](tools.md#连续编号页)。导出后的原图、单元格和实页复核仍须执行。多页正文保存前检查原提纲是否已用 [ask 及绑定](evidence_review.md#关键追问) 锁定决定结论的依据。默认读取同名 .story.json，独立路径用 `d.save("talk.pptx", story="outline.json")` 并在终审指定同一路径。

从 rich_deck 导入 Deck，用 d.body 建正文，逐个登记对象和判断，再调用 d.save('talk.pptx')。为每个独立判断分别 p.claim，页底有新增结论时用 end=p.summary(结论)，再用 p.claim(相关证据, claim=end)。不可只登记总述。

共享工况如 p.text('independent_condition', 条件, 42.2, 116, 883)，起点按框左沿 + 左内距 + 段落左缩进计算。默认总述 37.7 + 7.2 + 27 与工况 42.2 + 7.2 + 22.5 均为 71.9 pt。通用与蓝稿新排正文两者并存时核首字，差大于 0.25 pt 退回。框移动或内距改变后重新计算，核实排字形。无总述、自带模板及受保护原稿按实际版心复核。

### 独立双栏示例

例如双侧各有数据和解释时，传 structure='parallel'，按列分别建组。下面函数在两列各调一次，x 可取 34 和 489。复核文字自然高度，按图文共同调整框底和纵向位置。

~~~python
def column(p, x, name, image, detail):
    f, title = p.panel(name,x,130,437,358)
    pic = p.picture(image,x+10,181,417,210,original=image)
    line = p.text('body',detail,x+8,398,421,parent=title)
    p.bottom(f,line)
    return pic,line
~~~

### 页面与对象接口

**先留足下沿。** 有灰条时从 y=462.10 pt 向上预留，贴框内容先扣主签、内距和实测末行高度。不要在已用到底的主图或双框上再盖灰条。试排若发现压边，先重分图高、组距或拆页，再核同级边线。focus 与提纲 keep 选实排可读的短词，提纲不能用灰条上的字补主体。

每组用 p.claim 或合并登记证据。使用 p.panel 时将标记和说明一起留在框内，公共条件与收束分别用 independent_condition 和 p.summary。直属并列说明传 parent=title，单一图注按其语义处理。优先调列宽、图幅和间距，防止为通过单行核验而删除分母、排除条件、另一项关键误差或反例。多项旁注看前例。图表小数格式用 0.0 或 +0.0;-0.0;0.0，核对实页每个标签。

### 蓝稿单篇构造

从试排转整稿时，在同一份生成脚本中保留各制页函数。改用完整构造器，按真实页序调用各函数，重新生成文件和检查目录。以下仅为受保护单篇整稿的调用结构。

```python
from rich_deck import Deck
paper = dict(title=article_title, author=authors, journal=citation,
             summary=one_sentence, image=first_page_png)
deck = Deck(talk_title, paper=paper)
for build_page in planned_pages:
    build_page(deck)
deck.save('talk.pptx')
```

上面变量由原文与页纲提供，planned_pages 是本次编写的制页函数列表。运行 `python -B -X utf8 "$s/scripts/finish_blue.py" talk.pptx talk-check --mode paper --wps --story 证据提纲.json`。无需再拼接封面、导读和致谢。报告内容已在其他模板定稿时不运行此段。

### 原生对象登记

- `p.text(角色,文字,x,y,w,h可选,center=True)` 返回原生对象。单位 pt。常用 group、body、result、structural_output、dark_label、pale_label、independent_condition，规格从[样式表](authoring.md#强制与条件必做)读取。每个独立编辑单元调用一次。直属条目传 `parent=组题对象`，按父级自动配 Ø 或方块。纯读数用 result，量名紧邻同轴。圆号用 dark_label 加 `oval=True` 和相等宽高。贴框题签加 `frame_id=框.shape_id`。灰条用 `p.summary(跨组新发现)`。
- 短圆端签用 pale_label，浅色矩形长条用 pale_long_label。普通文本传入 R²、Q₁ 时自动拆成原生数字上下标。简单公式可用这种形式，复杂公式另核原生公式编辑性。表格单元格和固定导读不走此自动转换。
- `p.frame(x,y,w,h)` 创建标准外框。框内有正文时 `p.bottom(框,末项1,末项2)` 传各栏最后的 body、left_single 或 left_multiline，不以 result 代替。18 pt 的 1.5 倍行距正文框在 WPS 中单行也可能高约 40 pt。相邻框按 geometry.json 实测的自然高度和所需净距排，勿直接拿字号或行距当框高。方向箭头用 `p.arrow(x,y,w,h,down=False)`。
- 正负柱图、横条和等尺度并图见[原生示例](evidence_review.md#正负值与同尺度对读)，需要比较的并图用[同尺度核查](evidence_review.md#两图是否真的同尺度)。
- 普通查阅表用 `p.table([['模型','误差'],['甲','6%'],['乙','4%']],34,200,[240,210],170,emphasize=[(3,2)])`。先行后列，从 1 起含表头。数值按原有精度和单位传入字符串，确认单元格换行和底边。多级表头、图表或其他对象直接用 `p.slide.shapes` 创建，立即用 `p.reg(对象,'chart',chart_cache=数值序列列表)` 等登记，字段见[对象合同](technical_validation.md)。原生数据图还要核嵌入工作簿与显示缓存。
- 同一格内若有两个量，`emphasize=[(2,3,'6%')]` 只突出第三列第二行里唯一的 6%。保留完整符号、小数位、单位。提纲 cells 仍登记整格文字。跨单位、不同判据或多行内容优先分列。手排的两行正文用元组给出。未分行时仅对预计约两行的 body、short_body 在合适的中文标点处尝试软换行。`balance=False` 保留软件自然换行。必须用实际放映检查。
- 整图用 `p.picture(原图,x,y,w,h,original=原图)`，自动登记未裁原件并校验文件字节。摘分图用 `p.picture(分图,x,y,w,h,original=完整图,panel='保留 a 和 b 的轴与色条，c 在下一页')`。两者都等比放入。整图传入 body 的 originals 后用相同路径插图也可自动绑定。若用外部制作器，页纲至少给 originals 对照，逐项排除未绑定图片提示。摘图前必须看未裁原件，不能同时把错裁图登记为原件和成图。
- `save` 同步生成同名 .json 对象合同和 .plan.json 页纲。合同记录角色与预期，页纲记录来源、原图、读法和回查锚点。试排后的取舍、实页复查结果可追加到页纲的页级自定义字段。不要从成稿倒填预期。

## 导出并判定

所有模式的 finish_blue.py 都只准备检查材料。

交付前按[全稿终审](tools.md#实页证据回查)在同一处完成导出、排错、逐页与整场复核、实际文件结案。上面示例的 trial-check 是检查目录。用 WPS 时只在副本量高和校准，输出目录中 deck.pptx 与 deck.pdf 是同轮对象。原始稿、提纲、合同和页纲留在原处。更换文字、版式或模板后另开目录重验。

## 交叉对照与竞争假说

从 evidence_parts 导入以下组合。先试最长标签，核实图中文字和坐标，放不下就拆。沿用当前模板层级。
- 同一批类别跨条件、跨指标比较，用 comparison_matrix(p,(34,174,892,302),rows,columns,cells)。rows 为行名列表，columns 如 {"延迟（毫秒）":dict(categories=["甲","乙"],upper=100,step=50), ...}，每列共用 bars 参数。cells[行名,列名] 为类别到数值的字典。用 evidence.extend(matrix_evidence(rows,columns,cells,source)) 每图登记一项，同列绑定 scale_group。按实际内容调整 point 和 link，多组不同尺度时区分组名。不要将多张图的 points 写进单项。points 的系列名为行名加空格加列名。按列看同一指标，跨列只读方向或权衡。缺测保留原始空缺并换布局。原始显微图等用 grid 和 p.picture，逐格核原图编号、方向、倍率与比例尺，不能把不同视野当配对观测。
- 两个中介解释同一终点，用 mechanism_pair(p,(40,208,880,250),起点,终点,[(中介甲,判别测量甲),(中介乙,判别测量乙)])。structure 用 flow。默认两路均标假说，各写一个可区分的测量。两路每段均有方向性证据才用 hypothesis=False。强弱混合时分开标明证据，相关性不用因果箭头。回读四个连接端点，移动后重建。两个函数都返回对象列表，传 p.claim(*对象列表)。

## 分类状态矩阵

只在行和列各有固定含义、每个交叉点是离散状态时用 G6。例如按设备查各工况下是否触发保护。精确读数、比值与分母用原生表，连续差异用有刻度的图。缺测独立标明，不能视作正常、关闭或零。示例为教学模拟，p 的 structure 用 `open:每行固定设备每列固定环境温度`。

```python
from evidence_parts import category_grid
matrix = category_grid(p, (47,172,858,224),
    [['缺测','正常','正常'], ['正常','正常','保护']],
    {'正常':'blue','保护':'red','缺测':'divider'},
    row_labels=['甲','乙'], column_labels=['低温','常温','高温'], corner='设备',
    symbols={'正常':'square','保护':'triangle','缺测':'dash'}, size=38)
p.claim(*matrix.objects)
```

- 自动排版时，box 包含行名、列名和右侧图例。以实际版心和最长名称试排。可加 `column_groups=[('室内',2),('室外',1)]` 分组，或传 `footer=('样本数',['8','9','7'])` 在下方列出每列汇总，使用前核对这些分组和数字确有依据。完整状态名、颜色和符号一一对应。上例的主题色键会跟随模板，亦可传六位 RGB。颜色与符号都省略时按状态首次出现次序生成，跨页比较请显式复用同一映射。
- 可用原生符号 square、circle、diamond、triangle、plus、cross、dash。图例与数据各用同一形状和颜色，勿只凭颜色推断通过或失败。注意色弱辨识度，逐格核原件。程序能查入稿后符号、填色、坐标或标题是否改变，不能核定最初状态判得是否正确。
- 旧调用 `cells,keys=category_grid(p,box,values,palette,legend=(lx,ly,lw,step),size=22)` 不传两组标题时，box 只框数据，行列名自行沿格心各写一次。图例参数指左上角、总宽和步距，步距至少 44 pt。若图例另置，保留不少于一个符号宽的净距，检查图例、标题和数据是否串读。

