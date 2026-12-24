# 原生制作

Python 3.10+，依赖见包根 requirements.txt。工作脚本先将本 Skill 的 scripts 绝对路径加入 sys.path。以下用变量表示实际内容和数据。

## 先查材料再调用

在技能目录运行 python -X utf8 scripts/run.py design --paper 论文.pdf。用 --focus 图3 或原文术语筛选。工具扫描可读文本中的常见中英文数字图号，提示正文引用页、同一文本块的其他图表、图前和表后邻近的重复标签。可能跨栏误配、漏掉图片字、中文词组和补充编号。正文引用和同名线索都要看实页。标题分类只帮助找工具，不能决定内容。非 PDF 用 design --task。用 design --task match 等查看首选函数，用 design --api 模块.函数 查具体签名。

例如同一批方法有样例、总体指标和分组结果。先核同一方向、数据集、样本与方法名。若听众要看各方法的表现，按对象名对齐。若听众要判断优势能否推广，改看分组差值。假如样例来自另一种实验，不可对齐暗示归属。分组方向一致也无需另造例外。

~~~python
from studio import matched_evidence, paired_bars
from visual_data import contrast
# images 为 {对象名: 图片路径或 Panel}，metrics 为 {量名及单位: {对象名: 显示值}}
matched_evidence(p, box, images, metrics, reference=(ref_name, ref_image))
# 对不同情境先查数据。panels 为 [(情境名, {系列名: {类别: 数值}}), ...]
check = contrast(panels, baseline, target, overall=overall_key)
# 看 delta、against_overall 和 reversed，先核原表再决定是否另起比较页
~~~

## 从解释到构图

design --paper 论文.pdf --prose mechanism 会从正文找可能的解释句，列页码和原文片段。还可选 background、strategy、contribution。中英文句式和引用只用于定位，回查前后段确认主语、否定、目标和论证力度。没有命中也需查引言、讨论、方法选择原因及图注。

~~~python
from studio import shared_evidence, correspondence, open_heading
# 主图跨行。每项是短签、判断和依据，题签和说明随字宽分配
shared_evidence(p, box, draw_main, items, share=.48, role='condition')
# 另一处按同一参照逐行读，横向为对应，不表示因果
correspondence(p, other_box, headings, rows, weights=[1,2,2],
               roles=['condition','body','body'])
~~~

draw_main(p,box) 可画原图、局部对照、重绘图或组合。主图参照需要变换时考虑 side='right'。correspondence 的 art 列每格传绘制函数。highlights={(行号,列号):原词} 仅用于正文和开放标题，行列从零计。说明长短差距大时改为共享主图配分项，或将需要详细论证的一行单独展开。避免固定空列。

## 按科研关系组合区域

区域是 (x,y,w,h)，绘制函数接收 (p,box)。先挑最值得看清的证据，用它决定分配比例。多个结论来自同一图时让主图跨行，避免把它重复贴进每个分区。以下变量由真实材料提供，按用途选择一段。

~~~python
from studio import Talk, linked_sections, flow, stages, evidence_band, locate_region
d=Talk()
p=d.page(header,lead,source,notes=notes)

def pathway(p,box):
    # 传真实相邻关系。单个对象分支到多个模块，多个模块汇合到单个输出
    return flow(p,box,[("condition",[input_name]),("subtopic",modules),
                       ("condition",[output_name])])

def operations(p,box):
    return stages(p,box,tasks)  # [(阶段短词,操作或产出), ...]

linked_sections(p,p.area(),[(main_title,3,pathway),(next_title,2,operations)])
d.save("初排.pptx")
~~~

linked_sections 中第一栏写标题或 None，第二栏为相对权重，第三栏可传任意绘制函数。上下排默认首区实底、下区开放标题。左右并列用 axis="x" 同级标题。独立使用 open_heading(p,box,title) 可取剩余区域。flow 按实际文字宽度分配节点，同数逐行连接，单对多分支、多对单汇合。只用于真实传递。多对多、跨列或反馈用 flow_link 指明每条边。

比较不同对象的证据和局部发现时，用 evidence_band(p,box,items,frame=True)。每项为 dict(title=分题,draw=绘制函数,finding=局部发现,weight=相对宽度)。draw 可画图、表、流程或组合，返回单张图对象时自动登记图文对应。关键数字要查值时可在同一区域用 readings 或原生表。总述已给结论时，图下写支撑它的证据，避免再复述一遍。离散分配或重复实验用 category_grid 将同一对象固定在一列，保留状态图例和例外。

用 locate_region(p,picture,(左,上,右,下),crop=原始裁区) 定位。框与裁区同一原页坐标，省略 crop 用可见图 0–1 比例。proof 回读图与说明是否错栏、定位框相对图片是否偏移。框选内容本身、图例、单位、坐标必须看原件。没有 layout 关联或对象重命名时不能依赖自动检查。

## 单个部件与同级题签

从 studio 导入 labels、peers、stages。labels(p, [(x,y,w), ...], 题名列表, role=用途) 自动统一同级外观和圆端签宽，返回可直接供 flow_link 使用的原生节点。peers 传 (x,y,w,h) 列表，按需 frame=True，返回题下内容区。section 主区，stage 短阶段，subtopic 子组，condition 局部对象，finding 局部发现，caption 图题。parent 传上级实际样式名，嵌套时避免重复同一层级。整稿通过 role 决定外观，不传 style。若空心签放不下，扩区或精简。禁止仅因空间不足把对象自动升级为分题。跨页相同用途沿用同一 role。

stages(p, 区域, [(短词,解释), ...]) 对有先后的任务统一编号、深色圆端、宽箭头和说明。纯并列用 peers。深色短签按约六个汉字的字宽起限，序号另计，语义须人工判断。复杂过程用 flow_link，普通浅色步骤用 process。图上同号用 note_rows，方号传 square=True。互斥分项和已知总量用 evidence_parts.partition。旧脚本中 pale_label 已改为空心签，需要实底请传 pale_long_label。既有稿局改保留未授权区域。

- 坐标为 pt，960 × 540。p.area() 随总述返回正文区域，跨组结论需预留底部灰条用 p.area(summary=True)。grid 用比例分列和行，cell 从 0 编号，可跨行列。按内容自由定位。p.slide 是原生 python-pptx 幻灯片。
- p.text(角色,文字,x,y,w,h=None) 支持 center=True、highlight=正文中唯一的原词、bold_prefix=段首。自然折行，正文可用换行符分行。p.panel(题名,x,y,w,h) 画框和顶签。p.picture(路径,x,y,w,h) 等比居中。p.arrow(x,y,w,h) 画宽箭头。正文用 p.finding(结论,x,y,w,highlight=重点)，跨组判断用 p.summary，按层级规范预留空间。
- figure(p,区域,图片路径,title=分题,finding=发现,note=解释) 自动等比放图。后三项按需选用，frame 控制边框。需要特殊构图时用 p.picture 配原生线条和标记。
- p.table(含表头的二维字符串数组,x,y,各列宽数组,总高,emphasize=[(2,3)]) 高亮第 2 行第 3 列。bars 的 categories 为类别列表，series 为 [(系列名,数值列表)]，fmt 指定数字格式。更多部件用 python "<Skill>/scripts/run.py" design --api 名称 查签名，例如 readings、note_rows、process、flow_link、paired_bars、interval_plot、scatter、category_grid。也可用[现成组合](native_story.md)。

## 从原句到图

先从原文找参照物、不变量、变化和判断标准。试着去掉说明，看图上还能否指认变化。若只是术语清单，用原句或对读。表示真实外观、纹理或实测量时优先用原件；不能凭描述补出显微结构、趋势或数值。标明哪些来自原文，哪些是为解释而设的情形。正文检索会漏掉图中文字，也可能误命中抽象的“边界”。

例如一段定义说“比较两种遮挡下可见的窗口”。保留目标、窗口和方向，只移动遮挡物。以下片段在已有正文页 p 上运行，示例位置不代表测量值。换论文要重新确定结构和标注。

~~~python
from studio import Sketch, evidence_band
base = Sketch(160,90).rect('窗口',8,8,144,74,'pale_blue','blue')
base.dot('目标',96,45,15,'red').rect('遮挡',30,8,34,74,'blue')
other = base.copy().change('遮挡',points=[(79,8),(113,82)])
evidence_band(p,p.area(),[
    dict(title='遮挡在左侧',draw=base.view('状态一'),finding='目标完全可见'),
    dict(title='遮挡移至目标处',draw=other.view('状态二'),finding='目标被遮挡')],role='section')
~~~

同一对象有多个读法时换用下例，独占一页。给编号预留直径 36 pt 的空位，避开图线和符号。序号按讲述顺序成对生成。联系依据是位置，不表示因果或先后。

~~~python
from studio import annotated
v = annotated(p,p.area(),base,[
    ((47,45),'遮挡范围','深色矩形表示不可见的区域。'),
    ((129,45),'目标位置','红色圆形在遮挡范围之外。')],name='可见性示意')
~~~

局部坐标从左上起算。line 可加 arrow=True 或 dash=True，path 接顶点序列，填色即闭合。arc 以向右为零度，正角向上。v.symbol(p,x,y,'θ') 添加可编辑符号。分组中每个几何部件用唯一名称，符号和编号独立可选，移动主图后重新核位置。对照图用相同画布、显示区和最大线宽。

密排时用 `design --task dense`。先据短题、图形宽高比和最长的必要限定分列。art 列传入各自的 sketch.view('名称')。correspondence 先给多行文字留足高度，余量均分给短行；同画布小图按最矮行居中。放不下会报告每行所需高度。用 proof.py 的 WPS --fit 后核实居中、符号换行、图组、图号和旁注。程序不能判断指认是否科学、颜色是否足以区分对象或箭头是否暗示了未经证实的机制。逐页复看，必要时返工。

## 主图与标注

先按最终放映比例看原件。只选那些会使听众改变判断、且原尺寸难辨的细节。每处要能说出“看哪儿、与谁比、判断什么”。若总图只贡献一块背景，直接保留可比较的细节。若读者要从全局找到局部，总图承担定位，局部承担辨别，文字说明判断依据。只有两处放大图也要保留可识别的参照物，原图毫米标尺、方向或处理条件缺一会造成误解时，重新选区或补回标尺和条件。位置相近不证明同一对象，示意图中的符号数不能作计数证据。

例如对同一区域两个时刻的照片，首先核验视野、方向和比例。若上下两个区域都过小，运行以下片段。overview 为图片路径或由 panel_crop 提取的 Panel。bounds 是相对当前总图的左、上、宽、高，不是完整 PDF 页坐标。对比时保持选区和展示倍率可比。用原图直接取局部，不能再截压缩预览。

~~~python
from research_layout import focus_stack
focus_stack(p,p.area(),overview,[
    (bounds_a,condition_a,observation_a),
    (bounds_b,condition_b,observation_b)])
~~~

程序试算主图、放大图和正文栏宽，按空间顺序重新编号，在图外靠近选区中线放号，默认局部至少放大 1.3 倍。过密、纵向交叠或无法保留参照时，改用单处定位、同尺度并排或拆页。编号只负责定位，不能代替时间顺序或因果。proof.py 将按原像素、框位置、显示倍率、编号和说明行核对。还要用眼睛核对选区边缘被切断的字符、图例及不相关对象。平面、剖面等不同视角不能冒充同图放大。

另一种任务是让听众找出同一时刻发生的两个转折。先确认时间基准、单位、方向以及是否有滞后。若原文只定义分段关系，可以画下例的教学示意；若需读出实际变化大小、误差或滞后，保留带坐标与单位的原图或用原始数据重绘。不要用示意形状拟造实验趋势。

~~~python
from diagrams import aligned_traces
from studio import shared_evidence
# 假设匀速运动分两段，后段速度减半。示意高度为相对值。
s,point=aligned_traces([0,.5,1],[('line',[.1,.6,.85],'blue'),('step',[.8,.4],'147F88')],[1])
shared_evidence(p,p.area(),s.view('位移与速度原理示意'),[
    ('位移','折点后直线变缓','相同时间内的位移增量减半。'),
    ('速度','速度降为原来的一半','虚线对齐速度变化与位移曲线的折点。')],role='condition')
~~~

两行共用一串横坐标，line 按节点，step 按区间。高度独立归一化。点位可用 point(行号,节点号,高度) 取得局部坐标。程序只约束几何，不从纸面推导数学关系。制作者按定义计算所需高度并核对。先用分题或邻近文字说明轴和量，再决定是否需要专门的编号，避免在曲线和文字之间堆叠引线。

## 同题选稿

在分配页面之前选主问题。把原文中必须保留的数字、单位、否定、推测和条件列在工作笔记，固定同一受众、时长、模板与证据范围。design --text 与 --paper 会提示候选读法。提示可能误判，尤其要区分“并且”和“继而”。需要[双案](research.md#两案与交付)时，即使没有提示也要从原文提出两种合理读法。

|材料|一种读法|另一种读法|用来决胜的问题|
|---|---|---|---|
|过程与性能权衡|同尺度状态图按时间展开，共同比较量紧邻图组|量化差异作主图，旁边解释差异的代价|听众要复述过程，还是判断选择代价？|
|方法改动与验证|按输入、关键改动、输出组织，证据靠近改动|以关键反例为主图，逐项回查哪些改动解释它|要复现做法，还是排除替代解释？|
|无数字的背景|同一对象在不同条件下对读|以失效场景为入口，定位原方案的适用边界|最可能漏掉哪个条件？|
|机制与证据|空间示意定位动作与边界|观察作主图，按预测、支持证据和仍可行的解释分行|要认出发生部位，还是判断证据强弱？|

先说清每版独有的好处。若两版能靠互换栏位得到，重做一版。用同一套部件标准各自精排，不给某一版更多信息或更低的字号底线。可以在同一份试排 PPTX 内做两页，运行 proof.py 获取实图和 PDF。示例命令如下，--keep 按原文替换，可多次指定。

~~~text
python -X utf8 scripts/compare_layout.py --alternatives --pair "稿.pdf#1" "稿.pdf#2" --keep "仅在" --keep "35%" --output 试排对照.png
~~~

只比较图片时用两个 PNG 路径并省略 --keep。PDF 文本只证明相应字符串出现，数字可能来自刻度或页脚，图片文字可能漏检。对照原件回看数字所指的对象、单位、条件与方向。漏项、裁错、遮挡和不当因果先修再比。

等宽缩看后原大复看。对每版分别答同一个主问题，指出答案在图中哪里、还需要哪一步脑内换算、哪一项最容易误读。优先选证据更直接且误读风险小的一版。若各胜一项，按事先确定的主问题定，不临时更换目标；接近时选更易读和编辑的。只吸收另一版能消除具体误读的优点，不把两个完整布局挤在一起。优选版修后按同一事实清单重查，复看相邻页。剩下仅有风格偏好时停止。若两版仍有证据问题，回查原文，必要时缩小主张。

## 正文取舍和返工

选最可能被听错的一句话，先想象一个错误读法，再确定什么视觉关系能排除它。读完整段，包括否定、引述、例外和转折。design --text 或 --paper 的路径、分支、对照、反馈是中英文句式线索。一个“和”可能连接两个名词；没有实验的解释仍是解释。工具未命中时照样回答下面的问题。

|读者可能误解什么|优先试的构图|退回条件|
|---|---|---|
|同一输入产生两项后果，却被读成后果甲导致后果乙|用 flow 从一个节点分出两条线。空间位置决定作用时改用 path_effects，draw(p,box) 用 Sketch 画参照对象和终点|若后果分属不同实验，分开写样本和条件|
|只在某个条件下成立，却像普遍规律|用 correspondence 按条件对齐对象、判断和例外，把不同的词放在同一列|若没有同一可比对象，直接给限定原句|
|一次性验证与持续回调混淆|画出检验结果回到哪个参数，写明调整的是谁|只有“将来可改进”就停在验证，不画闭环|
|机制假说与观察混淆|分开观察和解释，标出区分解释所需的对照|没有证据不画实线因果，也不编造验证结果|

例如“相同模型在完整记录上改善，但在缺少时间戳时未见改善”。若写成两个优点加一句局限，观众会漏掉反例。按记录条件分两行，对齐改善与未见改善，不画下降箭头。只有相关性时保留“相关”字样。另一例是“评审意见返回课题组，课题组修订方案”。可以画回流，但不能延长成“修订必然提高通过率”。

返工按同一问题比较两版。先不读段落，指明关系靠哪个对象、位置或连接表达。再读段落，检查正文是否提供新证据。最后回到原句逐一核前提、动作、结果和限制。如果失败，优先改变关系表达，再调字号和留白。零几何问题不能替代这一步。无需输出专门的检查表。

`design --draft 文件.pptx` 可单独查整稿；加 `--basis 原段.txt --page 实体页码` 时只查指定页。程序根据可编辑对象和正文线索给待核问题，不能判断图中的科学含义，外部模板、图片里的字和手工连线可能漏判。不要为了消除提示添加装饰箭头。

## 按用途选部件

可混用。表中为 Python 模块与函数名，按需导入。运行 python scripts/run.py design 查看本表，加 --api zoom_pair 等查参数和示例。

|想让听众看什么|模块|部件|
|---|---|---|
|正文中的位置与并列后果|studio|path_effects、flow、Sketch|
|同图多处局部与图外编号|research_layout|focus_stack、zoom_pair|
|同一横坐标上的原理示意|diagrams|aligned_traces|
|自绘定义、同底图对照与图内标号|studio|Sketch、annotated、evidence_band|
|同源主图与多项解读、局限与改动对读|studio|shared_evidence、correspondence|
|上主区下验证、分支汇合、阶段和同级题签|studio|linked_sections、open_heading、flow、stages、labels、peers|
|独立图与同名表列、图下发现、局部定位|studio|matched_evidence、evidence_band、locate_region|
|组内差、与总体反向、跨情境变号|visual_data|contrast|
|主图跨行、局部分区、配题与解释|studio|grid、figure、figure_title|
|总图框选放大、原图同高对读、共用装置带两组结果|research_layout|zoom_pair、panel_row、linked_panels|
|图中各列对应图下读数、公式与变量解释|research_layout|column_readings、equation_reading|
|共轴趋势、原图分区说明、整页柱图|whole_page|shared_plots、figure_keys、direct_bars|
|同条件配对柱图、区间估计、独立观测对照阈值|evidence_parts|paired_bars、interval_plot、threshold_plot|
|离散状态与图例、多条件小图矩阵、两条竞争机制|evidence_parts|category_grid、comparison_matrix、mechanism_pair|
|流程、绑定连接线、总数分解大括号|evidence_parts|process、flow_link、partition|
|编号说明、引线定位、组间居中分隔线|evidence_parts|note_rows、point_to、divider|
|原始散点、两组区间范围|composition|scatter、twin_ranges|

## 实页与回读

在工作目录运行 python -B -X utf8 "<Skill>/scripts/proof.py" 初排.pptx 新目录 --engine wps --fit。Windows 需 WPS 演示和 pywin32。新稿用 --fit 测量普通文本框，交付新目录中以 fitted- 开头的修正副本（若无待校准框则使用终端打印的原文件）。局改或只查看时去掉 --fit，检查原文件。逐页打开 PNG 并看 report.json 的页码、对象编号与几何提示，结合画面判断。改动后换新目录重跑。

有 LibreOffice 时用 --engine office，需 soffice 在 PATH。无渲染器用 --engine file 做文件检查并另找可用的实际渲染途径。后两者均省略 --fit。内存试改只覆盖顶层文字、表格和备注，图表另核工作簿及数据，组合与隐藏页另查。

用上述部件时，程序按需在 PPTX 旁生成同名 .layout.json，留在工作目录供 proof.py 读取，不交付。report.json 的 layout 列出已关联部件和移动的分隔线。实排副本只自动居中登记过的分隔线，净距不足时看 alerts 返工。图列与读数、框选与放大图、矩阵与图例按生成记录复核。没有记录或文件不匹配时，直接对照原件和实页检查。数值含义仍需回到材料核实。

固定题签超界 label_bounds 和未定位 label_unmatched 要对照实页复查，提示值含字体边界。只核有原生名称的固定签，不能排除其他遮挡。

## 共同坐标

跨图比较可以用 grid 对齐图面，用 whole_page.shared_plots 统一轴域，或用 evidence_parts.paired_bars 比对两组柱。需要逐项对照的真实数据可用 visual_data.compare_points、paired_differences 等核同名类别、参照和单位。图内标注以实际图面坐标为准，保留原始数据与复算依据。特殊场景见[样式迁移](style_transfer.md)、[间距测量](layout_metrics.md)、[检查工具](diagnostics.md)。

同类页对照 review-*.jpg 将主图位置和图数相近、配有原生正文的页面放在一起，report.review 摘出部分数值与定位语句供查找。只覆盖部分顶层对象，单页或自定义对象可能没有提示，仍需逐页看图。

## 图内定位和证据分组

在 native 的绘制函数里按需调用。先打开裁出的图，按实际像素测位置。两路证据分组可先 p.frame(x,y,w,h)，再用 evidence_tab(p,短题,x,y,w) 在框顶居中落一个深蓝梯形短签。框内用短条件、图和读数构成一组。并列同层保持相同顶部，单一大图无需套框。

~~~python
from studio import feature_pin, evidence_tab
# pic 为 panel.put(p,box) 返回的图片。u、v 是相对最终裁图的横纵比例。
feature_pin(p,pic,(u,v),radius=9,tip=(label_left-5,label_middle))
~~~

只圈实测点或能直接读出的局部。引线末端贴对应短注，避开图例和数据。多处对应先按实际纵坐标排序，优先不交叉。必要时只圈不牵线并在图外用同号标识。线重叠时改用局部放大。共用起点的并列处理可用 studio.flow 或原生分支，勿把不同处理串成先后。跨组判断在 p.area(summary=True) 内完成布局后调用 p.summary。

## 逐组构图

两个对象不一定要两栏。共享对象只画一次，分支或汇合先定位共同量。真正并读时，evidence_band 以每幅原图的比例和每项文字的实测宽度计算空间，返回原生图和读数。传 art 为 Panel 或图片路径，自绘时改传 draw(p,区域)。已有共用比例要求时才指定 weight。示意用法如下。

~~~python
from studio import evidence_band
# 各有结果，保留坐标和必要图例
evidence_band(p,box,[dict(title=name,art=image,finding=value) for name,image,value in comparisons],role='section')
# 两路推导只产生一个共同结果，读数只写一次
evidence_band(p,box,[dict(title=name,draw=draw) for name,draw in methods],shared=common_result,role='section')
~~~
