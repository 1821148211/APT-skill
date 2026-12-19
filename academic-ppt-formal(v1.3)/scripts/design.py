"""Suggest editable layouts from the current evidence only."""
import argparse
from pathlib import Path
import json
import re

# Each choice includes a nearby counterexample. These are search cues, never verdicts.
TASKS = {
    'figure_readings': ('主图配对读数','focus 用 figure_readings。图下标对象或线型，旁栏明确比较口径，两值同轴，下接基准、区间或例外。查多行原值时保留表。'),
    'comparison_rows': ('共用条件分组','rows 用 comparison_rows。共用条件只写一次，每行保留对象、实际区别和可比量。各自都有独立图证时改分组。'),
    'trajectory': ('逐时点对读','先核全部相关观测与同一参照，用原图或共轴图呈现过程。差值与区间按时点对应，突出峰值和反例。个体线不能代替组间估计，只有首末值时缩小结论。'),
    'background': ('研究背景|研究现状|研究不足|研究空白|现有方法|迫切需求|为什么做|研究动机|已有基础|可行性|此前|已有证据',
                   '缺口各配一条依据，已有支撑单独归组。先后有据才递进。'),
    'matrix': ('矩阵|交叉|行列|开关状态|开启和关闭|各自前后|四幅|四张图|两种状态|两行两列',
               'grid 固定行列身份。不同条件不共用坐标，改各组独立。'),
    'locate': ('定位|拐点|转折|峰值位置|哪一段|哪一处|哪条曲线|放大|热图|对应位置',
               'locator 或 note_rows + point_to 回指具体区间。只读整图趋势时撤掉引线。'),
    'schedule': ('并行安排|进度|排期|重叠|季度|里程碑|阶段计划|时间表|时间轴|预期成果',
                 '时间重叠按共同时间轴对齐。只问交付物时按里程碑归组。'),
    'feedback': ('回传|反馈(?!加热|意见|问卷|表|收集)|闭环|往返(?!测|运动|行程|扫描|试验|测试|循环)|迭代更新|回流|双向(?:交互|作用|调节|通信|传递)',
                 'stage + flow_link 标明返回的量和更新对象。没有返回量就不闭环。'),
    'branch': ('分支|架构|多源|汇入|共同支撑|共同作用|汇合|多路|分层结构|依赖关系|来源不同|分别输出|共同支持|多输入|多输出|输入.+相加',
               'grid 分开来源和处理层，汇合处标共同产物。并列来源不串成步骤。'),
    'strip': ('各配|逐图|一图一|各有一|分别配|每张图|各自的图|每个案例|三张图|三幅图|两[套种]装置各|分图讲',
              'strip 各图独立作答时才逐行配图、短题和解释。需细读坐标时改并栏或放大。'),
    'track': ('逐行|逐项核|分工况|各工况|达标|超标|合格|满足要求|符合要求|达到要求|能否通过|逐项比较|各组分别|分别得到|条件与结果|[两三四]类检验|各组均值',
              'track 每行一个条件，中间解释，末列对齐同一种量。多指标交叉查数用 table。'),
    'table': ('查表|核账|逐格|验收标准|多指标|对照表|原始值|原值|全表',
              'p.table 行首锁定对象，列名带口径。仅需对读少量差值时另选 reading。'),
    'transfer': ('工序|如何得到|依次|步骤|先.+再|传递|流程|产物|输入输出|处理链|技术路线|转化为|将[^，。]{1,18}转为|得到.+再',
                 'transfer 让上一步输出接下一步输入。并行课题不连箭头。'),
    'shared': ('共题双栏|两项判据共同|同一问题下的两幅图',
               'shared 仅供两幅图共同限定一个判断。总题下各栏按图、浅色判据、解释对齐。独立问题用 pair。'),
    'pair': ('两张图|两幅图|双图|独立证据|各自条件|两组证据|并列|分别验证|并行任务|两种方法|两项实验|独立实验|两[类种套]独立|两[类种]方法',
             'pair 分栏保留各自条件与解释。同组状态交叉对读改矩阵。'),
    'reading': ('差值|相差|差距|多出|少了|提高了|变化量|增幅|降幅|减少了|读数|分别为|百分点|倍数',
                'reading 量名与值上下同轴，指明基准。按条件核查多个量用表。'),
    'explain': ('主图|一张图|同一张|同一幅|曲线|趋势|主要发现|解读|不足|瓶颈(?!块|结构)|局限|研究缺口|如何解释|原因',
                'explain 同图多项发现分题展开，单句短项用原生项目符号。'),
    'term': ('来源|定义|适用|含义|边界|限制|前提|术语|未测|例外|尚未|约束|待验证|未确定|未定',
             'term 短名接一条说明。长问题需要展开时改上下层。')
}

def relation_cues(item):
    """Look across the question and evidence. Return candidates, not scientific claims."""
    if isinstance(item,str):item={'ask':item}
    facts=[str(f) for f in item.get('facts',[])]
    text='；'.join([str(item.get(k) or '') for k in ('ask','point','read')]+facts)
    # Two figures jointly define one interval. A single plot with two curves
    # or two independent tests is not evidence for a shared two-column panel.
    pics=item.get('visual',{}).get('picture')
    if (not item.get('units') and not item.get('records') and pics in (None,2)
            and (pics==2 or re.search(r'两(?:幅|张)(?:图|曲线|子图)|两图|左图.+右图|一幅图.+另一幅图',text))
            and not re.search(r'独立(?:实验|试验|任务|结论)|各自(?:确定|给出).{0,6}(?:区间|范围)|同一(?:张|幅)图|共用图例',text)
            and re.search(r'上[限界]|最高|最大',text) and re.search(r'下[限界]|最低|最小',text)
            and re.search(r'(?:共同|联合|一起|合起来|合并|同时).{0,16}(?:范围|窗口|区间)|取交集',text)):
        yield 'shared','两图给出同一范围的两个边界','确认两图共同限制同一变量，用 shared_title 领两栏。各栏保留判据及依据。'
    if re.search(r'(?:每列|列名|列为).{0,32}(?:每行|行名|行为)|(?:每行|行名|行为).{0,32}(?:每列|列名|列为)',text):
        yield 'matrix','两个方向有各自的身份','固定行列名，交叉位置放对应证据。'
    if (re.search(r'(?:同一|一段|一份|单个|单一|一路|单次).{0,36}(?:同时|分别|联合|共同|多项|多路).{0,8}(?:预测|估计|输出|求出|提取|识别|生成)',text)
            or re.search(r'(?:多项|[两三四五]项)任务.{0,10}(?:共用|共享)',text)):
        yield 'branch','多项任务共用输入','只画一次共同输入，分支逐一连接到各自产物。'
    if re.search(r'(?:每隔|每完成|每经过|每过).{1,22}(?:重测|复测|重新测|再次测|重复测)',text):
        yield 'transfer','按间隔复测','标清一次测量的步骤与再次测量的触发条件。只有返回量改变输入时才用反馈箭头。'
    if re.search(r'(?:一升一降|一降一升|此消彼长|排名不一致|最优.{0,5}不同)',text):
        yield 'reading','指标排序或方向分化','同条件对齐各指标，分别标明方向与单位；精确核数时逐格比较。'
    if re.search(r'依次(?:为|是|达到|约为)\s*[+−-]?\d',text):
        yield 'reading','按对象列举数值','让对象与数值逐一对应，列举本身不构成流程。'
    # Repeated sets of physical units identify rows even without words like “比较”.
    fields=[]
    for fact in facts:
        units=tuple(re.findall(r'\d\s*([a-zA-ZμΩ°℃%％/]+)(?![a-zA-Z])',fact))
        if len(units)>=2 and len(set(units))>=2:fields.append(units)
    if fields and max(fields.count(u) for u in set(fields))>=2:
        yield 'track','多项事实重复同组量纲','按行固定对象、按列对齐各量；多指标查数用表，配原图时保留行内对应。'


def _multiple_figure_refs(source):
    """A citation can suggest a comparison, never prescribe the picture count."""
    prefix = r'(?:图|\bfig(?:ure)?s?\.?)\s*'
    label = r'[S附]?\d+[a-z]?'
    refs = re.findall(prefix + '(' + label + ')', source, re.I)
    if len({v.lower() for v in refs}) > 1:
        return True
    # Compact references such as 图2a、b and 图11、13. Exclude page and formula numbers.
    pair = prefix + r'([S附]?\d+)([a-z]?)\s*(?:、|和|及|与|and\b)\s*(' + label + r'|[a-z])(?=$|[\s，。、；（(]|两|的|局部)'
    for number, suffix, second in re.findall(pair, source, re.I):
        if second.isascii() and second.isalpha():
            if not suffix:
                continue
            second = number + second
        if (number + suffix).lower() != second.lower():
            return True
    return False


def trajectory_question(item):
    if isinstance(item,str):item={'ask':item}
    task=' '.join(str(item.get(k) or '') for k in ('ask','point'))
    return (not re.search('只(?:需|看|比较|问|查).{0,6}(?:首末|末次|终点|两端)',task)
            and bool(re.search(r'时点|时间点|随时间|第\s*[0-9一二三四五六七八九十]+\s*(?:天|周|月|小时|分钟|轮|次)|何时|早期|末次|逐日|各阶段',task))
            and bool(re.search('峰值|反转|趋稳|拐点|持续|回落|收窄|最(?:大|小).{0,8}(?:差异|差距|差值)|(?:差异|差距|差值).{0,8}最[大小]',task)))


def suggest(item):
    """Use the question and existing evidence, before author-supplied units."""
    if isinstance(item,str):
        item={'ask':item}
    main=' '.join(str(item.get(k,'') or '') for k in ('point','read'))
    detail=' '.join(str(v) for v in item.get('facts',[]))
    reasons={}
    def add(k,v,why):
        reasons.setdefault(k,[]).append((v,why))
    for k,reason,_ in relation_cues(item):
        add(k,12 if k=='shared' else 9,reason)
    for k,(pattern,_) in TASKS.items():
        for text,weight in ((item.get('ask') or '',7),(main,4),(detail,1)):
            if k=='transfer':
                text=re.sub(r'依次(?=为|是|约为|达到\s*[+−-]?\d)','',text)
            hits=list(dict.fromkeys(re.findall(pattern,text)))
            if hits:
                add(k,weight+min(2,len(hits)-1),'、'.join(hits[:3]))
    # Older outlines identify exhibits in source and preserve exact anchors in keep.
    # Never turn a citation into a mandatory figure, or use link (the next question).
    source=str(item.get('source',''))
    if not item.get('need') and not item.get('cells') and not item.get('points'):
        if re.search(r'(?:表|\btables?\.?)[ \t]*[S附]?(?:\d|[IVX]+\b)',source,re.I):
            add('table',2,'出处含表号，先核是否需要逐格查数')
        if re.search(r'(?:图|\bfig(?:ure)?s?\.?)[ \t]*[S附]?\d',source,re.I):
            add('explain',2,'出处含图号，先核原图')
    anchors=[str(v[0] if isinstance(v,list) and v else v).strip() for v in item.get('keep',[])]
    # Do not infer a comparison merely because two unrelated metrics are present.
    quantity=re.compile(r'[<>≈≤≥±+−-]?\s*(\d+(?: \d{3})*(?:\.\d+)?)\s*'
                        r'([%％‰°μΩa-zA-Z/²³]+|秒|次|倍|件|年|圈|层|天|小时|分钟|毫米|张|只)?')
    values={}
    for v in anchors:
        m=quantity.fullmatch(v)
        if m and (m[2] or '.' in m[1]):
            values.setdefault((m[2] or '').replace('％','%'),set()).add(m[1])
    for m in quantity.finditer(detail):
        if m[2] and (not m.start() or not detail[m.start()-1].isascii() or
                     not detail[m.start()-1].isalnum()):
            values.setdefault(m[2].replace('％','%'),set()).add(m[1])
    if any(len(group)>=2 for group in values.values()) and not item.get('records'):
        add('reading',1,'同单位读数或多项小数，先核共同基准')
    if item.get('records'):
        from evidence_parts import unit_kind
        add(unit_kind(item['records']),6,'已绑定的记录')
    if item.get('cells') or 'table' in item.get('need',[]):
        add('table',5,'表内交叉读数')
    if item.get('points') or 'chart' in item.get('need',[]):
        add('explain',2,'图表')
    visual=item.get('visual',{})
    pictures=max(visual.get('picture',0),item.get('need',[]).count('picture'))
    # A figure count is only a fallback. Several figures can belong to one task.
    # Resolve citation ties by the reading task, never by the order of TASKS.
    task_text=' '.join((str(item.get('ask') or ''),main,detail))
    grid_needed=(item.get('cells') or 'table' in item.get('need',[]) or visual.get('table')
                 or re.search('逐格|交叉查|查表|原始值|全表|缺测|多指标|逐项核|[三四五六七八九]组|各时点',task_text))
    fixed=item.get('records') or item.get('units') or item.get('points') or 'chart' in item.get('need',[])
    fig_ref=re.search(r'(?:图|\bfig(?:ure)?s?\.?)[ \t]*[S附]?\d',source,re.I)
    has_fig=(pictures==1 or (not pictures and fig_ref)) and not _multiple_figure_refs(source)
    # A range, CI or one decimal does not establish a pair of observations.
    comparison=re.search(r'差异|相差|差值|均值|平均|两组|对照|分别为|组间|百分点|高于|低于',task_text)
    pair_values=any(len(g)==2 for g in values.values())
    joint_source=bool(fig_ref and re.search(r'(?:表|\btables?\.?)\s*[S附]?\d',source,re.I))
    one_contrast=joint_source and re.search('组间|对照|两组|差异最大|最大差异',task_text) and re.search(r'\d+\.\d+',task_text)
    if (trajectory_question(item) and not fixed and not item.get('cells') and not visual.get('table')
            and 'table' not in item.get('need',[]) and not re.search('逐格|交叉查|查表|原始值|全表',task_text)):
        add('trajectory',17,'判断依赖多个时点')
    elif not fixed and not grid_needed:
        if (has_fig and not any(k in reasons for k in ('locate','matrix','strip','pair','shared'))
                and comparison and (pair_values or one_contrast)):
            add('figure_readings',14,'单图和定量比较，先核能否归为两个同口径值，只有一个估计时单列并附区间')
        elif (not pictures and not fig_ref and re.search('随机分|分为两组|两组条件|共同条件|统一工况|相同工况|分组对照',task_text)
                and not re.search('多组|[三四五六七八九]组|分层随机|各自独立|多阶段',task_text)):
            add('comparison_rows',13,'共同条件下比较分组')
    if item.get('units',{}).get('shared'):
        add('shared',20,'已登记同一问题的两项判据')
    elif visual.get('flow_arrow') or item.get('units',{}).get('transfer'):
        add('transfer',6,'已有传递关系，逐段核对输出如何供下一步使用')
    elif visual.get('main')==2 and pictures>=2:
        add('pair',5,'两组主题，先按任务归图。每组多层时用独立分框')
    elif pictures==1:
        if not visual.get('picture') and _multiple_figure_refs(source):
            add('pair',3,'出处涉及多幅图或分图，先核各图是否独立作答。共享坐标保留整图，存在输入输出关系时按传递组织')
        else:
            add('explain',2,'有图')
    elif pictures==2 and not (item.get('units') or item.get('records')):
        add('pair',3,'两图')
    elif pictures>=3 and not reasons and not item.get('units'): add('strip',2,'多图')
    for k in item.get('units',{}):
        if k in TASKS: add(k,1,'预选')
    return [(k,' / '.join(why for _,why in reasons[k])) for k in
            sorted(reasons,key=lambda k:-sum(v for v,_ in reasons[k]))][:2]

PARTS={k:(q,v) for k,q,v in (row.split(' ',2) for row in """A1 难题|技术对象|标题分两段|两段标题 对象与难题并排，两段都短才横拼，允许斜切。
A2 限定条件|共同条件|共同工况 深色总题下接同宽的浅色条件条，只写全组通用条件。
A3 层名|长标题|长题 短色签接长题，解释从下一行起。
A4 短名|细线 短名与解释以短竖线分开，优先白底，少用大面积浅色填充。
A5 角签|阶段名 左上角窄签标阶段，留出上部图面。
A6 总题|子题|图下分题 统领整排的总题条覆盖首末栏，子题共线。深色总题下需逐栏对应的图下判据分题各领说明时，必须用同高浅色直角条，图注不加。独立任务保留各自主签。仅作局部分组时可用窄总签。
B1 阶段|任务分解 外侧圆写短阶段名，旁边列任务，题下写执行内容。
B2 贴边|压边|圆号|序号压在 贴边圆号的圆心对齐框边中点，数字双居中。用 edge_badge。
B3 两位数|大号 短编号与短题优先同行。确需沿下方图心定位时，可将大号置于短题上方。
B4 方号|分项 方号与短题等高，下接可编辑方块事实项，组间留短竖线。
B5 来源|采样对象|两行字段|对象签 对象签旁固定两行字段，来源和内容逐行对齐。
B6 竖签|现状 两字竖签均贴各自说明的左侧，不镜像到外缘。
C1 逐图|独立小图|小图贯穿|小图跨|标题只占文字 小图跨题文两行，短题只占文字区。用 strip。
C3 共图|共用图|两端|两侧各解释 左右解释就近对应同一主图的两端。
C5 插图|截面 各样本插图在同一角，视角说明共用，保留比例尺。
C6 装置|实测曲线|逐行对照曲线 行首标方法，同排放装置、曲线、条件和结果。每行一张曲线图时用 measurement_rows。
D1 图例|色块 图例色块与术语同行，有独立解释时再另起一行。
D2 双轴|左右轴|两条轴|双纵轴 两轴量名必须对称，色块同行，优先写长度（mm）、倾角（°）等量名（单位）。
D3 散点|投影 点上标数，向下投影到横轴，非整刻度数值放在线脚旁。
D4 同类标记|两处 两处同类结构用同色框，合并后引出一次名称。
D5 取值|计算式|取样位置 取样线标明时点，计算式就近放在空白处。
D6 拐点|多条曲线|同号|图内编号|编号配对 同号连接图内位置与图外条件和变化，核每个落点。
E1 累计|峰值 累计量和统计范围在上，峰值条件与对应量在分隔线下。
E2 双图|热图 两图靠外，同条件读数向中间靠拢，同色空心框回指原格。
E3 标准差|置信区间|不确定度|估计值|误差范围 主值突出，误差缩小一级并带单位，正负号对齐，写清统计口径。
E4 差值|相差 上方说明双方口径，小框单列差值方向和范围。
E5 门槛|达标|阈值 同一对象的多项要求可并成一行，不等号随数值突出。
E6 肘形|框选|引出判断|折线引|框中原值 框住原值再引向判断。必要时用 elbow_note，起点尽量在边中点，只用一个原生肘形箭头，禁止拼线。
F1 共同作用|同时满足|多个约束|加号并列 多个约束用非数学加号并列，末端写共同要求。
F2 共同证据|双折角 两侧双折角向内指同一证据，不表示因果。
F3 反馈|回传|往返(?!测|运动|行程|扫描|试验|测试|循环)|迭代更新 仅在实际迭代的步骤间画往返，分别标出两向传递量。
F4 工序|折返 工艺间用粗箭头，两行折返必须显式连接转角。
F5 交接|传递量 把交接量放在相邻组间窄缝，不能压图。
F6 分支|分别输出 两端各自分支，中间逐行配对，不强拼不同数量的项目。
G1 同一对象|同一试件|固定对象|每列固定 每列固定一个对象，上下切换不同证据。
G2 手段|用途 中间共图，两侧分别交代测量手段和用途。
G3 共同进展|并列方法 同级方法分别对图，下方用一条短签收住共同进展。
G4 接收|通道 来源、同色箭头、接收端同行，交叉项另写一句。
G5 测点|试验编号 图中测点与表格行名用相同编号。
G6 矩阵|开关状态|色块图|彩色方块|颜色区分|行列名 行列名各写一次。分类用 category_grid 生成彩色方块和图例。连续量用 grid 排列，核色标、单位和缺测。
H1 原文|摘录|引文 摘录和讲者判断上下分开。用具体对象说明能推出什么，慎用空泛的“边界”“基线”等词。专业术语有准确定义时保留。
H3 异常项|异常行 连同处置动作一起看才框整行，关键数据单格强调。
H4 产物|步骤 上层总题，浅签标阶段，方块列操作，输出齐底。
H5 工期|季度|进度 子任务各占一行，共用时间轴，保留交叠。
H6 总结|结论 一枚总签带出结论、依据和适用条件，各答一件事。""".splitlines())}


def local_choices(item):
    text=item if isinstance(item,str) else ' '.join(str(item.get(k,'')) for k in ('ask','point','read'))
    text=re.sub('反馈加热|反馈意见|反馈问卷','',text)
    hits=[k for k,(q,v) in PARTS.items() if re.search(q,text)]
    if (re.search(r'共用|共享|通栏|总题|总标题',text)
            and re.search(r'主标题|总题|总标题|深色题',text)
            and re.search(r'左图.*右图|两幅图|两张图|每张图|各图',text)
            and re.search(r'说明|解释|判据|分题',text)):
        return ['A6']+[k for k in hits if k!='A6']
    return hits


def evidence_checks(item):
    """Planning cues only. Never infer a missing experiment from missing words."""
    point=str(item.get('point') or '')
    text=' '.join((str(item.get('ask') or ''),point))
    anchors=' '.join(str(v) for k in ('keep','facts','cells','points') for v in item.get(k,[]))
    if re.search(r'最优|第一|领先|反转|反超|反例|推翻|更快|更高|更低|优势|优于|不及',text) and re.search(
            r'低于|小于|不超过|至多|至少|高于|以内|以下|以上|低湿|高湿|窗口|时间窗|\d\s*(?:min|分钟|小时|秒|%|℃)|[<>≤≥]',text+anchors):
        yield '对照边界','回查原主张是否含端点，双方是否有共同时间窗、样本和测法。仅在范围外落后限制外推。缺共同起点时不宣称排序反转。'
    if (re.search(r'模型.{0,12}(?:估算|预测|计算|拟合|推断)|(?:训练|拟合|建立).{0,8}模型|算法.{0,8}(?:计算|预测|估算)',point)
            and not re.search(r'成本|耗时|用时|加速|代价|瓶颈|相比|替代|无需|解决|受限|降低|节省|避免|保留.{0,8}精度',point+anchors)):
        yield '方法价值','回原文查原方法的代价或局限、新方法的输入和产物用途。选择依据若只在讲稿，补到正文并绑定关键原词。'
    if (re.search(r'新.{0,6}(?:体系|材料|工况|数据集|样本)|外部验证|跨域|迁移至',text)
            and not re.search(r'未(?:被|参与|用于|参加|纳入|见)|独立测试|留出|训练外|重新拟合|重新训练|重新标定|外部测试',text+anchors)):
        yield '适用范围','查新对象与训练、标定或对照样本的关系。来源未说明时保留未知，不能推定独立验证。'
    if (re.search(r'候选|(?:选用|选定|入选|筛选|优选).{1,12}|最优方案',point)
            and not re.search(r'依据|基于|由于|因为|按.{1,12}(?:筛|选)|相比|优于|兼顾|权衡|淘汰|满足.{0,12}(?:要求|条件|阈值)',point+anchors)):
        yield '取舍依据','区分为什么选这个对象与如何确定其参数。涉及对象选择时，核对备选项和决定取舍的证据，单纯区间计算可略。'


def split_checks(items):
    """Audit explicit repeated holdouts. Never infer membership from prose."""
    from decimal import Decimal,ROUND_HALF_UP
    from collections import defaultdict
    for i,item in enumerate(items,1):
        if 'split_audit' not in item:continue
        cfg=item['split_audit']
        try:
            ids=cfg['members']
            if not isinstance(ids,dict) or not ids or any(not isinstance(v,list) or not v or
                any(not isinstance(x,str) or not x.strip() for x in v) or len(v)!=len(set(v)) for v in ids.values()):
                raise ValueError('测试集名单为空、重复或格式错误')
            seen=defaultdict(list)
            for k,group in ids.items():
                for x in group:seen[x].append(k)
            shared=[x for x,g in seen.items() if len(g)>1]
            if shared:
                x=max(shared,key=lambda x:len(seen[x]))
                yield [i],f'{len(shared)} 个对象跨组复用，例如 {x} 出现在 {seen[x]}。不能按独立重复解读。'
            if len(set(map(len,ids.values())))>1:
                yield [i],'测试集大小不等。逐组等权均值与合并测点的误差口径不同。'
            for part in cfg.get('partitions',[]):
                flat=[x for k in part['groups'] for x in ids[k]]
                expected=set(part['population'])
                if set(flat)!=expected or len(flat)!=len(set(flat)):
                    yield [i],f"分区 {part['groups']} 缺少 {sorted(expected-set(flat))}，额外 {sorted(set(flat)-expected)}，重复 {len(flat)-len(set(flat))} 次。回查原表，不自行补齐。"
            a,b=cfg['series']
            if a==b:raise ValueError('需要不同系列')
            data={k:{} for k in (a,b)}
            for name,key,value in item['points']:
                if name not in data:continue
                if key in data[name]:raise ValueError('同组读数重复')
                data[name][key]=Decimal(str(value))
            if any(set(m)!=set(ids) for m in data.values()):raise ValueError('两系列与名单的组号不一致')
            if cfg['better'] not in ('lower','higher'):raise ValueError('声明指标方向')
            against=[k for k in ids if not (data[a][k]<data[b][k] if cfg['better']=='lower' else data[a][k]>data[b][k])]
            yield [i],f'{a} 相对 {b} 未严格占优的组号 {against}，共核 {len(ids)} 组。'
            for name,m in data.items():
                avg=sum(m.values())/len(m)
                yield [i],f'{name} 逐组等权平均 {avg}（表内单位）'
                if name in cfg.get('reported',{}):
                    r=Decimal(str(cfg['reported'][name]))
                    if avg.quantize(r,rounding=ROUND_HALF_UP)!=r:
                        yield [i],f'{name} 原报 {r} 与按表复算舍入不同。核精度与权重，分列两种口径。'
        except (KeyError,ValueError,TypeError,ArithmeticError,AttributeError) as exc:
            yield [i],f'split_audit 输入不完整或无效：{exc}'


def story_checks(items):
    yield from split_checks(items)
    if len(items)>1:
        # Object counts are a rehearsal priority, not a quality or density score.
        def load(e):
            return (len(e.get('need',[]))+len(e.get('figures',[])),
                    sum(len(e.get(k,[])) for k in ('points','cells','facts')),len(e.get('point','')))
        i=max(range(len(items)),key=lambda n:load(items[n]))
        if load(items[i])[0]>=2 or load(items[i])[1]>=4:
            yield [i+1],'优先试排此项。用实际图幅、最长图例和带单位的读数检查证据归属与框底净距。'
    # A planning aid. Return evidence indexes and inspectable omissions, never a grade.
    from collections import defaultdict
    def norm(value):return re.sub(r'[\W_]+','',str(value)).casefold()
    points=defaultdict(list)
    links=defaultdict(list)
    for i,e in enumerate(items,1):
        point=norm(e.get('point',''))
        link=norm(e.get('link',''))
        if point:points[point].append(i)
        if link and i<len(items):links[link].append(i)
        if point and point==link:
            yield [i],'link 复述了本项判断。后面哪条证据会改变它？已回答则注明闭合。'
        if i<len(items) and link:
            nxt=items[i]
            # Trigger only when the author names a specific exhibit as the next evidence.
            for typ,num in re.findall(r'(图|表)\s*([0-9]+[a-zA-Z]?)(?![0-9a-zA-Z])',str(e.get('link',''))):
                raw=' '.join(str(nxt.get(k,'')) for k in ('point','source','ask','read'))
                token=r'图|fig(?:ure)?s?\.?' if typ=='图' else r'表|tables?\.?'
                if re.search('下一[页项步]|接着看|转到|随后看',str(e.get('link'))) and not re.search(
                        rf'(?:{token})\s*{num}(?![0-9a-zA-Z])',raw,re.I):
                    yield [i,i+1],f'前项指向{typ}{num}，后一项未明列。核对图表来源、合页去向或过渡是否已过时。'
        if trajectory_question(e):
            yield [i],'核全部相关时点。已有点估计和上下界可用 interval_plot。只有个体轨迹或两个端点时，保留实际证据范围。'
        if re.search('等效|完全一致|没有影响|同样有效',point) and re.search('不显著|未达显著|未检出',str(e)):
            yield [i],'核是否有等效设计、界值与区间。常规差异检验未显著不能单独支持等效。'
    for i,e in enumerate(items,1):
        if 'trace' not in e:continue
        trace=e['trace']
        if not isinstance(trace,dict):
            yield [i],'trace 应按方法、结果和边界列出证据来源'
            continue
        if not e.get('ask'):
            yield [i],'结论缺可由实页回答的追问'
        for role,label in [('method','方法与对照'),('result','决定性结果'),('limit','适用边界')]:
            refs=trace.get(role)
            if not isinstance(refs,list) or not refs:
                yield [i],f'待补{label}，或核实该判断是否需要这一项'
                continue
            for ref in refs:
                if not isinstance(ref,list) or len(ref)!=2 or type(ref[0]) is not int or not 1<=ref[0]<=len(items) or not isinstance(ref[1],str) or not norm(ref[1]):
                    yield [i],f'{label}引用无效，使用 [证据序号, 原文锚点]'
                    continue
                n,phrase=ref
                target=items[n-1]
                values=list(target.get('facts',[]))
                for key in ('cells','points'):
                    values.extend(' '.join(map(str,row)) for row in target.get(key,[]))
                def identity(v):return re.sub(r'\s+','',str(v)).replace('−','-')
                if identity(phrase) not in map(identity,values):
                    yield sorted({i,n}),f'{label}未绑定到第{n}项的 facts、cells 或 points：{phrase}'
                elif not target.get('source','').strip():
                    yield [n],f'{label}缺可回查来源'
        for key in trace.keys()-{'method','result','limit'}:
            yield [i],f'未识别的追溯项 {key}'
    for group in points.values():
        if len(group)>1:yield group,'多项使用同一判断。若只是重复措辞可合讲，若有独立实验，点明改变的条件和新增依据。'
    for group in links.values():
        if len(group)>=3:yield group,'多个过渡完全相同。保留共同终点，核每个分支实际补了哪项证据。'


def transfer(item):
    if isinstance(item,str):item={'ask':item}
    t=' '.join(str(item.get(k,'')) for k in ('ask','point','facts','read'))
    if re.search('验证|留出|独立测试|测试集',t):
        yield '从前页回指一个具体样本，在本页名单里找它。若未列或身份不确定，把范围写在当前结果旁。'
    if re.search('上限|下限|达标|超限|超标|临界值|阈值|门槛',t):
        yield '同一量的多个独立类别共用明确上限或下限时，查 threshold_plot。需查分母时用表，需指临界点时用图。缺判据来源、各组门槛不同或严格不等式时不用。'
    if item.get('scale_group') or re.search('同尺度|同一刻度|排序反转|同序双图|同一指标.{0,10}(?:工况|条件)',t):
        yield '相同指标与对象的两种条件，用 paired_bars 对齐类别、系列、坐标。单位或分母不同时先取消共轴。'
    if re.search('独立图证|各自.{0,6}(?:验证|依据|结论)|三项实验|三种表征',t):
        yield '两三组各有图与解读时查 evidence_columns。若沿同一变量看变化，用共享图题和图间留白。'
    if re.search('公式|量纲|推导|正则项|目标函数',t):
        yield '把决定方向的项与实际代入上下对齐，旁边对照量纲和适用条件。符号定义不排成步骤。'
    if re.search('缺测|权重|加权|分母|百分点',t):
        yield '对照各组分母、目标人群及缺失范围。原表可用 run.py contrast，实测与假设分行。'
    if re.search('消融|外推|泄漏|留出|训练集|泛化',t):
        yield '按独立对象核划分、选参和预处理。拆掉一个模块时若又换了输入或重训方式，图题收窄到组合比较。'


def recommend(item):
    for hint in transfer(item):print('试排',hint)
    if isinstance(item,dict):
        if trajectory_question(item) and 'trajectory' not in dict(suggest(item)):
            print('整体构图',TASKS['trajectory'][1],'保持已绑定证据，局部重点只用于辅助定位。')
        for topic,advice in evidence_checks(item):
            print('首稿回查',topic,advice)
        if item.get('records'):
            from evidence_parts import bound_kind
            print('已绑定部件（必做）',bound_kind(item['records']))
        if not trajectory_question(item) and (item.get('units',{}).get('reading')==2 or
                (len(item.get('records',[]))==2 and all('label' in row for row in item['records']))):
            if item.get('need',[]).count('picture')==1 and not item.get('cells') and not item.get('points') and 'table' not in item.get('need',[]) and item.get('visual',{}).get('picture',1)==1:
                print('一幅图配两个读数，先试 figure_readings，caption 明示图例。旁注放区间、检验或例外，不再复写上方两值。')
        required={k:item[k] for k in ('need','units','visual') if item.get(k)}
        if required:print('同页必备',json.dumps(required,ensure_ascii=False))
    question=item if isinstance(item,str) else str(item.get('ask') or '')
    for pattern,advice in (
        ('图上.*(?:问|设疑).*图下.*答','直接陈述判断，条件与证据就近排。'),
        ('梯形.*(?:题|签|压框)|主签压框.*试验时刻','改用矩形题签。'),
        ('现象.*(?:分支|分叉|分出|多个).*(?:假设|解释)','每项解释与相应的检验方法同行。')):
        if re.search(pattern,question):
            print(advice)
            return []
    tasks=suggest(item)
    if not tasks:
        print('根据证据归属自行选版。单一判断可以直接配原图、原表或短句。')
    if tasks and tasks[0][0] in ('figure_readings','comparison_rows','trajectory'):
        tasks=tasks[:1]
    for task,why in tasks:
        print(task,'（'+why+'）',TASKS[task][1])
    for _,why,action in relation_cues(item):
        print('核实后必做',why,action)
    for code in local_choices(item)[:3]:
        print(code,PARTS[code][1])
    return [task for task,_ in tasks]


def table_findings(cells):
    """Column-specific observations, only for fully numeric and consistently marked rows."""
    from decimal import Decimal
    rows={}
    for label,col,text in cells:
        rows.setdefault(label,[]).append((col,str(text).strip().replace('−','-')))
    if not 1<=len(rows)<=4:return
    for name,pairs in rows.items():
        if not all(re.fullmatch(r"[+-]?\d+(?:\.\d+)?",col.strip()) for col,_ in pairs):continue
        if len(pairs)<3 or len({x.endswith('%') for _,x in pairs})!=1 or not all(
                re.fullmatch(r'[+-]?\d+(?:\.\d+)?%?',x) for _,x in pairs):continue
        nums=[Decimal(x.rstrip('%')) for _,x in pairs]
        if min(nums)==max(nums):continue
        def pos(value):return '、'.join(col for (col,_),v in zip(pairs,nums) if v==value)
        yield f'{name} 的最小值在 {pos(min(nums))}，最大值在 {pos(max(nums))}。'


def resolved_task(e,cues,img,chart,table):
    """Distinct relationships come before generic object counts. No fabricated data."""
    text=' '.join(str(e.get(key) or '') for key in ('ask','point','read','facts'))
    hit=lambda pat: bool(re.search(pat,text))
    if e.get('bounds'):return
    if img and hit(r'放大|局部细节|全貌.{0,8}局部|母图|局部.{0,6}全图'):
        return ('全图与局部','用 zoom_pair 从同一原图框出局部，图内标记和放大范围共用一组坐标。'
                '用 open: 写明对应位置。','检查两处能否辨认同一特征。若只需看局部，直接用 panel_crop 并带上轴与图例。')
    if table and chart:
        return ('图与表的对应','同批对象、同一顺序用 open: 写出表行如何对应图中类别，p.table 留分母或精度，图标方向和差异。'
                '表格登记 cells，图表登记 points。','若图表重复全部信息，保留更能回答问题的一种。独立问题分别有判断时用 parallel。')
    if img and table and hit('测点|编号|对应|位点|对照|表中|同顺序|同序|从左到右|增量|读数'):
        return ('位置与读数','原图横排近等距对象用 column_readings 让下方表列正对各项。其他位置按图中编号排 p.table 的行，难找的测点才加 locator。用 open: 写明对应关系。',
                '原图和表中对象不完全相同时，逐项标明缺项。')
    if not (img or chart or table) and 'feedback' in cues and hit('回传|更新|闭环|回到|修正|迭代|回流|重新|调节'):
        return ('反馈与更新','用 stage 和 flow_link 让返回量连到实际更新的节点，structure="flow"。',
                '正向与反向各写传递量。若只是重复观测或意见反馈，撤掉回线。')
    if not (img or chart) and 'schedule' in cues and hit('工期|排期|季度|并行安排|里程碑|进度表|时间表|阶段计划'):
        return ('时间与任务','用 p.table 或 grid，行固定任务，列按真实起止时间对齐，共用时间轴。',
                '缺少起止时间改用 tracks 对齐阶段与可验收产物，不画比例工期。')
    if table and not img and e.get('cells'):
        vals=[str(c[-1]).strip() for c in e['cells'] if isinstance(c,(list,tuple)) and len(c)==3]
        if (len(vals)>=4 and 1<len(set(vals))<len(vals)
                and all(re.fullmatch(r'[^\d\s]{1,6}',v) for v in vals)
                and hit('状态|组合|工况|条件|分组|矩阵|哪些|缺测|开关|覆盖')):
            return ('分类与交叉','先固定行列名。只读状态可用 category_grid，标签与颜色一起编码。',
                    '若已用 cells 锁定原生表则保留 p.table，不能用色块顶替精确值。连续量不用分类色。')
    if chart and not img and not e.get('bounds') and hit(r'超限|门槛|达标|限值|阈值|上限|下限|合格'):
        return ('独立观测与判据','同一指标有共同且明确的包含等号的判据，可用 threshold_plot。'
                '让听众能指到越线的对象和读数。','不同规则或分母改变判断时，改用原表逐组查。不能把离散点连成趋势。')
    if img>=3 and not (chart or table):
        if img==3 and hit('共同原理|同一装置|共用示意|共用流程|同一机理|共用装置|共同机制|原理图|共同示意|机理示意'):
            return ('共用图与两项观测','同一示意下的两组局部证据用 linked_panels，结构 rows。'
                '把共用条件放在图前，各组读数与解读各归图旁。','若三项独立，改 evidence_columns。若要细读坐标，先放大原图，不能缩成小图凑一页。')
        if hit('同一试件|同一对象|每列|每行|同一批|多种表征|样本编号') and img>=4:
            return ('多图交叉','用 grid 固定一个方向的对象、另一个方向的证据类型，同一行或列只标一次条件。',
                    '必要坐标无法辨认时，保留最有辨别力的一组与反例，上下页同位比较。')
        if hit(r'各自|分别|各有|每种|每项|各组|各项|每个') and img==3:
            return ('三项同级工作','各有独立解释时用 evidence_columns。若是同一张图的有序子图，用 panel_row，保留共用量名和共同图例。',
                    '先量最小判读字形。若要靠记忆补图例，撤一栏或用主图与局部。')
    if img>=2 and not (chart or table) and 'shared' not in cues and hit('同尺度|同坐标|共用轴|共享轴|同一坐标|同一指标|同一变量|同一时间|同一时刻|相同量程'):
        return ('同尺度子图','用 panel_row 同高对齐，原图条件和读数各归其图，共用条件只写一次。'
                '用 open: 指出固定什么、变化什么。','图框等宽不代表轴相同，核起止值、对数倍率和单位。不同轴不可直接比较视觉斜率。')
    if not (img or chart or table) and hit('公式|量纲|代入|方程|表达式|分母为|解析式'):
        return ('公式与实测','用 equation_reading 放可编辑表达式、符号与同单位代入，实测值或极限检验靠近对应项。',
                '公式和近似条件同时出现。无数据时只讲符号和方向，不造代入值。')


def specific_choices(item,title):
    """Show at most one local instruction in default output, gated by its evidence."""
    priority={'反馈与更新':'F3','位置与读数':'G5','时间与任务':'H5','分类与交叉':'G6',
              '多图交叉':'G1','全图与局部':'E6','共题双判据':'A6','独立观测与判据':'E5'}
    name=title.split('  ')[1]
    if name in priority:
        yield priority[name]
        return
    choices=local_choices(item)
    for code in ('H3','D2','D6','G5','C3','E1','E3','F6','F5','G1','C6','E4','D5','G6','E6','H1','C1','F4','E5'):
        if code not in choices:continue
        text=' '.join(str(item.get(k) or '') for k in ('ask','point','read'))
        if code=='E1' and not ('峰值' in text and '累计' in text):continue
        if code=='F6' and name!='过程关系':continue
        if code in ('D6','C3','G5','E6','G1','C6','C1') and not (
                item.get('figures') or 'picture' in item.get('need',[]) or item.get('visual',{}).get('picture')):continue
        yield code
        return


def api_help(query,parser):
    """Read public signatures from source even when the presentation dependencies are absent."""
    import ast
    folder=Path(__file__).resolve().parent
    entries={}
    for file in ('rich_deck','evidence_parts','research_layout'):
        path=folder/(file+'.py')
        if not path.is_file():continue
        tree=ast.parse(path.read_text('utf8'))
        for node in tree.body:
            if isinstance(node,ast.ClassDef) and node.name in ('Deck','Page'):
                for fn in node.body:
                    if not isinstance(fn,ast.FunctionDef):continue
                    init=fn.name=='__init__' and node.name=='Deck'
                    if fn.name.startswith('_') and not init:continue
                    if bool(fn.decorator_list) and any(ast.unparse(x)=='property' for x in fn.decorator_list):continue
                    fn.args.args=fn.args.args[1:]
                    name='Deck' if init else fn.name
                    prefix='' if init else 'Page.' if name=='on_template' else 'd.' if node.name=='Deck' else 'p.'
                    entries[name]=(file,node.name,prefix,fn)
            elif file!='rich_deck' and isinstance(node,ast.FunctionDef) and not node.name.startswith('_'):
                entries[node.name]=(file,node.name,'',node)
    label=query.rstrip('()').split('.')[-1]
    if label in ('Page','page'):label='on_template'
    if label=='deck':label='Deck'
    if label=='all':
        print('d 是 Deck，p 是 d.body 或 Page.on_template 返回的正文页。用 --api 名称查用法。')
    elif label not in entries:
        from difflib import get_close_matches
        parser.error('未找到部件 '+query+'。相近名称 '+str(get_close_matches(label,list(entries)))+'，用 --api all 查目录。')
    for name,(module,symbol,prefix,fn) in entries.items():
        if label not in ('all',name):continue
        if label!='all':print('from '+module+' import '+symbol)
        print(prefix+name+'('+ast.unparse(fn.args)+')')
        if label=='all':continue
        notes={
            'body':'purpose 取 context / method / finding / plan。source 可直接传一项 evidence，focus 用实排原词列表，read 写判断所依的主区与对应项。structure 取 focus（单个图或表）、parallel（独立分组）、shared（共题双图）、rows、notes、locate、flow 或 open: 加至少六字的具体对应关系。返回 p。',
            'text':'常用角色 body、subheading、dark_label、pale_label、independent_condition、local_result。正文单层项目 marker="Ø"，两行同义组可传二元组。body、short_body 预计两行时优先在标点处折行，balance=False 保留自然折行。强调原词用 highlight，开头加粗用 bold_prefix。',
            'table':'rows 含表头，widths 为各列宽，height 是全表总高，单位 pt。emphasize=[(2,3)] 标红含表头的第 2 行第 3 列。格内多个量只强调一个，例 (2,3,"6%") 仅标红唯一的 6%。提纲 cells 仍用 [行名,列名,整格实排文字]。',
            'claim':'例如 p.claim(fig,caption,explanation)。传入原生对象，各项直接作证。省略总述时须指定 claim=页面上实际判断对象。',
            'save':'d.save("talk.pptx",story="outline.json")。已有文件换新名。输出同名 .plan.json 和 .json。终审也用同一份 --story。',
            'Deck':'通用整稿 d=Deck(标题,portable=True,cover_notes=开场讲稿)，仅正文节选 d=Deck(portable=True)。未指定保护原件时不要调用无参数 Deck()。'}
        print(notes.get(name) or ast.get_docstring(fn) or '查 references/native_workflow.md')
        section={'threshold_plot':'判据与独立观测','paired_bars':'两种并排读法','evidence_columns':'两种并排读法'}.get(name)
        if section:print((folder.parent/'references/fieldwork.md').read_text('utf8').split('## '+section)[1].split('## ')[0])


def board(items):
    """One working hypothesis per question. Prefer real data and bindings over topic words."""
    from collections import Counter
    previous=None
    mentioned_header_groups=False
    for index,e in enumerate(items,1):
        visual=Counter(e.get('need',[])) | Counter(e.get('visual',{}))
        art=e.get('figures',[])
        img=max(len(art),visual['picture'])
        cells=e.get('cells',[])
        points=e.get('points',[])
        text=' '.join(str(e.get(k,'')) for k in ('ask','point','read'))
        def labels(rows,col):
            return list(dict.fromkeys(str(r[col]) for r in rows if isinstance(r,list) and len(r)==3))
        def few(values):
            return '、'.join(values[:3])+('等' if len(values)>3 else '')
        def axes(rows):
            return '行看'+few(labels(rows,0))+'，列看'+few(labels(rows,1))
        cues=[k for k,_ in suggest(e)]
        lock=next(iter(e.get('units',{})),None)
        if e.get('records'):
            from evidence_parts import bound_kind
            lock=bound_kind(e['records'])
        with_chart=points or visual['chart']
        with_table=cells or visual['table']
        anchors=[x for x in e.get('facts',[]) if isinstance(x,str)] or [x for x in e.get('keep',[]) if isinstance(x,str)]
        constant=[x for x in anchors if re.search('不变|固定在|保持一致',x)]
        task=resolved_task(e,cues,img,with_chart,with_table) if not lock else None
        if task:
            key,first,extra=task
        elif img and len(constant)>=2 and not lock and not with_table and not with_chart:
            key='控制变量'
            first='以'+few(constant)+'分别确定比较组。将读图条件贴到各自子图，按相同标记读变化。'
            extra='若两项同时改变，删去单因素归因；若只有一张多联图，保留原图共用图例。'
        elif img==2 and visual['result']>=2 and not with_chart and not with_table and not lock:
            key='条件、原图与同一读数'
            first='先核两组量纲与条件。宽图用 measurement_rows 逐行排，读数在右端对齐。'
            extra='竖图更适合并栏。保留共享刻度，差异归因先查同步改变的因素。'
        elif not img and not with_table and not with_chart and not lock and visual['result']>=2:
            key='共同基准与结果'
            first='共同样本或条件放在上方，对应组名与读数同轴排列。'
            extra='互斥且合计等于总数时可用 partition。重复抽样或交叉验证不能误画成独立分组。'
        elif e.get('bounds') or (trajectory_question(e) and not with_table):
            key='过程与例外'
            first='主区保留完整观察序列，固定横轴与基线。'+('已有上下界，用 interval_plot。' if e.get('bounds') else '先看整体再定位变向处。')
            extra='两端只能支持端点差，不能断言中间单调。'
        elif img and (with_table or with_chart):
            key='原图与复核'
            first='先从原图辨认对象和轴，再在邻区核对'+(axes(cells) if cells else ('、'.join(labels(points,0)) or '同条件的全组数据'))+'。'
            extra='原图过宽时上下排。两侧统一标出共有的样本或条件，原图未覆盖的范围另说。'
        elif lock in ('transfer','pair','shared','strip','reading','track','term') or visual['flow_arrow'] or visual['connector']:
            key=lock or 'transfer'
            first=TASKS[key][1]
            extra='先核每段输入和输出，只有真正交接的两端相连。' if key=='transfer' else '检查各组是否共享比较基准。题名与对象就近对应。'
        elif with_table:
            key='交叉查证'
            first='p.table 先'+(axes(cells) if cells else '固定行对象与列指标')+'。主体保留比较分母。'
            if not mentioned_header_groups and len(labels(cells,1))>=4:
                first+='多指标宽表可用 header_groups 传各组连续列数，保留独立列名。'
                mentioned_header_groups=True
            extra='表外给出最容易误读的差异或边界。若只需两值，同口径的对读比全表更直接。'
        elif with_chart:
            key='共轴比较'
            first='独立类别用 bars，按'+(few(labels(points,1)) or '条件')+'定位，系列为'+(few(labels(points,0)) or '待核实指标')+'。'
            extra='同量纲共轴；不同量纲用分图。先查排序是否反转，不能只摘最佳点。'
        elif img>=2:
            key='证据对读'
            first=('两项证据共同限界，优先 shared。' if 'shared' in cues else
                   '两向交叉，固定行列标题与图序。' if 'matrix' in cues or img>=4 else
                   '同一条件先对齐刻度；各有判断时用 paired_columns 各带标题和本组读图结论。')
            extra='若一张只是定位，改用总图带局部放大，保留原始标尺。'
        elif img and re.search('排序|排第一|排名|各自最优',text) and not lock:
            key='指标排序'
            first='先沿同一指标查最优对象，再换指标。若图有双轴，按颜色和单位分开比较。'
            extra='找一个可能推翻总排名的条件。原图未给数值时保留方向，不补小数。'
        elif img and (('locate' in cues and not re.search('哪一段(?:等待|时间成本)',text)) or visual['leader']):
            key='局部定位'
            first='主图放到刻度能读，原位标出被问到的峰、区域或转折，解释从该位置引出。'
            extra='连接不能穿越另一条数据；图例已足够时保留原图。'
        elif img and ('figure_readings' in cues or visual['result']>=2):
            key='原图与读数'
            first='先读主图，再在旁栏对齐量名和读数。条件相同才求差，异量纲不比高低。'
            extra='原图有完整趋势时保留过程，检查对照与误差范围。'
        elif 'transfer' in cues or 'branch' in cues:
            key='过程关系'
            first='找出实际移交的量。共用输入只画一次，再把不同输出放到各路径末端。'
            extra='若只是依次列举而非移交，改用对应关系。'
        elif img:
            key='主图解释'
            first='保留原图最有辨识力的读图区，沿图中标记、线型或子图逐一对应。'
            extra='解释优先给原图没有直接提供的基准或限制。可直接读出时不另列两条。'
        else:
            key='判断与依据'
            first='先亮出能改变结论的事实，把限制或反例紧贴它。'
            extra='若全部信息只够一句，试合入前页。多项检验各有证据时再分组。'
        if cells:
            numbers=''.join(table_findings(cells))
            if numbers:extra+=' 仅当各列同量纲、同口径时才比较。'+numbers
        if lock=='reading' and img==1:
            if len(e.get('records',[]))==2:
                first='主图与两项读数对照。共用一个量名才选 figure_readings，异量纲标各自单位。'
            else:first='按原图子图或测点顺序对齐读数，先核指标定义与比较方向。'
        if len(art)==1:
            from evidence_parts import figure_space
            spaces=figure_space(art[0]['pixels'],(34,124,892,376))
            first+=' 以 892×376 pt 试算净图幅，'+'，'.join(
                a['layout']+'约 %.0f×%.0f'%a['image'][2:] for a in spaces)+'。核实图例可读性后选。'
        if img and re.search(r'断轴|参考线|双轴|多轴|阈值线|基准线',text+' '+str(e.get('source',''))):
            extra+=' 把每条线指回本轴刻度，断轴逐段读。对照图注核参考线，冲突未解时在图旁限定，不能据线判定达标。'
        if img and re.search(r'逐日|分日|各日|同日|逐轮|分时|逐时|逐次|同一批',text):
            extra+=' 在总图和局部找同一次观测，看采样间隔和轴是否相同。两图读数不合时只保留共同支持的判断。'
        family=key
        if previous==key:
            extra+=' 连页同构，能否合为一次比较？确有共用参照才固定位置。'
        if not img and not with_table and not with_chart and not lock and re.search(r'(?:图|表|fig(?:ure)?\.?|table)\s*[S附]?\d',str(e.get('source','')),re.I):
            extra+=' 出处含图表。回看原件，确定哪些图例、对照值或标尺必须上屏。'
        key={'reading':'量名与读数','transfer':'步骤与交接','track':'条件与结果','shared':'共题双判据',
             'strip':'逐图解释','term':'对象与定义','pair':'独立双栏'}.get(key,key)
        yield f"{index:02d}  {key}  {e.get('ask') or e.get('point','')}", first, extra, few(anchors)
        previous=family


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    src=ap.add_mutually_exclusive_group(required=True)
    src.add_argument('--story',type=Path)
    src.add_argument('--query')
    src.add_argument('--part',choices=[*PARTS,'all'])
    src.add_argument('--task',choices=TASKS)
    src.add_argument('--api',help='列出原生部件真实签名和约束，用 all 查目录')
    ap.add_argument('--catalog',help=argparse.SUPPRESS)
    ap.add_argument('--brief',action='store_true',help='与 --story 合用，按证据取舍输出整段构图建议')
    args=ap.parse_args()
    if args.brief and not args.story:ap.error('--brief requires --story')
    if args.api:
        api_help(args.api,ap)
        return
    if args.catalog:
        print('旧版图库参数已停用。仅分析当次证据。')
    if args.part:
        for code in PARTS if args.part=='all' else [args.part]:
            print(code,PARTS[code][1])
        return
    if args.task:
        print(args.task,TASKS[args.task][1])
        return
    items=json.loads(args.story.read_text('utf-8-sig'))['evidence'] if args.story else [args.query]
    if args.story:
        print('先核分页和图表作用。同一主问下能互相解释且可读的证据优先合页。下列编号对应证据项，不指定页数。')
        print('同一填充或外框内的成员须有共同归属。仅跨组形成的新判断或综合能力才考虑页底灰条。')
    if args.story:
        for group,hint in story_checks(items):
            print('连讲回查',','.join(map(str,group)),hint)
        if args.brief:
            if len(items)>1 and not any(e.get('ask') for e in items):
                print('尚未登记关键追问。先把最容易答错的问题写进 ask，用 facts、cells 或 points 绑定可核答案。')
            for idx,(title,action,check,anchor) in enumerate(board(items)):
                item=items[idx]
                print(title)
                if item.get('ask') and not any(item.get(k) for k in ('facts','cells','points')):
                    print('  追问缺同框原词 facts、单元格 cells 或图表值 points。先核原件。')
                for topic,advice in evidence_checks(item):
                    print('  证据回查',topic,advice)
                print('  '+action+' '+check)
                for code in specific_choices(item,title):
                    print('  '+code+' '+PARTS[code][1])
                for hint in transfer(item):
                    if not any(method in action and method in hint for method in
                               ('threshold_plot','evidence_columns','paired_bars','category_grid','stage','flow_link')):
                        print('  试排',hint)
                if anchor:print('  核对 '+anchor)
            return
        for i,e in enumerate(items,1):
            if e.get('ask') and not any(e.get(k) for k in ('facts','cells','points')):
                print(f'提纲第 {i} 项追问缺答案依据。先补 facts、cells 或 points。成对量名和数值由 records 绑定，facts 用旁边说明中的实际判断，不重复抄数。')
        unbound=[str(i) for i,e in enumerate(items,1) if not e.get('ask')]
        if len(items)>1 and unbound:
            print('尚无主体追问的证据项','、'.join(unbound),'。对会改变主结论的分支分别绑定 ask 与 facts、cells 或 points，背景和简讲按需取舍。')
    for i,item in enumerate(items,1):
        print('依据',i)
        recommend(item)
    print('词语匹配只提示候选。证据关系确定后，必须落实对应结构，不能一律用编号分隔。')


if __name__=='__main__':
    main()



