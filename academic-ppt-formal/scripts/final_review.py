"""Collect visible evidence, compare expected structure and prepare the maker's review."""
from collections import defaultdict
import re,json
from template_guard import objects, object_identity, NS
from strict_delivery import box_pt

PARTS=set('frame main pale_long_label pale_label result bullet number divider flow_arrow connector leader picture chart table'.split())
SPEECH=re.compile(r'咱们|大家看|说白了|搞定|咋回事|到底咋|接下来我们|牛不牛|超厉害|挺好|很牛|一眼就|靠不靠谱|有多强|厉不厉害|行不行|好不好|不就|这玩意')
WEAK=re.compile(r'效果很好|效果不错|很有意义|非常重要|显而易见|不言而喻|完美解决|完全证明|百分之百|遥遥领先|^(?:实验结果|结果展示|如下图所示|主要内容|小结|方法介绍|相关分析)[。！]?$')

# Apply only to authored prose. Keep actual null findings and experimental conditions.
AUDIT_TALK=re.compile(
    r'(?:仍|还|尚|有)?(?:需要?|待)(?:进一步|另行|后续|单独|独立|再次|继续|更多实验|更多数据|实验|通过实验|在新工况下){0,4}(?:验证|核验|核实|核查|确认|查证|检验|拆分|探索|探究|研究|复核)'
    r'|(?:没有|并未|未曾|尚未|未能|未做)(?:进行|单独|独立|直接|进一步|过){0,3}(?:核验|验证|核实)'
    r'|(?:尚?不能|无法|不足以|难以|不可|不宜)(?:据此|单独|独立|直接|进一步|充分|由此|完全|仅凭此){0,3}(?:用来|用于|验证|核验|判断|判定|证明|说明|推断|推出|支持|得出|确认|确定|排除|外推)'
    r'|才(?:能|可以|足以|可|有可能)?(?:支持|证明|说明|判断|确认|验证)'
    r'|(?:仍待|尚待|有待)(?:进一步)?(?:厘清|明确|考察|探讨|研究)'
    r'|为(?:后续|未来|进一步)(?:的)?(?:研究|工作|探索)?提供(?:了)?(?:重要|有益)?(?:参考|借鉴|思路)')
def audit_phrase(value):
    t=re.sub(r'\s+','',value or '')
    for hit in AUDIT_TALK.finditer(t):
        # Technical noun phrases, e.g. 待研究材料 or 训练需要验证集.
        tail=t[hit.end():]
        if hit.group().endswith('验证') and tail.startswith(('集','样本集','数据集')):
            continue
        if hit.group()=='无法确定' and re.search(r'仅有|缺少|未测量|未报告|未设置|样本不足',t):
            continue
        if hit.group()=='待研究' and tail.startswith(('材料','对象','样品','问题','体系','区域','电芯')):
            continue
        return hit.group()
    return ''

def discussion(header):
    # A dedicated outlook/limitations section, not every results-and-discussion slide.
    stage,_,sub=header.partition('：')
    return stage in {'研究局限','局限与展望','展望','结论与展望','总结与展望','研究展望','发展前景','研究局限性'} or (
        stage in {'结论与讨论','讨论','研究讨论','研究结论','总结','结论','分析与讨论','结果与讨论','后续工作','未来工作'}
        and bool(re.search('局限|展望|前景|待解决|开放问题',sub)))

def empty_outlook(value):
    t=re.sub(r'[\s，。；！.!]+','',value)
    return bool(re.fullmatch(r'(?:这|此|该|相关|上述|这一|这些)?(?:问题|方面|内容|工作|方向)?(?:还|仍|尚)?(?:有待|需要|需|待)(?:进一步|后续|深入|继续|更多)?(?:研究|探究|探索|验证|讨论|分析)',t))

TITLE_ROLES={'figure_title','dark_label','group','pale_label','pale_long_label','short_label'}
PANEL_ID=re.compile(r'^\s*(?:(?:图表|图|表|Fig(?:ure)?\.?|Table)\s*(?:[S附]?\d+(?:[.-]\d+)*(?:\s*[a-z])?|[一二三四五六七八九十]+|[a-z](?![a-z]))|[（(][a-z][）)])',re.I)
AMBIGUOUS_ID=re.compile(r'^\s*([a-zA-Z])(?=[　:：、]|\s{2,})')
NARRATOR=re.compile(r'(?:研究人员|研究者|作者|研究团队)(?:在|通过|采用|提出|利用|首先|先|将|把|用|为|发现|认为|选择|进行|测量|对|比较|设计|给|从|根据|指出|设置|构建|报告)')
def numbered_title(role,value):
    return role in TITLE_ROLES and bool(PANEL_ID.match(value))

HEADING_ROLES=TITLE_ROLES|{'main_column_heading','subheading','heading','cover_title','总述','paper_summary','文献导读'}
def prompt_heading(role,text):
    if role not in HEADING_ROLES:
        return False
    t=re.sub(r'\s+','',text)
    # A declarative summary may state an explicit test objective.
    if role in ('文献导读','paper_summary') and not re.search(r'[?？]',t):
        t=re.sub(r'((?:检验|评估|考察|验证)[^，。！？?]{1,30})(?:能否|是否)(?=[^，。！？?]{2,})',r'\1',t,count=1)
    # A planned test may take an embedded question as its object.
    if role in ('heading','总述') and re.match(r'^(?:本研究|本课题|本项目)?(?:拟|计划|旨在|将)(?:检验|验证|考察|评估)',t):
        t=re.sub(r'能否|是否','',t,count=1)
    elif role in ('heading','总述'):
        t=re.sub(r'^((?:[^，。！？?]+，)?(?:仍|也|还)?(?:应当|须|需|要|应|需要|必须)(?:检查|核对|确认|验证)[^，。！？?]{0,28}?)(?:能否|是否)',r'\1',t,count=1)
        # Distinguish an embedded outcome in a test, evidence limit or recommendation.
        # Never suppress a second prompt, question punctuation or a question as a label.
        embedded=(r'^((?:[^，。！？?]+，)?(?:'
                  r'(?:本轮|本次|本研究|本实验|本试验|本阶段|下一轮|下轮)?(?:拟|将|计划|重点|旨在)?(?:检验|验证|考察|评估|核查)[^，。！？?]{1,28}?'
                  r'|(?:(?:仅凭|仅根据|单凭)[^，。！？?]{1,16})?(?:仍|尚|暂)?(?:无法|难以|不能|不足以|尚未)(?:据此|直接|单独)?(?:判断|判定|确定|确认|区分|证明|说明)[^，。！？?]{1,28}?'
                  r'|(?:暂不|不宜|不能|尚不能|不建议|不应|不足以)(?:再|仅|单独)?(?:按|凭|根据|依据|用)[^，。！？?]{1,22}?(?:决定|判断|确定)'
                  r'))(?:是否|能否)(?=[^，。！？?])')
        t=re.sub(embedded,r'\1',t,count=1)
        # Negative attribution statements have a subject and an explicit knowledge limit.
        t=re.sub(r'^([^，。！？?]{1,18}?(?:无法|不能|不足以|尚未|难以)(?:直接|单独)?(?:确定|确认|区分|判断|判定|识别)(?:究竟|到底)?(?:是|由)?)哪一步(?=[^，。！？?]{2,})',r'\1',t,count=1)
    return bool(re.search(r'[?？]|为什么|为何|如何|怎样|怎么|解决(?:了)?什么|有什么用|哪一步|能否|是否|[吗呢]$',t)
                or re.fullmatch(r'(?:引入|增加|加入)这一步的(?:原因|理由|目的)|这一步的(?:作用|意义|用途)',t))

def visual_misuse(rows):
    """Find explicit color-only point names or scale limits styled as findings."""
    scales=[r for r in rows if r['role'] in ('dark_label','group','pale_long_label')
            and re.fullmatch(r'(?:横轴|纵轴|坐标轴|[xyXY]轴)(?:主)?刻度(?:范围|上下限)?',r['text'].strip())]
    if scales and any(r['role']=='result' and r['text'].strip() for r in rows):
        for r in scales:
            y=r.get('box')
            if not y:continue
            below=[v for v in rows if v.get('box') and v['role'] in ('result','pale_label')
                   and y[0]-1<=v['box'][0]+v['box'][2]/2<=y[0]+y[2]+1
                   and y[1]+y[3]-1<=v['box'][1]<y[1]+175]
            if {'上限','下限'}<={v['text'].strip() for v in below if v['role']=='pale_label'} and sum(v['role']=='result' for v in below)>=2:
                yield 'axis_limits_as_results',r,'刻度上下限不是实测统计量。撤掉突出读数，回原文查实际结果。'
    for r in rows:
        if r['role'] not in {'heading','summary_label','body','short_body','group','dark_label'}:continue
        t=re.sub(r'\s+','',r['text'])
        if re.search(r'(?:红|蓝|橙|黄|绿|紫|黑|灰)色?(?:曲线|折线|虚线|实线|线)的?交点(?:约|为|是|在|位于|处|对应|[，。]|$)',t):
            yield 'ambiguous_visual_point',r,'用实际组别或变量命名，注明与哪条轴或哪条曲线相交。'

def simple_evidence_prompt(rows):
    """Ask about missing evidence even when a short excerpt has no neighbouring pages."""
    from collections import Counter
    counts=Counter(o['role'] for o in rows)
    if any(counts[r] for r in ('picture','chart','table','flow_arrow','connector','locator','leader')):
        return
    prose=sum(counts[r] for r in ('body','short_body','independent_condition','left_single','left_multiline'))
    labels=sum(counts[r] for r in ('group','dark_label','pale_label','pale_long_label'))
    if labels>=2 and 1<=prose<=4 and counts['result']<=2:
        return '以题签、短句或少量读数为主。遮住总述后，指出能核实判断的对照、条件或推导。材料足够却只剩结论时重排，简单问题可说明保留理由。'


def page_role_alerts(rows):
    """Flag likely misplaced text. Meaning and source attribution need human review."""
    visible={'heading','summary_label','body','short_body','group','dark_label','table'}
    for row in rows:
        role=row['role']
        if role not in visible:
            continue
        t=re.sub(r'\s+','',row['text'])
        if role=='summary_label':
            yield 'review_page_takeaway',row,'写出共同支撑这句的各项证据和撤条后会产生的具体误读。图例、单图说明和操作细节归回局部，无新增结论撤条。'
        if re.search(r'(?:左|右|上|下|前|后|首|末|底)(?:上|下|侧|方|边|栏|列|排)?(?:首|末|第[一二三四五\d]+)?图(?:中|的|[，。仅为]|$)|图中(?:标|用|的|以)|(?:红|蓝|绿|黑|橙|灰)色?(?:曲线|线|点|虚线|实线|区域|散点)|(?:左|右|上|下)(?:侧|排|栏|列)(?:第|两|三|为|仅)',t):
            yield 'review_figure_directions',row,'该位置、颜色或符号能帮读者找到依据吗？保留必要图例和定位。只说请看某处、未提供信息的句子才移到讲稿。'
        if role in ('heading','summary_label') and re.search(r'(?:[两三四]|多个|这几)个?(?:任务|数值|部分|方面)|每次只输出|仅展示|归一化所用',t):
            yield 'review_abstract_summary',row,'单读能否明确对象、比较或输出？避免抽象指代和操作补注。'

def local_title_candidates(rows, main_ids):
    """Flag parallel figure / title / prose stacks for human review only."""
    live=[r for r in rows if r.get('box')]
    def centered(row,x):
        left,_,width,_=row['box']
        return left<=x<=left+width
    def bottom(row):
        return row['box'][1]+row['box'][3]
    stacks=[]
    for title in live:
        if title['role'] not in ('group','pale_long_label','subheading'):
            continue
        left,top,width,height=title['box']
        x=left+width/2
        if not any(r['role'] in ('body','short_body') and centered(r,x)
                   and -1<=r['box'][1]-bottom(title)<=height for r in live):
            continue
        if any(fig['role'] in ('picture','chart','table') and centered(fig,x)
               and -1<=top-bottom(fig)<=height
               and any(m['id'] in main_ids and centered(m,x)
                       and bottom(m)<=fig['box'][1]+1 for m in live) for fig in live):
            stacks.append(title)
    return [t['id'] for t in stacks if t['role']!='pale_long_label'
            and any(abs(t['box'][1]-v['box'][1])<=min(t['box'][3],v['box'][3])/2
                    and (t['box'][0]+t['box'][2]<=v['box'][0]+1
                         or v['box'][0]+v['box'][2]<=t['box'][0]+1) for v in stacks)]


def joined_fragments(role,text):
    # Distinctive residue from replacing line breaks with semicolons.
    return role in {'body','short_body','independent_condition','left_multiline','left_single',
                    'heading','group','summary_label','structural_output'} and bool(
        re.search(r'[。；：！？]\s*；',text))


def repeated_readings(plans):
    grouped=defaultdict(list)
    for k,plan in plans.items():
        reading=re.sub(r'\s+','',str(plan.get('read') or ''))
        if reading:grouped[reading].append(k)
    return [keys for keys in grouped.values() if len(keys)>=3]


def empty_panel_tails(rows):
    """Review only: a text-only panel with most of its lower half unused."""
    for f in rows:
        if f['role']!='frame' or not f.get('box'):continue
        x,y,w,h=f['box']
        inside=[]
        for o in rows:
            if not o.get('box') or o is f:continue
            a,b,c,d=o['box']
            if x<=a+c/2<=x+w and y<=b+d/2<=y+h:inside.append(o)
        if (not any(o['role']=='dark_label' for o in inside)
                or not any(o['role'] in ('body','short_body') for o in inside)
                or any(o['role'] in ('picture','chart','table','group_container') for o in inside)):
            continue
        tail=y+h-max(o['box'][1]+o['box'][3] for o in inside)
        if tail>max(.4*h,72):
            yield f['id'],round(tail,1)


def sparse_text_panels(rows,tails):
    """Only flag both sides of a measured, matching pair of hollow text panels."""
    if len(tails)!=2:return False
    allowed={'header','header_rule','heading','independent_condition','source','summary_label',
             'frame','dark_label','body','short_body'}
    if any(row['role'] not in allowed for row in rows):return False
    frames=[o for o in rows if o['role']=='frame' and o.get('box')]
    if len(frames)!=2 or {f['id'] for f in frames}!={k for k,_ in tails}:return False
    a,b=sorted((f['box'] for f in frames))
    if a[0]+a[2]>b[0] or abs(a[1]-b[1])>1 or abs(a[3]-b[3])>1:return False
    for x,y,w,h in (a,b):
        if w<.25*960:return False
        members=[]
        for o in rows:
            if o['role'] in ('header','header_rule','heading','source','summary_label','frame'):continue
            if not o.get('box'):return False
            l,t,u,v=o['box']
            if x<=l+u/2<=x+w and y<=t+v/2<=y+h:
                members.append(o['role'])
        if len(members)!=2 or 'dark_label' not in members or not {'body','short_body'}.intersection(members):
            return False
    return True


def semantic_review(report):
    # Judge meaning manually. Numeric matches are candidates, not evidence of redundancy.
    for key,page in report['inspection'].items():
        n=int(key)
        rows=page['objects']
        head=next((r['text'] for r in rows if r['role']=='header'),'')
        def flag(kind,check,**kw):
            report['review'].append(dict(kind=kind,slide=n,check=check,**kw))
        if n in report['body_pages']:
            if head and not any(r['role']=='heading' for r in rows) and report.get('mode') in ('paper','research','portable','sample') and not report.get('revision_scope'):
                flag('review_header_only','具体副题能否独立交代任务？指出主体中支撑判断的证据，避免省略后跳步。')
            for kind,obj,reason in visual_misuse(rows):
                target=report['review'] if report.get('revision_scope') or report.get('mode')=='custom' else report['blocks']
                target.append(dict(kind=kind,slide=n,shape=obj['id'],text=obj['text'],fix=reason))
            for kind,obj,reason in page_role_alerts(rows):
                flag(kind,reason,shape=obj['id'],text=obj['text'])
        if head.startswith(('研究背景','研究现状','研究动机')): 
            flag('review_motivation','从页上指出已有方案、具体瓶颈和本研究问题。只有操作步骤时移至实验设计，补齐背景。')
        if n not in report['body_pages']:continue
        if not report.get('revision_scope') and (prompt:=simple_evidence_prompt(rows)):
            flag('review_simple_evidence',prompt)
        if report['mode']=='paper' and n==report['body_pages'][0] and not report.get('revision_scope') and not head.startswith(('研究背景','研究现状','研究动机')):
            flag('review_motivation','在完整稿中指出研究动机、已有方案和本研究问题的实际位置。节选按范围核。')
        if page.get('purpose')=='method' or head.partition('：')[0] in {'方法原理','基本原理','研究思路','研究方法','技术路线','模型构建','实验设计','实验方法','方法与数据','数据与方法'}:
            flag('review_method_bridge','复述本研究选这一步的理由和产物用途。基础概念只补理解所需，检查自检问题是否误作标题。')
        if not report.get('revision_scope') and report.get('mode')!='custom':
            tails=list(empty_panel_tails(rows))
            if (report.get('mode') in ('sample','paper','portable','research')
                    and report.get('structures',{}).get(key)=='parallel' and sparse_text_panels(rows,tails)):
                report['blocks'].append(dict(kind='sparse_text_panels',slide=n,tails_pt=tails,
                    fix='两栏各仅一段且框下部成片空置。先核能否合并相邻问题，或将共同条件归一处、各自依据和差异归栏。信息已足则改紧凑题文组并调整版心，不能只加空行、装饰或调大行距。'))
            elif tails:
                flag('review_panel_balance','逐框核末项到框底的余量。先调整框高与组内位置，有独立依据时再补齐。勿为填满而添加材料。',tails_pt=tails)
        if page['parts'].get('picture'):
            source=page.get('source') or ''
            if (re.search(r'(?:\btable|表)\s*[S附]?\d',source,re.I)
                    and not re.search(r'(?:\bfig(?:ure)?s?\.?|图)\s*[S附]?\d',source,re.I)):
                flag('review_figure_source','页注列了表号。核原图是否另有图号或来源，图与统计结果分开注明；若图片即原表可保留。')
            for row in rows:
                if (row['role'] in ('body','short_body') and row.get('box') and row['box'][3]>105
                        and re.search(r'[%％]|置信区间|均值|组间|[0-9]分',row['text'])
                        and len(re.findall(r'[；。]',row['text']))>=3):
                    flag('review_packed_results','分开图例、统计比较和例外。个体图与模型估计分列出处，结论须能从主体核对。',shape=row['id'])
            flag('review_plot_reading','逐个指认支撑解读的曲线与图例，回查轴、单位、方向。断轴分段读，参考线位置与图注互核。去孤立字母白边，核图文中心。')
        if page['parts'].get('table'):
            flag('review_table_purpose','对照前页与原表，核评测方式、分母及最佳值和均值。改变口径须在实页标明。指出表外新增事实。')
        if report.get('structures',{}).get(key)=='shared':
            flag('review_shared_basis','说清两图共同回答的问题，分别指出判据和原图依据。独立实验应分组，图名或样品名不作判据。')
        if page['parts'].get('main') and not report.get('revision_scope'):
            titles=local_title_candidates(rows,page['parts']['main'])
            if titles:
                flag('review_local_titles','逐图核实分题是否各领解释。需逐栏定位且空间足时同级用浅色直角条。图名、单句图注及已有等效层级不重复填充。',shapes=titles)
        if len(page['parts'].get('picture',[]))>=2:
            flag('review_relation','连贯步骤、直接对比或独立并列？说明方向或共同基准，核图下分行和同级对称。')
        if any(r['role'] in {'result','body','summary_label','table','short_body'} and re.search(r'[+−-]\s*\d+(?:\.\d+)?\s*[%％]',r['text']) for r in rows):
            flag('review_rate_delta','有符号百分数指直接差还是相对变化？核对标题中的减法方向、原值和分母。')
        nums={}
        for r in rows:
            if r['role'] not in {'heading','summary_label','body','short_body','table','result'}:continue
            for token in re.findall(r'(?<![\d.])\d+(?:\.\d+)?\s*(?:%|分钟|小时|秒|个|倍|℃|mΩ|kHz|Hz|s\b)',r['text']):
                nums.setdefault(re.sub(r'\s+','',token),set()).add(r['role'])
        repeated=sorted(t for t,v in nums.items() if len(v)>1)
        if repeated:
            flag('review_numeric_echo','逐处说明同一读数再次出现增加了什么。保留必要对照，删去逐格复述。',values=repeated)

def check_prose(role,value,header=''):
    if prompt_heading(role,value):
        raise ValueError(f'{role} 请将内部问题改为具体对象、操作或发现：{value}')
    if numbered_title(role,value):
        raise ValueError(f'{role} 请用内容命名，图表号和分图字母移至来源：{value}')
    if empty_outlook(value):
        raise ValueError(f'{role} 请直接写待研究的具体问题和依据')
    # Context-dependent wording is reviewed against the evidence in collect().

def table_rows(node):
    # A soft break or new paragraph is never an implicit digit separator.
    def value(cell):
        lines=[]
        for para in cell.findall('a:txBody/a:p',NS):
            lines.append('')
            for child in para:
                if child.tag=='{'+NS['a']+'}br':
                    lines.append('')
                else:
                    lines[-1]+=''.join(t.text or '' for t in child.findall('.//a:t',NS))
        return '\n'.join(lines).strip()
    return [[value(c) for c in tr.findall('a:tc',NS)] for tr in node.findall('.//a:tbl/a:tr',NS)]


def inventory(root,spec):
    ids={int(object_identity(node).get('id')):node for node in objects(root)}
    items=defaultdict(list)
    rows=[]
    for obj in spec.get('objects',[]):
        k=obj.get('shape_id')
        if k not in ids:
            continue
        node=ids[k]
        role=obj['role']
        label=''.join(t.text or '' for t in node.findall('.//a:t',NS)).strip()
        rect=box_pt(node)
        rows.append(dict(id=k,role=role,text=label,box=[round(v,2) for v in rect] if rect else None))
        if role=='table':
            rows[-1]['cell_rows']=table_rows(node)
        if role in ('body','short_body'):
            from finish_blue import numeric_segments
            segments=numeric_segments(node)
            if segments:rows[-1]['text_segments']=segments
        if role=='dark_label':
            role='number' if re.fullmatch(r'\d+|[A-Za-z]|[一二三四五六七八九十]',label) else 'main'
        if role in PARTS:
            items[role].append(k)
        if role not in ('heading','header','source','independent_condition'):
            for para in node.findall('p:txBody/a:p',NS):
                if para.find("a:pPr/a:buChar",NS) is not None or para.find("a:pPr/a:buAutoNum",NS) is not None:
                    items['bullet'].append(k)
    return dict(items),rows

def validate_visual(visual):
    if not isinstance(visual,dict) or any(k not in PARTS or type(v)!=int or v<1 for k,v in visual.items()):
        raise ValueError('visual 只写本证据必需的部件和正整数下限，可选 '+', '.join(sorted(PARTS)))

def review_structure(report,roots,slides):
    """Only count registered group titles. Do not infer shape roles from colour."""
    if report.get('mode')=='custom' or report.get('revision_scope'):
        return
    special={}
    body=report.get('body_pages',[])
    for n in body:
        spec=slides.get(str(n),{})
        if not spec: continue
        nodes={int(object_identity(o).get('id')):o for o in objects(roots[n-1])}
        for decl in spec.get('objects',[]):
            role=decl['role']
            if role not in ('dark_label','gradient_label'): continue
            k=decl['shape_id']
            if k not in nodes: continue
            node=nodes[k]
            g=node.find('p:spPr/a:prstGeom',NS)
            shape=g.get('prst') if g is not None else ''
            name=''.join(v.text or '' for v in node.findall('.//a:t',NS)).strip()
            if not name or re.fullmatch(r'\d+|[A-Za-z]|[一二三四五六七八九十]',name): continue
            if shape in {'trapezoid','nonIsoscelesTrapezoid','snip1Rect','snip2SameRect','snip2DiagRect','snipRoundRect','parallelogram','hexagon','chevron','homePlate','pentagon','octagon'}:
                special.setdefault(n,[]).append(k)
            elif node.find('p:spPr/a:custGeom',NS) is not None:
                report['review'].append(dict(kind='review_freeform_title',slide=n,shape=k,check='回看自由轮廓。异形组题按正文页去重计入 20% 上限，记录页码与占比。'))
        if spec.get('structure')=='flow':
            page=report['inspection'][str(n)]
            links=page['parts'].get('connector',[])+page['parts'].get('flow_arrow',[])
            if links and (page['parts'].get('connector') or any(o['role']=='flow_arrow' and o.get('geometry')!='rightArrow' for o in spec['objects'])):
                report['review'].append(dict(kind='review_flow_route',slide=n,links=links,check='沿实际连接逐段检查起点、去向和交接量。分支说明各自输出，折返检查转弯，回路说明返回量和更新对象。'))
    report['title_shape_pages']=special
    if len(special)*5>len(body):
        item=dict(kind='special_title_limit',slide=next(iter(special)),pages=sorted(special),body_count=len(body),
                  fix='整稿异形组题最多占可见正文页的 20%。超出部分换矩形。节选按所属整稿复核。')
        (report['blocks'] if report.get('full_native') else report['review']).append(item)


def table_focus(rows,spec):
    """Point out a possible reading detour, not an error or a color mandate."""
    lead=' '.join(o['text'] for o in rows if o['role'] in ('heading','paper_summary'))
    if not lead:return
    marks=defaultdict(set)
    for region in spec.get('regions',[]):
        if not isinstance(region,dict):continue
        if not region.get('color') and not any(isinstance(r,dict) and r.get('bold') for r in (region.get('cell_runs') or [])):continue
        hit=re.fullmatch(r'table (\d+) row (\d+) col (\d+)',str(region.get('label','')))
        if hit and int(hit[2])>1:marks[int(hit[1])].add(int(hit[2])-1)
    for o in rows:
        grid=o.get('cell_rows')
        marked=marks.get(o['id'])
        if not grid or not marked or max(marked)>=len(grid):continue
        labels=[row[0].strip() if row else '' for row in grid[1:]]
        if not all(labels) or len(set(labels))!=len(labels):continue
        named=[s for s in labels if len(s)<=20 and not s.isnumeric()
               and not any(s!=v and s in v for v in labels)
               and re.search(r'(?<![A-Za-z0-9])'+re.escape(s)+r'(?![A-Za-z0-9])',lead)]
        colored=[labels[k-1] for k in sorted(marked)]
        if len(named)>=2 and set(named).isdisjoint(colored):
            yield dict(table=o['id'],lead_rows=named,marked_rows=colored)


def collect(report,roots,slides,specs,roles,rendered,story,result,reference,scope,speaker_notes=None):
    alerts=report['review']
    problems=report['blocks']
    shown=report['visible_pages']
    pages={}
    seen={}
    report['inspection']=pages
    if result:
        report['framing']={k:result[k] for k in ('question','answer')}
    mapped=set()
    scoped=set(map(int,scope)) if scope else set(shown)
    if scope and (not scoped<=set(shown) or any(not isinstance(v,str) or not v.strip() or str(int(k))!=k for k,v in scope.items())):
        raise ValueError('局改按可见实体页号指定改动对象与范围')
    report['revision_scope']=scope
    report['review_pages']=[n for n in shown if n in scoped]
    report['transitions']=[f'{i}>{j}' for i,j in zip(shown,shown[1:]) if i in scoped or j in scoped]
    for n in report['review_pages']:
        key=str(n)
        spec=specs.get(key,{})
        inventory_spec=slides.get(key,{})
        if report.get('custom_roles'):
            inventory_spec=dict(objects=[dict(shape_id=int(i),role=role)
                                         for i,role in report['custom_roles'].get(key,{}).items()])
        counts,rows=inventory(roots[n-1],inventory_spec)
        if report['mode']=='custom':
            # No native contract on this path. Extract top-level tables without
            # assigning a style role or treating them as proof of PDF visibility.
            for node in objects(roots[n-1]):
                if node.find('a:graphic/a:graphicData/a:tbl',NS) is None:continue
                if any(r['id']==int(object_identity(node).get('id')) for r in rows):continue
                rows.append(dict(id=int(object_identity(node).get('id')),role='table',
                                 cell_rows=table_rows(node),text='',box=None))
        lines=rendered.get(key,[])
        focus_review=list(table_focus(rows,spec))
        pages[key]=dict(role=roles[n-1],purpose=slides.get(key,{}).get('page_purpose'),source=spec.get('source'),read=spec.get('read'),
                        focus=spec.get('focus'),parts=counts,objects=rows,lines=lines)
        if focus_review:pages[key]['table_focus']=focus_review
        digest=slides.get(key,{}).get('unit_digest')
        if digest and report['mode']!='custom':
            from evidence_parts import unit_digest
            if digest!=unit_digest(spec.get('units')):
                problems.append(dict(slide=n,kind='unit_registration_changed',fix='部件登记与制作时不符，按实际组合重建'))
        if 'units' in spec and (report['mode']!='custom' or report.get('custom_roles')):
            from evidence_parts import check_units
            try:
                pages[key]['units']=check_units(spec['units'],rows)
            except ValueError as exc:
                problems.append(dict(slide=n,kind='unit_mismatch',fix=str(exc)))
        if (slides.get(key,{}).get('structure')=='shared' and report['mode']!='custom'
                and pages[key].get('units')!={'shared':2}):
            problems.append(dict(slide=n,kind='missing_shared_unit',fix='核对共同任务及左右两组图、判据、解释的原生绑定'))
        # Check the opening before the body-only layout pass.
        prose=[r for r in rows if r['role'] not in ('source','picture','chart','paper_title','paper_journal','paper_author')]
        # Check table cells individually. Adjacent cells are not one sentence.
        if any(r['role']=='table' for r in prose):
            table_ids={r['id'] for r in prose if r['role']=='table'}
            prose=[r for r in prose if r['role']!='table']
            for node in objects(roots[n-1]):
                k=int(object_identity(node).get('id'))
                if k in table_ids:
                    for i,tr in enumerate(node.findall('.//a:tbl/a:tr',NS),1):
                        for j,cell in enumerate(tr.findall('a:tc',NS),1):
                            text=''.join(t.text or '' for t in cell.findall('.//a:t',NS))
                            prose.append(dict(id=k,role=f'table[{i},{j}]',text=text))
        if report['mode']=='custom':
            prose=[dict(id=None,role='rendered',text=line) for line in lines]
        for i,t in enumerate((speaker_notes or {}).get(n,()),1):
            prose.append(dict(id=None,role=f'notes[{i}]',text=t))
        header=next((r['text'] for r in rows if r['role']=='header'),'')
        pages[key]['discussion']=discussion(header)
        # check_images verifies the embedded bytes and the original before closure.
        if report['mode']!='custom' and spec.get('images'):
            pages[key]['image_sources']={str(i['shape_id']):dict(
                original=i['original_sha256'],embedded=i['embedded_sha256'],
                input_key=f"image-{n}-{spec['originals'].index(i['original'])+1}")
                for i in spec['images'] if i.get('original') in spec.get('originals',[])}
        from hierarchy import header_terms
        if header and (terms:=header_terms(header)):
            alerts.append(dict(kind='review_header_term',slide=n,text=header,matched=terms,
                               check='确认是名词性对照或术语，疑问句与分隔符须改写。'))
        for item in prose:
            if not item['role'].startswith('notes['):
                if joined_fragments(item['role'],item['text']):
                    (alerts if scope or report['mode']=='custom' else problems).append(dict(
                        kind='joined_fragments',slide=n,shape=item['id'],fix='有连续标点，按不同判断拆框，同一判断用原生换行'))
                if prompt_heading(item['role'],item['text']):
                    (alerts if scope or report['mode']=='custom' else problems).append(dict(
                        kind='prompt_heading',slide=n,shape=item['id'],text=item['text'],fix='标题写具体对象、操作或发现。讨论问题移至正文。'))
                if item['role'] in HEADING_ROLES and item['text'].strip() in {'解决的问题','方法的作用','研究成果','引入原因','研究目的','具体做法'}:
                    alerts.append(dict(kind='review_generic_heading',slide=n,shape=item['id'],text=item['text'],check='组题是否可以直接点明具体任务或成果？保留必要的阶段导航。'))
                if item['role'] in TITLE_ROLES and (match:=AMBIGUOUS_ID.match(item['text'])):
                    alerts.append(dict(kind='review_label_letter',slide=n,shape=item['id'],text=item['text'],
                                       matched=match[1],check='核实为组名或统计术语。原图编号移至来源。'))
                if numbered_title(item['role'],item['text']):
                    (alerts if scope or report['mode']=='custom' else problems).append(dict(
                        kind='numbered_exhibit',slide=n,shape=item['id'],text=item['text'],fix='原序号移至来源，题签直接说内容'))
                if NARRATOR.search(item['text']):
                    alerts.append(dict(kind='review_narrator',slide=n,shape=item['id'],text=item['text'],check='删去叙事主语，必要归属就近保留'))
                if item['role'] in ('body','short_body') and re.search(r'。[^\s。]',item['text']):
                    alerts.append(dict(kind='review_semantic_break',slide=n,shape=item['id'],check='两句是否切换到另一对象、操作或产物？在语义变化处拆成独立行并复测。'))
            hit=audit_phrase(item['text'])
            empty=empty_outlook(item['text'])
            if hit or empty:
                if empty:
                    kind,fix='audit_talk','请写出具体问题与依据，或删去独立的空泛展望。'
                elif discussion(header):
                    kind,fix='review_outlook','核对实际缺口、已有结果和下一步。删去泛泛展望。'
                else:
                    kind,fix='review_evidence_scope','核对原文、实测条件和适用范围。必要限定保留，空泛或无关的提醒删改。'
                issue=dict(slide=n,kind=kind,shape=item['id'],role=item['role'],text=item['text'],phrase=hit,fix=fix)
                (problems if empty and not scope and report['mode']!='custom' else alerts).append(issue)
        if n not in report['body_pages']:
            continue
        def flag(kind,**detail):
            alerts.append(dict(slide=n,kind=kind,**detail))
        if not lines:
            flag('manual_render_correspondence',check='无可读文本，按实页逐个确认画面与对象')
        if report['mode']=='custom':
            for line in lines:
                if SPEECH.search(line) or WEAK.search(line):
                    flag('review_wording',text=line)
            continue
        if rows:
            role_ids=defaultdict(list)
            for row in rows:
                if row['box']:
                    role_ids[row['role']].append(row)
            for role in ('pale_label','pale_long_label','result','dark_label','structural_output'):
                peers=role_ids[role]
                for j,a in enumerate(peers):
                    x,y,w,h=a['box']
                    for b in peers[j+1:]:
                        u,v,r,t=b['box']
                        if (min(x+w,u+r)<=max(x,u)+1 and 1<abs(y-v)<=min(h,t)*.45 and
                                abs(h-t)<1 and (a['id'] in counts.get('number',[]))==(b['id'] in counts.get('number',[]))):
                            flag('review_peer_alignment',pair=[a['id'],b['id']],role=role,offset_pt=round(abs(y-v),2),
                                 check='核同排题签、阶段或读数是否齐顶，分清真实层级与有意错层')
            if role_ids['structural_output'] and len(role_ids['structural_output'])>=2 and not (
                    counts.get('flow_arrow') or counts.get('connector')):
                flag('review_missing_flow',check='有多项产物，查是否漏画真实传递。独立并列应保持并列')
            if len(counts.get('pale_label',[]))>=2 and not counts.get('result'):
                flag('review_pale_labels',check='逐签核实对应条件、读数或说明。用于短阶段时核对顺序')
        if reference:
            prior=str(spec.get('reference_page',n))
            previous=reference['inspection'].get(prior)
            if not previous or previous.get('role','body')!='body':
                flag('review_baseline_mapping',prior=None if prior=='None' else prior,check='确认新增页或核对旧实体页号')
            else:
                mapped.add(prior)
                previous_structure=reference.get('structures',{}).get(prior)
                if previous_structure!=report['structures'].get(key):
                    flag('review_structure_change',prior=prior,previous=previous_structure,current=report['structures'].get(key))
                losses={k:[len(v),len(counts.get(k,[]))] for k,v in previous['parts'].items()
                        if len(counts.get(k,[]))<len(v)}
                if losses:
                    flag('review_visual_loss',prior=prior,changes=losses,check='对照参考页逐组恢复缺失关系或明确等效替代及依据')
        for row in rows:
            text=row['text']
            role=row['role']
            if role in ('header','source','table','picture','chart') or not text:
                continue
            if SPEECH.search(text) or WEAK.search(text) or (role=='heading' and len(text)<7):
                flag('review_wording',shape=row['id'],role=role,text=text,check='核对象、条件与主张。保留有学术作用的问题或原话')
            if role in ('heading','summary_label','body','short_body') and len(text)>=10:
                phrase=re.sub(r'\s','',text)
                if phrase in seen:
                    flag('review_repetition',shape=row['id'],previous=seen[phrase],text=text)
                seen[phrase]=[n,row['id']]
        if counts.get('result') and counts.get('pale_label'):
            boxes={r['id']:r['box'] for r in rows if r['box']}
            horizontal={i for u in (spec.get('units',[]) if pages[key].get('units',{}).get('track') else [])
                        if u['kind']=='track' for i in u['ids']}
            for i in counts['result']:
                if i in horizontal or i not in boxes:
                    continue
                x,y,w,h=boxes[i]
                aligned=[j for j in counts['pale_label'] if j in boxes and abs(boxes[j][0]+boxes[j][2]/2-x-w/2)<=1
                         and 0<y-boxes[j][1]<90]
                if len(aligned)!=1:
                    flag('review_reading_axis',shape=i,labels=counts['pale_label'],check='核量名与数值的唯一对应及同轴关系')
        if len(counts.get('number',[]))>=2 and not counts.get('divider') and not counts.get('frame'):
            flag('review_number_groups',ids=counts['number'],check='逐组看解释是否齐全，是否需要分隔线')
        if counts.get('picture') and not counts.get('leader') and sum(r['role']=='body' for r in rows)>=2 and not any(
                a.get('slide')==n and a.get('kind')=='verify_figure_mapping' for a in alerts if isinstance(a,dict)):
            flag('review_local_targets',check='核对每项解读的分图、范围或系列，难定位处补引线或同号')
    if reference:
        # Fixed pages are not in a body plan. Match them by role, not body index.
        mapped.update(str(n) for n in report['review_pages'] if n not in report['body_pages']
                      and reference['inspection'].get(str(n),{}).get('role')==pages[str(n)]['role'])
        report['unmapped_previous_pages']=sorted(int(k) for k in reference['inspection'] if k not in mapped)
        for prior in report['unmapped_previous_pages']:
            alerts.append(dict(kind='review_unmapped_previous',prior=prior,
                               check='说明旧页移位、合并去向或删除依据，复核证据与部件是否保留'))
    review_structure(report,roots,slides)
    if report.get('mode')=='paper' and report.get('full_native') and not scope:
        alerts.append(dict(kind='review_problem',check='从实页各摘一句已有认识与尚缺的判断，说明后文如何验证。按 tools.md 读者复核填写。'))
    if not scope and report.get('mode')!='custom':
        for group in repeated_readings({str(n):specs.get(str(n),{}) for n in report['body_pages']}):
            alerts.append(dict(kind='review_identical_read',slides=list(map(int,group)),
                check='逐页核实哪项证据支撑哪个判断。确有同位对照则保留，否则在 read 指明各页实际对象与参照。'))
    semantic_review(report)
    if not result:
        return
    for key,entry in result['pages'].items():
        for hint in entry['review']:
            alerts.append(dict(slide=int(key),kind='review_story_page',check=hint))
    for group in result['layout_review']:
        alerts.append(dict(kind='review_story_run',**group))
    previous=None
    for item,source in zip(result['evidence'],story['evidence']):
        visual=source.get('visual',{})
        candidates=item['matched']
        if len(candidates)==1:
            n=candidates[0]
            if previous and n<previous[0]:
                alerts.append(dict(kind='review_story_order',slides=[previous[0],n],items=[previous[1],item['item']],
                                   check='实际顺序与来源提纲先后相反，核是否提前使用未交代的条件或有意前置结论'))
            previous=(n,item['item'])
        if len(candidates)>1:
            alerts.append(dict(kind='review_multiple_matches',slides=candidates,item=item['item'],check='逐页分辨新增依据及同词误配'))
        for n in candidates:
            page=pages[str(n)]
            gaps=item.get('unbound_cells',{}).get(str(n))
            if gaps:
                alerts.append(dict(kind='review_unbound_cells',slide=n,item=item['item'],
                    cells=gaps,check='同一行未绑定列。逐列回查原件，关键条件补进 cells 重验。其余逐列写列名、来源位置与不影响比较的原因。'))
            page.setdefault('evidence',[]).append(dict(item=item['item'],source=item['source'],point=item['point'],link=item['link'],keep=source['keep'],visual=visual))
            if source.get('ask'):
                page['evidence'][-1]['ask']=source['ask']
                page['evidence'][-1]['bound_readings']=source.get('cells',[])+source.get('points',[])
            if source.get('facts'):
                page['evidence'][-1]['facts']=source['facts']
            if source.get('pace'):
                page['evidence'][-1]['pace']=source['pace']
        units=source.get('units',{})
        records=source.get('records')
        if records and candidates:
            from evidence_parts import contains_records,bound_kind
            valid=[n for n in candidates if pages[str(n)].get('units',{}).get(bound_kind(records))
                   and contains_records(records,specs[str(n)]['units'],pages[str(n)]['objects'])]
            if not valid:
                problems.append(dict(kind='unmatched_records',item=item['item'],slides=candidates,
                                     fix='核对同组每项的条件、说明、结果和顺序，其他组或同页散词不能代替'))
            else:
                candidates=valid
        if units and candidates and not any(
                all(pages[str(n)].get('units',{}).get(k,0)>=v for k,v in units.items())
                and all(len(pages[str(n)]['parts'].get(k,[]))>=v for k,v in visual.items())
                for n in candidates):
            problems.append(dict(kind='missing_evidence_units',item=item['item'],slides=candidates,
                                 expected=units,fix='在证据所在页用 compose 重建预定部件。不得用其他页凑数。'))
        if visual and candidates and not any(all(len(pages[str(n)]['parts'].get(k,[]))>=v for k,v in visual.items()) for n in candidates):
            problems.append(dict(kind='missing_planned_visual',item=item['item'],slides=candidates,expected=visual,
                observed={str(n):{k:pages[str(n)]['parts'].get(k,[]) for k in visual} for n in candidates},
                fix='恢复原定关系。证据或表达方式有依据地变更时，先修订提纲并重验'))

def specific_label(text):
    name=re.sub(r'[\W_]+','',text).lower()
    # A repeated section name does not identify a variable or a comparison.
    return len(name)>=2 and not re.fullmatch(
        r'(?:第?[一二三四五六七八九十0-9]+[组项步]?|本页|主要|共同|关键|实验|研究|测试|模型|图中|数据|对比|对照|具体|局部|核心|结果|分析|说明|讨论|解读|解释|方法|条件|结论|证据|发现|现象|原因|意义|指标|参数|输入|输出|小结|背景|问题|方案|要点|标题|内容|比较|与|和)+',name)

def prose_crop(blob,source):
    """Conservative signal for prose in place of a cited plot. No OCR or semantic proof."""
    if not re.search(r'(?:图|\bfig(?:ure)?s?\.?)[ \t]*[S附]?\d',source or '',re.I):
        return False
    from io import BytesIO
    from PIL import Image
    from itertools import groupby
    from statistics import median
    try:
        with Image.open(BytesIO(blob)) as im:
            if min(im.size)<180:return False
            im.thumbnail((1200,1200))
            if im.mode in ('RGBA','LA','P'):
                foreground=im.convert('RGBA')
                im=Image.new('RGB',im.size,'white')
                im.paste(foreground,mask=foreground.getchannel('A'))
            mask=im.convert('L').point([255 if k<177 else 0 for k in range(256)])
    except (OSError,ValueError):
        return False
    w,h=mask.size
    raw=mask.tobytes()
    present=[raw.count(255,y*w,(y+1)*w)>w*.003 for y in range(h)]
    runs=[]
    for ink,ys in groupby(range(h),key=present.__getitem__):
        if not ink:continue
        lines=list(ys)
        if len(lines)>h*.13:return False
        if len(lines)<4:continue
        band=mask.crop((0,lines[0],w,lines[-1]+1))
        left,_,right,_=band.getbbox()
        # A continuous axis, grid or full-width rule is not running text.
        if right-left>=w*.44 and max(raw.count(255,y*w,(y+1)*w) for y in lines)<(right-left)*.72:
            runs.append((left,right,len(lines)))
    if len(runs)<10:return False
    left,right,height=map(median,zip(*runs))
    regular=[r for r in runs if abs(r[0]-left)<w*.055 and abs(r[1]-right)<w*.06 and abs(r[2]-height)<=height*.26]
    return len(regular)>=9 and len(regular)>=.6*len(runs) and len(regular)*height>=h*.26


def repeated_terms(report):
    """Three consecutive pages of plain name/definition rows with no comparison axis."""
    if report.get('mode')=='custom' or report.get('revision_scope'):return
    window=[]
    for n in report['body_pages']:
        rows=report['inspection'].get(str(n),{}).get('objects',[])
        labels=sorted([o for o in rows if o['role']=='pale_label' and o.get('box')],key=lambda o:o['box'][1])
        notes=sorted([o for o in rows if o['role']=='left_single' and o.get('box')],key=lambda o:o['box'][1])
        if (len(labels)<2 or len(labels)!=len(notes) or any(o['role'] not in
                ('header','header_rule','heading','source','pale_label','left_single','summary_label','independent_condition') for o in rows)
                or any(abs(a['box'][0]-labels[0]['box'][0])>2 or abs(a['box'][1]-b['box'][1])>10
                       or b['box'][0]<a['box'][0]+a['box'][2]-1 for a,b in zip(labels,notes))):
            window=[]
            continue
        if window and n!=window[-1][0]+1:window=[]
        window=(window+[(n,labels)])[-3:]
        if len(window)<3:continue
        shared=set()
        for col in zip(*(v for _,v in window)):
            words={re.sub(r'\s+','',a['text']) for a in col}
            if len(words)==1 and specific_label(col[0]['text']) and all(
                    max(o['box'][j] for o in col)-min(o['box'][j] for o in col)<=12 for j in (0,1)):
                shared.update(words)
        if len(shared)<2:yield [i for i,_ in window]





def repeated_lists(report):
    """Find consecutive single-column numbered pages, irrespective of scene names."""
    if report.get('mode')=='custom' or report.get('revision_scope'):
        return
    window=[]
    for n in report.get('body_pages',[]):
        page=report.get('inspection',{}).get(str(n),{})
        parts=page.get('parts',{})
        numbers=set(parts.get('number',[]))
        objects=page.get('objects',[])
        labels=[o for o in objects if o.get('role')=='group' and o.get('box')]
        marks=[o for o in objects if o.get('id') in numbers and o.get('box')]
        # A list in a figure margin, or a multi-column comparison, is a different reading task.
        if (len(marks)<2 or len(labels)<2 or
            any(parts.get(k) for k in ('picture','chart','table','flow_arrow','result')) or
            any(max(o['box'][0] for o in seq)-min(o['box'][0] for o in seq)>16
                for seq in (marks,labels))):
            window=[]
            continue
        if window and n!=window[-1][0]+1:
            window=[]
        window.append((n,sorted(labels,key=lambda o:o['box'][1])))
        window=window[-3:]
        if len(window)<3:
            continue
        # Two stable row headings in the same slots allow a genuine comparison series.
        common=set()
        for group in zip(*(items for _,items in window)):
            names={re.sub(r'\s+','',o['text']) for o in group}
            if len(names)==1 and all(max(o['box'][j] for o in group)-min(o['box'][j] for o in group)<=12 for j in (0,1)):
                common.update(name for name in names if specific_label(name))
        if len(common)<2:
            yield [i for i,_ in window]


def continuous_commentary(page,minimum=2):
    # A single specimen can have a legitimate sequence of notes. Look for
    # recurrent stacks beside a main exhibit, including mirrored layouts.
    objs=[o for o in page.get('objects',[]) if o.get('box')]
    figs=[o for o in objs if o['role'] in ('picture','chart') and o['box'][2]*o['box'][3]>32000]
    if len(figs)!=1:
        return False
    x,y,w,h=figs[0]['box']
    for left in (True,False):
        column=[]
        for o in objs:
            a,b,c,d=o['box']
            if (a+c<=x+1 if left else a>=x+w-1) and min(b+d,y+h)-max(b,y)>0:
                column.append(o)
        rows=[o['box'] for o in column if o['role'] in ('body','bullet','short_body','left_multiline') and o['box'][3]>=55]
        if len(rows)<minimum:
            continue
        # Distinguish resolved relationships in this column from decoration elsewhere.
        if any(o['role'] in ('table','chart','picture','flow_arrow','connector','leader') for o in column):
            continue
        keys=[o['box'] for o in column if o['role'] in ('group','pale_label','dark_label',
                'pale_long_label','main_column_heading','subheading','result') and specific_label(o.get('text',''))]
        def linked(row):
            a,b,c,d=row
            return any((min(a+c,u+s)>max(a,u) and -1<=b-v-t<=36) or
                       (-1<=a-u-s<=42 and v-5<=b<=v+t)
                       for u,v,s,t in keys)
        if sum(map(linked,rows))>=2:
            continue
        if any(min(a+c,u+s)-max(a,u)>.6*min(c,s) and b+d<=v+1
               for a,b,c,d in rows for u,v,s,t in rows):
            return True
    return False


def unit_prompt(page):
    """A local choice from the actual data arrangement, not the declared scene."""
    # Pure readings, not sentences containing a number. Restrict to a complete
    # one-column numbered list with the same displayed unit on every row.
    rows=page.get('objects',[])
    numbers=[o for o in rows if o['role']=='dark_label' and o.get('text','').strip().isdecimal()]
    titles=[o for o in rows if o['role']=='group' and o.get('box')]
    notes=[o for o in rows if o['role'] in ('body','short_body','left_single','left_multiline')]
    if (len(numbers)==len(titles)==len(notes)>=2
            and max(o['box'][0] for o in titles)-min(o['box'][0] for o in titles)<=16
            and not any(o['role'] in ('picture','chart','table','result','flow_arrow','connector') for o in rows)):
        values=[re.fullmatch(r'[≈<>≤≥+−-]?\d+(?:\.\d+)?\s*(%|％|(?:[kMmnμµ]?)(?:Ω|V|A|W|Hz|s|m)|°C|℃|秒|小时|次|天|圈|个百分点)',o['text'].strip()) for o in notes]
        if all(values) and len({v[1] for v in values})==1:
            return '同单位数值被排成编号说明。用 reading 对齐量名与读数；逐项核数用原生表。'
    if continuous_commentary(page,3):
        return '主图旁多段说明缺少区分。对照量改 label/value，传递改 stage/output，原图回指用定位；确有逐项讲解次序才用 title/detail。'
    return None


def repeated_panels(report):
    """Compare actual side-panel geometry, including non-adjacent reuse."""
    if report.get('mode')=='custom' or report.get('revision_scope'):
        return
    if report.get('visual_pass'):
        stack=[]
        for n in report.get('body_pages',[]):
            page=report['inspection'].get(str(n),{})
            if continuous_commentary(page):
                stack.append((n,page,[]))
        if len(stack)>=4 or any(b[0]-a[0]==2 for a,b in zip(stack,stack[2:])):
            yield stack
    groups={}
    for n in report.get('body_pages',[]):
        page=report.get('inspection',{}).get(str(n),{})
        objs=[o for o in page.get('objects',[]) if o.get('box')]
        def center(o):
            x,y,w,h=o['box']
            return x+w/2,y+h/2
        figs=[o for o in objs if o['role'] in ('picture','chart') and o['box'][2]*o['box'][3]>32000]
        if not figs: continue
        left=center(max(figs,key=lambda o:o['box'][2]*o['box'][3]))[0]<480
        panel=[o for o in objs if (center(o)[0]<480)!=left and
               o['role'] in ('dark_label','pale_long_label','pale_label','group','body','bullet')]
        panel.sort(key=lambda o:center(o)[1])
        labels=[o for o in panel if o['role'] not in ('body','bullet')]
        if len(labels)<2 or len(panel)-len(labels)<2: continue
        # A round/square number is the same slot, even when a 1 pt shift
        # crosses a position bucket or reverses its order with the title.
        def badge(o):
            return o['role']=='dark_label' and re.fullmatch(r'\d+|[一二三四五六七八九十]',o['text'].strip())
        content=[o for o in panel if not badge(o)]
        if len(content)!=len(panel):
            labels=[o for o in labels if not badge(o)]
            key=(left,'numbered',tuple('text' if o not in labels else 'label' for o in content))
        else:
            key=(left,tuple(('text' if o not in labels else 'label',round(center(o)[0]/100)) for o in panel))
        groups.setdefault(key,[]).append((n,page,labels))
    for rows in groups.values():
        if len(rows)>=4 or any(b[0]-a[0]==2 for a,b in zip(rows,rows[2:])):
            yield rows

def composition_runs(report,exceptions=None):
    """Count actual relationships independently of page orientation or declared layout."""
    from collections import Counter
    seen={}
    for n in report.get('body_pages',[]):
        obs=report['inspection'].get(str(n),{}).get('objects',[])
        r=Counter(o['role'] for o in obs)
        exc=str((exceptions or {}).get(str(n),''))
        if exc.startswith('用户指定同版：') and len(exc.split('：',1)[1].strip())>=8:continue
        if any(r[k] for k in ('leader','locator','connector','flow_arrow','table')):continue
        media=r['picture']+r['chart']
        labels={re.sub(r'\s+','',o['text']) for o in obs if o['role'] in ('group','pale_label','dark_label')
                and o.get('text') and specific_label(o['text'])}
        count=r['body']+r['short_body']+(0 if r['chart'] else r['independent_condition'])
        if media==1 and count>=2:key='单图配说明'
        elif not media and count>=3 and (r['group']+r['dark_label']+r['pale_label']>=3):key='整页列项'
        else:continue
        seen[int(n)]=(key,{re.sub(r'\s+','',o['text']):o['box'][:2] for o in obs
            if o.get('box') and o.get('text') and o['role'] in ('group','pale_label','dark_label')
            and re.sub(r'\s+','',o['text']) in labels})
    def shared(ns):
        names=set.intersection(*(set(seen[n][1]) for n in ns))
        return sum(all(max(axis)-min(axis)<=12 for axis in zip(*(seen[n][1][name] for n in ns))) for name in names)>=2
    for key in ('单图配说明','整页列项'):
        ns=[n for n,(k,_) in seen.items() if k==key]
        for j in range(len(ns)-2):
            run=ns[j:j+3]
            if run[-1]-run[0]<=4 and not shared(run):
                yield f'第 {run} 页反复用{key}。换方向、穿插其他页或改题签未改变读法。按数据关系重组或合页。'
                break
    if len(seen)>=5 and len(seen)*2>len(report['body_pages']) and not shared(seen):
        yield f'第 {list(seen)} 页以单图说明或整页列项为主，超过正文一半。重构需要比较、定位和推导的页面。'


def first_draft_checks(pages,evidence,plans,exceptions=None,*,source_dir=None):
    """Use visible objects before serialization. PDF and final semantic checks still apply."""
    from evidence_parts import contains_records
    from finish_blue import compact,focus_matches,focus_spans
    exceptions=exceptions or {}
    def reason(n):
        return str(exceptions.get(str(n),''))
    def specified(n):
        s=reason(n)
        return s.startswith('用户指定同版：') and len(s.split('：',1)[1].strip())>=8
    report=dict(body_pages=[int(k) for k in pages],inspection=pages,visual_pass=True)
    yield from composition_runs(report,exceptions)
    for run in repeated_terms(report):
        if not all(specified(n) for n in run):
            yield f'第 {run} 页连续整页只用短签加单行说明，缺少同位比较。先核能否合页。分组可用 comparison_rows，测量时间可用 category_grid，定量结果用 figure_readings 或逐格查数表。'
    for run in repeated_lists(report):
        if not all(specified(n) for n in run):
            yield f'第 {run} 页连续单列编号，缺少固定对读项。按实际任务改为原图定位、成对读数、逐行对照或流程。'
    for group in repeated_panels(report):
        active=[(n,labels) for n,_,labels in group if not specified(n)]
        if len(active)<3:continue
        # Image-only comparisons need the PDF, source and coordinates at final review.
        if all(reason(n).startswith('图内对照：') and reason(n).count('｜') in (2,6) for n,_ in active):
            continue
        stable=set()
        for col in zip(*(labels for _,labels in active)):
            names={compact(o['text']) for o in col}
            if len(names)==1 and specific_label(col[0]['text']) and all(
                    max(o['box'][j] for o in col)-min(o['box'][j] for o in col)<=12 for j in (0,1)):
                stable.update(names)
        if len(stable)<2:
            yield f'第 {[n for n,_ in active]} 页反复使用相同图旁说明，未找到两项同位对照。检查各页要回答的问题，按证据重新分组。'
    prompts=[compact(i['ask']) for i in evidence if i.get('ask')]
    if len(prompts)>=3 and len(set(prompts))==1 and re.search('本页|该页|具体判断|本项|这页|什么结论',prompts[0]):
        yield '全部追问都在复用通用句。只对关键分支提出含实际对象、条件或量的具体问题。需横向比较的同一专业问题可保留。'
    body_text={}
    for key,page in pages.items():
        body_text[key]=[span for o in page['objects'] if o['role'] not in
                        ('header','heading','source','summary_label','table','chart','picture')
                        for v in o.get('text_segments',[o['text']]) for span in focus_spans(v)]
        for o in page['objects']:
            if joined_fragments(o['role'],o.get('text','')):
                yield f"第 {key} 页对象 {o.get('id')} 连续标点。不同判断分框，同一判断两行用 body 元组，不能用分号替代换行。"
        msg=unit_prompt(page)
        if msg and not specified(int(key)):yield f'第 {key} 页：{msg}'
    table_cache={}
    for i,item in enumerate(evidence,1):
        visual=dict(item.get('visual',{}))
        for role,field in [('table','cells'),('chart','points'),('picture',None)]:
            if role in item.get('need',[]) or (field and item.get(field)):
                visual[role]=max(visual.get(role,0),1,item.get('need',[]).count(role))
        from collections import Counter
        from review_story import placement_error,binding_issues
        art=Counter(o['sha256'] for o in item.get('figures',[]))
        if art:visual['picture']=max(visual.get('picture',0),sum(art.values()))
        units=item.get('units',{})
        records=item.get('records')
        if not (visual or units or records or item.get('facts') or item.get('keep')):continue
        def missing_words(p,body):
            words=body+p.get('cell_text',[])+p.get('plot_text',[])
            return [a for a in item.get('keep',[]) if not any(
                focus_matches(v,words,split_runs=False) for v in (a if isinstance(a,list) else [a]))]
        def missing_keep(p,body):
            # Numeric chart labels can depend on the renderer. Match and report
            # the same requirements here, leaving display checks to the PDF.
            if not p['parts'].get('chart'):
                return missing_words(p,body)
            if 'plot_text' not in p:return []
            return [a for a in missing_words(p,body)
                    if not any(re.search(r'\d',v) for v in (a if isinstance(a,list) else [a]))]
        def data_issues(p):
            return binding_issues(item,p) if 'bindings' in p else []
        def matches(key):
            p=pages[key]
            if art-Counter(p.get('images',[])):return False
            if placement_error(item,p.get('positions',([],[]))):return False
            if any(len(p['parts'].get(k,()))<v for k,v in visual.items()):return False
            if any(p['units'].get(k,0)<v for k,v in units.items()):return False
            if records and not contains_records(records,plans[key].get('units',[]),p['objects']):return False
            body=body_text[key]
            if data_issues(p):return False
            if missing_keep(p,body):return False
            return all(focus_matches(v,body,split_runs=False) for v in item.get('facts',[]))
        candidates=[key for key in pages if matches(key)]
        if candidates and source_dir is not None and item.get('source_refs'):
            from review_story import early_table_check
            try:early_table_check(item,pages,candidates,source_dir,table_cache)
            except (ValueError,TypeError,KeyError) as exc:
                yield f'证据 {i} 原表预核失败。{exc}。核对原始文件、行列名、实页对象及提纲 cells。'
        if not candidates:
            gaps=[]
            for key,p in pages.items():
                body=body_text[key]
                absent=missing_keep(p,body)
                facts=[v for v in item.get('facts',[]) if not focus_matches(v,body,split_runs=False)]
                missing_art=art-Counter(p.get('images',[]))
                needs=Counter(visual)-Counter({k:len(v) for k,v in p['parts'].items()})
                missing_units=Counter(units)-Counter(p['units'])
                bad_records=bool(records and not contains_records(records,plans[key].get('units',[]),p['objects']))
                issues=data_issues(p)
                cost=sum(min((len(v['differences']) for v in issue.get('candidates',[])),default=2) for issue in issues)
                rank=(sum(needs.values())+sum(missing_art.values())+sum(missing_units.values()),
                      cost+len(absent)+len(facts)+bad_records,int(key))
                gaps.append((rank,key,absent,facts,missing_art,issues,needs,missing_units,bad_records))
            hint=''
            if gaps:
                _,n,absent,facts,missing_art,issues,needs,missing_units,bad_records=min(gaps)
                hint=f'最接近的正文为第 {n} 页。'
                for label,counts in [('必需部件',needs),('登记组合 units',missing_units)]:
                    if counts:hint+='缺'+label+' '+ '、'.join(f'{k}×{v}' for k,v in counts.items())+'。'
                if bad_records:hint+='records 与登记组合不匹配，核对逐项文字、角色及顺序。'
                if absent:hint+=f'缺 keep={absent}。'
                if facts:hint+=f'缺 facts={facts}。'
                if absent or facts:hint+='总述、灰条和备注不算正文。'
                for issue in issues:
                    hint+=' '+issue['kind']+' '
                    if 'reason' in issue:hint+=issue['reason']
                    elif issue.get('objects_with_labels',0)>1:hint+='同名对象不唯一。双表核 table_side，双图核 chart_side，其余核行列和系列名。'
                    elif issue.get('candidates'):
                        cand=min(issue['candidates'],key=lambda v:len(v['differences']))
                        for d in cand['differences'][:3]:
                            hint+=f"对象 {cand['shape_id']} 的 {d['labels']} 登记 {d['expected']}，读到 {d['observed']}。"
                    else:hint+='缺少可绑定的简单原生表或分类图。'
                sample=[s[:55] for s in body_text.get(str(n),[]) if s][:3]
                if sample and (absent or facts):hint+=f' 正文片段 {sample}。同义表达可用 keep 候选列表，表格读数用 cells。'
                if not missing_art:hint+=placement_error(item,pages[str(n)].get('positions',([],[])))
                if missing_art:hint+='核对缺少的入稿图指纹 '+', '.join(h[:12] for h in missing_art)+'。'
            yield f'证据 {i}（{item["point"]}）未在同页落实正文及必需部件。{hint}'


def questions(report):
    if any(p.get('reader_prompt') for p in report['inspection'].values()):
        return {k:{'1':p['reader_prompt']} for k,p in report['inspection'].items() if p.get('reader_prompt')}
    return {k:{str(e['item']):e['ask'] for e in page.get('evidence',[]) if e.get('ask')}
            for k,page in report['inspection'].items() if any(e.get('ask') for e in page.get('evidence',[]))}


def reader_files(report,dst):
    """Only public-facing body images and open questions, no answer key."""
    import shutil
    from hashlib import sha256
    folder=dst/'reader'
    folder.mkdir()
    task={'mode':'','pages':{}}
    entries={}
    for n in report['body_pages']:
        path=dst/f'body-{n:02}.png'
        if path.is_file():
            target=folder/path.name
            shutil.copyfile(path,target)
            entries['reader/'+path.name]=sha256(target.read_bytes()).hexdigest()
    for page,items in questions(report).items():
        task['pages'][page]={k:dict(question=v,answer='',quote='',revision=None) for k,v in items.items()}
    text="""只看本目录的图片和问题，不查看上级目录或作者说明。先按全页缩略图看主次，再放大核证据。
按实体页号回答 response.json 中每个问题。answer 写你从主体得到的具体答案，不复述问题。quote 摘取直接支持回答的正文原词，保留条件、读数或对象；多处原词以全角 ｜ 分隔，表格按同一行的完整单元格摘录，格间留空格，保留负号和单位。不可只摘单字或裸数。已绑定的同轴读数或单张单系列原生簇状柱图、条形图，可按“量名或类目 实排读数”摘录，同一对中间留空格。多系列图用可核对的解读原句，另据图例人工核对。若需猜、反复找或画面答非所问，在 revision 指出哪一处、哪一步、应如何重组。revision 初值 null 表示尚未判读。确认能直接回答且无需返工时填空字符串 ""，不要填空格。不要代作者补齐缺项。
检查连看时不同任务是否都要通读同样的一栏字。即使答案正确，若信息主次妨碍判读，也要指出。可辨的简洁页不用增加装饰。mode 初值为空，须由实际读者填 independent（未接触作者分析的独立读者）或 self（作者自检）。只填 response.json，不改问题。"""
    (folder/'任务.txt').write_text(text,encoding='utf8')
    entries['reader/任务.txt']=sha256((folder/'任务.txt').read_bytes()).hexdigest()
    (folder/'response.json').write_text(json.dumps(task,ensure_ascii=False,indent=2),encoding='utf8')
    return entries


def _alert_lines(report):
    """Map original detections to the editable keys without changing the report."""
    grouped=defaultdict(list)
    prompts=defaultdict(list)
    by_page=defaultdict(list)
    for i,(key,a) in enumerate(zip(alert_groups(report),report['review']),1):
        if not isinstance(a,dict):
            by_page[None].append(f'提醒 {key}  '+json.dumps(a,ensure_ascii=False))
            continue
        grouped[key].append((i,a))
        if a.get('kind'):prompts[a['kind']].append(a.get('check'))
    # A kind with two different instructions must retain the actual text per entry.
    shared={kind:texts[0] for kind,texts in prompts.items()
            if len(texts)>1 and isinstance(texts[0],str) and texts[0] and len(texts[0].splitlines())==1
            and all(t==texts[0] for t in texts)}
    guide=[]
    if shared:
        guide.append('以下同类检查说明只列一次。逐页看实物，按每条提醒的 alerts 键分别记录。')
        guide.extend(f'{kind}  {check}' for kind,check in shared.items())
    if 'check_panel_boundaries' in prompts:
        guide.append('同源对照组用 compare-页号-序号 定位，含 -2 等后续页。按图号逐张核原图和裁边。')
    for key,rows in grouped.items():
        _,a=rows[0]
        kind=a.get('kind','')
        slide=str(a.get('slide'))
        page=report['inspection'].get(slide)
        row={k:v for k,v in a.items() if k!='kind' and not (page and k=='slide')
             and not (k=='check' and shared.get(kind)==v)}
        if len(rows)>1:
            row.pop('shape',None)
            row['原提醒号→对象号']={str(i):entry['shape'] for i,entry in rows}
            changes={str(i):{k:v for k,v in entry.items() if k!='shape' and a.get(k)!=v}
                     for i,entry in rows[1:]}
            if any(changes.values()):row['不同检查项']={k:v for k,v in changes.items() if v}
        if page and kind=='review_semantic_break' and not row.get('text'):
            text=next((o.get('text') for o in page.get('objects',[]) if o.get('id')==a.get('shape')),None)
            if text:row['原句']=text
        if page and kind=='check_panel_boundaries':
            bound=page.get('image_sources',{}).get(str(a.get('shape_id')),{})
            match=re.fullmatch(r'image-(\d+)-(\d+)',bound.get('input_key',''))
            if match and match[1]==slide:
                row['同源对照组']=f'compare-{int(slide):02}-{match[2]}'
        rest='  '+json.dumps(row,ensure_ascii=False,separators=(',',':')) if row else ''
        by_page[slide if page else None].append(f'提醒 {key}  {kind}'+rest)
    return guide,by_page


def evidence_locator(item):
    """Locate the author's source terms after first reading. Never fill a reply."""
    hints=[]
    if item.get('facts'):
        hints.append('正文原词任选一处 '+json.dumps(item['facts'],ensure_ascii=False))
    if item.get('bound_readings'):
        hints.append('按同一组取行名或列名和完整值 '+json.dumps(item['bound_readings'],ensure_ascii=False,separators=(',',':')))
    return ' 或 '.join(hints)


def readout(report):
    """One ordered, read-only view. The JSON form is the only place to record decisions."""
    def show(value):
        return json.dumps(value,ensure_ascii=False,separators=(',',':'))
    lines=[('限定范围复核  ' if report.get('revision_scope') else '全稿复核  ')+report['status'], '文件  '+report['pptx']+' / '+report['pdf']]
    if report.get('review_version')==3 and report.get('status') in ('REVIEW_REQUIRED','COVER_PENDING_REVIEW_REQUIRED'):
        lines.append('填写 decisions.json 时，pages 的 quote 摘本页实排一行内的连续词句，图中文字未必可提取。reader 的 quote 只引主体，表格同一行用空格隔开完整数据格。')
        kinds={a.get('kind') for a in report['review'] if isinstance(a,dict)}
        formats={
            'review_source_rows':'写全未核行名，说明是否需要纳入，漏项补回后重验',
            'review_source_claim':'注明提示中的对象行名及其判断依据，核正文与讲稿，错误返工后重验',
            'review_problem':'已知页号｜正文原词｜缺口页号｜正文原词｜后文怎样回答',
            'review_content_extent':'实排原行｜主证据位置与可读性｜放大、重分或合页的影响及取舍',
            'review_table_purpose':'表内实排数据格｜原表行列与工况｜是否还需重算及答案位置｜表外判断及依据'}
        lines.extend(f'alerts 中 {kind} 用 {form}' for kind,form in formats.items() if kind in kinds)
        if report.get('editable_behavior')!='VERIFIED':
            lines.append('几何测量不覆盖改字后的变化。试改只用副本，增行后复查下一个框。未实测的编辑行为注明待验。')
    if test:=report.get('edit_roundtrip'):
        lines.append(f'内存试改重开读回 {test["tested"]} 项。{test["scope"]} 逐页见 edit_roundtrip.pages。')
    if 'source_audit' in report:
        audit=report['source_audit']
        locators=[r for r in audit['refs'] if r['checked'] not in ('cell','rate')]
        counts=defaultdict(int)
        for r in audit['refs']:
            if r['checked']=='cell':counts[r['input']]+=1
        if counts:locators.append({'原值比对登记数（含重复）':dict(counts),'逐格明细':'review.json / source_audit'})
        lines.append('原文定位（不判定科学结论）  '+(show(locators) if locators else '已登记占比原表' if audit['refs'] else '未绑定源文件，按原件人工核对'))
        rates=sum(p['rates'] for p in audit['coverage'].values()) if 'coverage' in audit else sum(len(r.get('rates',[])) for r in audit['refs'])
        rounded=[(r['slides'],row['row'],row['display']) for r in audit['refs']
                 for row in r.get('rates',[]) if row.get('rounded_equality')]
        if rounded:lines.append('下列算式有舍入，宜用 ≈ 表示近似值，准入仍按原值判断  '+show(rounded))
        if rates:lines.append(f'按原始计数复算 {rates} 项占比，逐行记录见 review.json / source_audit。核分母及样本范围。')
        decisions=sum(p['decisions'] for p in audit['coverage'].values()) if 'coverage' in audit else sum('passed' in row for r in audit['refs'] for row in r.get('rates',[]))
        if decisions:lines.append(f'已核 {decisions} 行通过标记与表内门槛一致。门槛依据、未过原因和正文结论仍需核原件。')
        if any(r['checked']=='cell' for r in audit['refs']):
            lines.append('已逐格比对指定原值。分母、单位口径、计算及外推仍需核原件。')
        if coverage:=audit.get('coverage'):
            unbound=[n for n,row in coverage.items() if not row['files']]
            manual=[n for n,row in coverage.items() if row['tables'] and not (row['direct'] or row['rates'])]
            for n,row in coverage.items():
                if missing:=row['unverified_percent']:
                    lines.append(f'第 {n} 页未用原表核数的百分比（含门槛）  '+show(missing[:10])+(' 等，详见 coverage' if len(missing)>10 else ''))
            if unbound:lines.append('未绑定来源文件的正文或导读页  '+ '、'.join(unbound)+'。逐页核原件，非材料判断单独说明。')
            if manual:lines.append('这些页的原生表未与原始数据逐项比对  '+'、'.join(manual)+'。按原始数据补登记或人工核算。')
            lines.append('逐页核数范围见 review.json 的 source_audit.coverage。按页列出登记的原值、占比和准入项，不代表其余数字。')
        if audit['claims']:lines.append('回查强断言的条件、对照及相反证据  '+show(audit['claims']))
    if report.get('reference_kind'):
        label='已复验结案的基线，仍需核实认可来源' if report['reference_kind']=='verified_closure' else '普通对照，未验证认可资格'
        lines.append('参照  '+label+'  '+report['reference_pptx'])
        if report.get('unmapped_previous_pages'):
            lines.append('未映射旧页  '+show(report['unmapped_previous_pages']))
    if report.get('review_version')==3:
        grouped=defaultdict(list)
        for key,issue in zip(alert_groups(report),report['review']):
            if issue['kind']=='review_reading_axis':grouped[key].append(issue['shape'])
        for key,ids in grouped.items():
            if len(ids)>1:lines.append(f'同页同轴合并在 alerts {key}，逐个核对象 {ids}。一次写全对应关系。')
    reads={}
    endings=[]
    for n in report.get('body_pages',[]):
        page=report.get('inspection',{}).get(str(n),{})
        key=re.sub(r'\s+','',str(page.get('read') or ''))
        if key: reads.setdefault(key,[]).append(n)
        for o in page.get('objects',[]):
            if o.get('role')=='summary_label':
                endings.append(f"{n}  {o.get('text','')}")
    for group in reads.values():
        if len(group)>1: lines.append(f'读法相同 {group}，核对同位参照和各页差异。')
    if endings:
        lines.append('连读页底条，逐句与本页总述对照。只在原 alerts 记录。')
        lines.extend(endings)
    tables=[]
    for n in report.get('body_pages',[]):
        parts=report.get('inspection',{}).get(str(n),{}).get('parts',{})
        if not parts.get('table') or (tables and n!=tables[-1]+1):
            tables=[]
        if parts.get('table'):
            tables.append(n)
            if len(tables)==3:
                lines.append(f'从第 {tables[0]} 页起连续用表（含图表组合）。逐页回查 review_table_purpose：哪些值需要逐格核对，哪些判断还要听众重算？')
    for group in repeated_panels(report):
        pages=[n for n,_,_ in group]
        lines.append(f'先核第 {pages} 页主图与说明区。读法变化先重排。固定对读须有同位对象和各页独有依据，见 tools.md 图文复用检查。')
    for run in repeated_terms(report):
        lines.append(f'核 {run} 页连续短签列表，按研究关系改排，保留有据的固定比较。')
    for run in repeated_lists(report):
        lines.append(f'结案前须重排 {run}：连续整页编号，未见两项同位共同组题。核对证据关系，见 tools.md 连续编号页。')
    if report.get('framing'):
        lines.append('听众的问题  '+report['framing']['question'])
        lines.append('提纲的回答  '+report['framing']['answer'])
    lines.append('初读连讲：先看导读、总述和结论。逐页用自己的话讲出新增事实。')
    for k,p in report['inspection'].items():
        salient=[o['text'] for o in p['objects'] if o['role'] in ('heading','summary_label','paper_summary')]
        if int(k) in report.get('body_pages',[]) and not any(o['role']=='heading' for o in p['objects']):
            salient=[o['text'] for o in p['objects'] if o['role']=='header']+salient
        if salient:
            lines.append(f"第 {k} 页  "+' / '.join(salient))
        for e in p.get('evidence',[]):
            if e.get('facts'):
                lines.append('  同框核对  '+' / '.join(e['facts']))
            if e.get('link'):
                lines.append('  下一步  '+e['link'])
    if report.get('reader_test'):
        lines.extend(['','先保存 reader 初读。下列定位仅供制作者复核。每页 evidence 逐问写依据和判断，同页合写一次。'])
    for k in ('blocks','pending'):
        if report[k]:
            lines.append(k+'  '+show(report[k]))
    if report['content_review']['status']=='REWORK':
        lines.append(show(report['content_review']))
    if report.get('shared_sources'):
        lines.append('同一原页分散在几张幻灯片。左看原页，右核各页取图。先查同一对象、日期或工况在各图的读数与采样口径。差异写入原有 evidence。')
        for group in report['shared_sources']:
            refs='、'.join(f'第{n}页对象{ident}' for n,ident in group['uses'])
            source_page=f"第{group['page']}页" if group['page'] is not None else '整图与嵌入图'
            lines.append(f"{group['file']}  原件 {group['source'][:10]} {source_page}  {refs}")
    guide,by_page=_alert_lines(report)
    lines.extend(guide)
    for k,page in report['inspection'].items():
        lines.extend(['',f"第 {k} 页  {int(k):02}.png  {page['role']}  "+str(report['structures'].get(k,''))])
        if k in report['revision_scope']:
            lines.append('范围  '+report['revision_scope'][k])
        lines.extend(['实排  '+' / '.join(page['lines']),
                      '依据  '+str(page['source'] or '')+'  '+str(page['read'] or '')])
        for item in page.get('evidence',[]):
            locate=report.get('reader_test') and item.get('ask') and evidence_locator(item)
            detail={name:v for name,v in item.items() if not locate or name not in ('ask','facts','bound_readings')}
            lines.append(('简讲提纲  ' if item.get('pace')=='简讲' else '提纲  ')+show(detail))
            if locate:
                lines.append(f"  pages.{k}.evidence 追问{item.get('item','')}  {item['ask']}")
                lines.append('  引文定位  '+locate)
        for cue in page.get('table_focus',[]):
            lines.append(f"  表 {cue['table']} 总述提及{'、'.join(cue['lead_rows'])}，强调格在{'、'.join(cue['marked_rows'])}。先指给听众看主对照，另有极值时说明标色含义或留到讨论。")
        if page['parts']:
            lines.append('部件编号  '+show(page['parts']))
        lines.extend(by_page[k])
    lines.extend(['','过渡  '+'  '.join(report['transitions'])])
    lines.extend(by_page[None])
    return '\n'.join(lines)+'\n'


def alert_groups(report):
    # Keep every detection in review.json. Only group the same comparison axis,
    # never table grounding, different page/labels or a separate science question.
    heads={}
    for i,issue in enumerate(report['review'],1):
        key=str(i)
        if (report.get('review_version')==3 and issue.get('kind')=='review_reading_axis'
                and issue.get('labels') and issue.get('shape') is not None):
            key=heads.setdefault((issue['slide'],tuple(issue['labels'])),key)
        yield key

def form(report,*,detailed=False):
    integrated=report.get('page_review')=='integrated' and not detailed
    scoped=bool(report['revision_scope'])
    rows={}
    for k,p in report['inspection'].items():
        row=dict(evidence='',hierarchy='')
        if not integrated:
            row.update(wording='',omissions='')
        if report.get('reader_review') and (int(k) in report['body_pages'] or p['role'] in ('opening','paper_opening')):
            row['retell']=''
        if not integrated and report.get('reader_review',0)>=2 and 'retell' in row:
            row['visual_read']=''
        if p['lines']:
            row['quote']=''
        rows[k]=row
    output=dict(pptx=report['pptx'],pdf=report['pdf'],pages=rows,
        transitions=dict.fromkeys(report['transitions'],''),
        whole=dict.fromkeys(['scope','impact'] if scoped else ['argument','counterexample','redundancy']+(['first_read'] if report.get('reader_review') else [])+(['color_consistency'] if report.get('reader_review',0)>=2 else []),''),
        alerts=dict.fromkeys(alert_groups(report),''),
        exceptions={},pending=[],rework=[])
    if not scoped and report.get('review_version')==3:
        output['whole']['counterexample']=dict(status='',basis='',changes={})
    return output





