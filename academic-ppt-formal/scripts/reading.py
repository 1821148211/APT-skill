"""Read uncaptioned passages and flag relations that may have vanished in a draft."""
import re
from unicodedata import normalize

MOVE=r'\b(?:migrat|diffus|transport|transmit|propagat|transfer|flow|pass)(?:e|es|s|ion|ed|ing)?\b|迁移|扩散|传递|流向|穿过|输送'
SITE=r'\b(?:into|through|across|onto|towards?|from|to the|interface|surface)\b|界面|表面|内部|从.+到|至|进入|到达|迁移到|穿过'
CAUSE=r'\b(?:causes?|leads? to|result(?:s|ing)? in|thereby|consequently|thus|induc(?:es?|ed))\b|导致|使得|引起|因而|进而|从而'
PAIR=r'\b(?:and|both|also|respectively)\b|以及|同时|分别|并且|和|及'
LIMIT=r'\b(?:however|whereas|although|except|but|yet|only when|fails? to|in contrast)\b|然而|但|尽管|仅当|反而|相比|失效'
COND=r'\b(?:when|under|without|if|during|compared)\b|条件|场景|情况下|时|对照组|相比|如果'
HEDGE=r'\b(?:may|might|could|hypothes\w*|suggest\w*|unclear|possibly|not|cannot|uncertain)\b|可能|推测|假设|尚未|未见|未观察到|仅在|只在|不能|未能|并非|不一定|无证据'
LOOP=r'feedback|fed back|returned to|反馈|回流|回传'
STEP=r'update|adjust|refine|revise|correct|retrain|修正|更新|调整|校正'
def has(p,s):return re.search(p,s,re.I)
def clean(s):
    s=re.sub(r'(?<=[a-z])-\s*\n\s*(?=[a-z])','',s)
    return re.sub(r'\s+',' ',normalize('NFKC',s)).strip()

def proposals(text):
    """Match within sentences. Only compare adjacent sentences inside the same paragraph."""
    for pi,para in enumerate(re.split(r'\n\s*\n',text),1):
        sentences=re.split(r'(?<=[。！？!?])\s*|(?<=[.])\s+(?=[A-Z])',clean(para))
        for j,s in enumerate(sentences):
            if len(s)<6:continue
            ctx=s
            if j and has(r'^(?:this |these |thus|however|因此|这使|由此|然而|从而|但)',s):
                ctx=sentences[j-1]+' '+s
            action=has(MOVE,ctx) and has(SITE,ctx)
            cause=has(CAUSE,s)
            serial=cause and has(r'\b(?:eventually|subsequently|in turn|followed by|then)\b|进而|继而|随后|最终',s[cause.end():])
            split=cause and not serial and has(PAIR,s[cause.end():])
            items=[]
            if action:items.append(('路径','谁从哪到哪，在何处变化？用 Sketch 画必要边界和移动方向，终点贴动作。原文没给的结构不补。','交换起终点后，图是否明显错误？'))
            if serial:items.append(('连续变化','先核中间环节，用同位状态图保留从原因到后果的顺序，勿把先后关系拆成独立并列项。','删去中间状态后会不会误解原因？'))
            elif cause:items.append(('分支' if split else '解释','核主语与结果。'+('若确有并列后果，用 flow 一对多；共享前因只画一次。若只是复合名词则取消分支。' if split else '只有方向获得支持才画因果箭头，否则用 shared_evidence 分开现象和推断。'),'结果之间真的有先后吗？逐条回指原句。'))
            if has(LOOP,ctx) and has(STEP,ctx):items.append(('反馈','用 Sketch 将检验输出接回实际被更新的环节，标出返回的内容。','删去回路是否会把迭代误读为单次操作？'))
            if has(LIMIT,ctx) and has(COND,ctx):items.append(('条件对照','先核两侧是否在比较同一对象。固定对象，按条件对齐表现和例外，用 correspondence。','互换条件是否改变结论？没有对应条件就保留原句。'))
            if items:
                yield dict(para=pi,sentence=j+1,quote=ctx,items=items,caution=bool(has(HEDGE,ctx)))

def alternatives(text):
    """Pair plausible readings, without assuming either is preferable."""
    t=clean(text)
    keys={name for r in proposals(text) for name,_,_ in r['items']}
    if has(r'循环|膨胀|收缩|阶段|前后|cycling|expansion|contraction|stages?|before.+after',t) and has(r'相比|对照|高于|低于|larger|smaller|than|compared|versus|倍',t):
        return ('按变化过程，evidence_band 让同一对象在各状态保持同位，比较量放在相邻说明。',
                '按权衡关系，左侧用 bars 或对读呈现同口径差异，右侧用变化图解释代价。无可比数字用原句。',
                '问变化发生在哪里，再问优势多大、限制何时出现。优先服从本页主问题。')
    if '路径' in keys:
        return ('沿发生位置读，用 Sketch 固定参照和边界，把动作标在图中。',
                '从观察到的结果反查证据，用 correspondence 按结果对齐条件与对应位置，小图保留同一参照。',
                '听众能否既找到变化地点，又区分每项后果的依据？不能由结果倒推因果。')
    if '反馈' in keys:
        return ('用 Sketch 显示返回点、更新对象及触发条件。','用 correspondence 逐轮对照输入、检验结果与修订，未提供轮次时按触发条件对照。','哪版更能说明下一轮究竟改了什么？')
    if '条件对照' in keys:
        return ('条件作行，correspondence 对齐同一对象在各条件下的结果。','关键例外作主证据，shared_evidence 连接适用范围和反例。','能否快速找到反例，同时准确说出适用条件？')
    if '分支' in keys or '解释' in keys or '连续变化' in keys:
        return ('按论证顺序组织依据和判断，已知依赖可用 flow，推测保留限定。','按可检验结果组织，用 shared_evidence 展开各项证据与限制。','哪版更容易区分观察、解释和未检验部分？')

def show(text,limit=4):
    pair=alternatives(text)
    if pair:
        print('关键页有两种可试读法，先核同一对象及所需证据。')
        for label,idea in zip(('A','B','同题复看'),pair):print(label,idea)
    rows=sorted(proposals(text),key=lambda x:-len(x['items']))
    seen=set()
    for r in rows:
        key=tuple(v[0] for v in r['items'])
        if key in seen:continue
        seen.add(key)
        print(f"段 {r['para']} · 句 {r['sentence']} 附近",r['quote'][:520])
        if r['caution']:print('有否定或不确定措辞。先核作用范围，保留原限定，不得直接画成已证实的方向。')
        for name,plan,test in r['items']:print(name,plan,'复看时问',test)
        if '路径' in key and '分支' in key:print('若两者确为同一事件，用 studio.path_effects 左侧画发生位置，右侧由该事件分出结果。否则拆开。')
        if len(seen)>=limit:break
    if not seen:print('未定位明确关系。找对象、变化和例外。只有定义或背景时保留精确原句，不补造流程。')

def critique(deck,basis=None,page_number=1):
    """Advisory only. Examine actual shapes, not a requested layout label."""
    for i,page in enumerate(deck.slides,1):
        if basis is not None and i!=page_number:continue
        shapes=list(page.shapes)
        words=[s for s in shapes if s.has_text_frame and s.text.strip() and .125<s.top/deck.slide_height<.92 and not s.name.startswith('source_')]
        text='。'.join(s.text for s in words)
        if not text and basis is None:continue
        art=[s for s in shapes if s.shape_type in (3,6,13,19) and s.width*s.height>.035*deck.slide_width*deck.slide_height]
        lines=[s for s in shapes if s.name.startswith('flow_path_') or s.shape_type==9 or s._element.xpath('./p:spPr/a:prstGeom[contains(@prst,"Arrow")]')]
        body=[s for s in words if s.name.startswith(('body_','short_body_'))]
        labels=[s for s in words if s.name.startswith(('dark_label_','pale_long_label_')) and not s.text.isdigit()]
        hints=[]
        if basis is not None:
            source=list(proposals(basis))
            obligations={v[0]:v[2] for r in source for v in r['items']}
            if any(r['caution'] for r in source) and not has(HEDGE,text):
                hints.append('原句含不确定或否定词。若限定同一结论，补回限制，避免用确定箭头替代假说。')
            if '路径' in obligations and not art:
                hints.append('原文有移动路径。若位置改变解释，请对照起点、介质和终点；一串文字箭头不能交代发生部位。')
            if '分支' in obligations and len(lines)<2:
                hints.append('原句可能有多个结果。请指认每项与共同原因的关系，排除将并列后果画成先后步骤。')
            hints.extend(obligations.values())
            hints.append('从原句回查改稿。逐项核对使关系成立的前提、变化方向、独立后果和未覆盖的例外。遗漏时原位补回，再渲染。')
        if not art and not any(s.name.startswith('flow_path_') or s.shape_type!=9 or s._element.xpath('.//a:tailEnd[@type!="none"]|.//a:headEnd[@type!="none"]') for s in lines):
            cues={a[0]:a for r in proposals(text) for a in r['items']}
            if cues and (len(body)>=2 or len(text)>90):
                hints.append('正文出现'+ '、'.join(cues)+'，未见承载关系的主图或连接。'+''.join(v[1] for v in cues.values()))
                if len(labels)>=3 and max(s.top for s in labels)-min(s.top for s in labels)<12700*5:
                    hints.append('并列标题同高。遮住段落，若看不出起点、终点或分支，合并共享对象，保留真正平行的结果。')
        if art and any(a.shape_type==6 for a in art):
            hints.append('检查原生图。遮住讲解，能否指认对象、变化位置和方向？若需口头指路，将标注移到对象旁或按同号对齐。')
        for s in body:
            t=clean(s.text)
            if len(t)>20 and any(t in clean(a.text) for a in words if a is not s):
                hints.append('正文整句与另一处重复。用证据、条件或反例替换重复句。')
        if hints:yield dict(slide=i,actions=list(dict.fromkeys(hints)))

