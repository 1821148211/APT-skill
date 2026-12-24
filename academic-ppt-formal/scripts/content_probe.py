"""Source passages and slide/notes cross-check. Candidates are not verified facts."""
import re,json,unicodedata
from pathlib import Path

from difflib import SequenceMatcher

RULES=[
('证据错位',r'没有直接|并未直接|并非直接|仅为假设|未直接|不代表|not directly|does not demonstrate','原图实际比较谁？删去超出比较范围的判断或换证据。'),
('划分与选优',r'划分顺序|留出|训练集|验证集|测试集|未见样本|held.out|split into|validation set|test(?:ing)? (?:samples|set|data)|randomly selected','明确独立单位、调参所用数据和最终测试，区分样本数与独立对象数。'),
('适用限制',r'尚未|不能|局限|未验证|未.*消融|仍需|无法|不同解释|争议|仅指|仅限|只能|独立确认|limitation|cannot|not necessarily|remains unclear|uncertain|confound','把使结论收窄的条件贴到对应结果旁，区分观察与解释。'),
('比较与例外',r'相比|对比|基线|最差|接近|较差|高于|低于|反而|但|而非|whereas|however|compared|baseline|poorer|outperform|in contrast|worst','给同条件参照和差异，保留最接近的对手或反例；不可比的统计量分开。'),
('方法变换',r'积分|归一化|标准化|辨识|剔除|转换|映射|每隔|滑窗|共享|拟合|估计参数|输入|解码|computed|calculated|integrat|normaliz|sampling|stride|standardiz|sliding window|mapped|converted|transformed|extracted|estimated by|fitted|decoder','将一个具体输入沿实际操作追到输出，保留粒度、单位和中间量。'),
('指标含义',r'平方|开方|分母|均方根|定义为|对应.*过程|表示.*时间|表征|is defined|refers to|corresponds to|denotes','说明比较对象、计算范围和这个指标能支持的判断。')]
def norm(t):
    return re.sub(r'\s+',' ',unicodedata.normalize('NFKC',t.replace('\xad',''))).strip()
def sentences(text):
    return [v.strip() for v in re.split(r'(?<=[。！？；])|(?<=[.!?])\s+(?=[A-Z])',norm(text)) if len(v.strip())>=6]
def kinds(t):
    return [(k,action) for k,pat,action in RULES if re.search(pat,t,re.I)]
def mine(doc):
    groups={}
    for i,pg in enumerate(doc,1):
        for block in pg.get_text('blocks'):
            if block[6]:continue
            raw=block[4]
            if re.match(r'^\s*(?:Fig(?:ure)?\.?\s*\d|Table\s*\d|\[\d+\])',raw,re.I):continue
            seq=sentences(re.sub(r'\u00ad\s*','',raw))
            for j,t in enumerate(seq):
                if len(t)<16 or len(t)>620 or re.search('doi.org|www\\.',t):continue
                for kind,action in kinds(t):
                    score=2*bool(re.search(r'\d+(?:\.\d+)?\s*(?:%|[a-zA-ZΩ]|个|次)',t))+int(len(t)>55)+int(len(kinds(t))>1)
                    if re.search(r'et al\.|\[\d+[,–\d ]*\]|^.{0,20}\b(?:doi|review)\b',t,re.I):score-=6
                    if re.search(r'^[a-z]',t):score-=2
                    if kind=='划分与选优' and re.search('training (?:set|data)|split|random|validation|留出|验证|划分',t,re.I):score+=5
                    if kind=='方法变换' and re.search('stride|interval|step size|samples?|integrat|normaliz|输入|归一化|提取',t,re.I):score+=3
                    if kind=='方法变换' and re.search('stride|sliding window|每隔|采样间隔',t,re.I):score+=5
                    if kind=='比较与例外' and re.search('worst|poorer|better|worse|than|outperform|高于|低于',t,re.I):score+=4
                    if kind=='适用限制' and re.search('limitation|cannot|局限',t,re.I):score+=2
                    if kind=='比较与例外' and re.search('slightly|closest|similar|接近|相近',t,re.I):score+=5
                    group=groups.setdefault(kind,{})
                    if i not in group or score>group[i][0]:group[i]=(score,t,action,' '.join(seq[max(0,j-1):j+2])[:1200])
    return [dict(kind=k,page=i,quote=t,action=a,context=c) for k,group in groups.items()
            for i,(_,t,a,c) in sorted(group.items(),key=lambda v:-v[1][0])[:3]]
def prompts(items):
    seen=set()
    for x in items:
        if x['kind'] in seen or x['quote'] in seen:continue
        seen.add(x['quote'])
        seen.add(x['kind'])
        yield "p%d %s · %s  回查 %s"%(x['page'],x['kind'],x['action'],x['quote'][:190])

def compact(t):
    return re.sub(r'[\W_]+','',norm(t).lower())
def gaps(visible,notes):
    v=compact(visible)
    found=[]
    for s in sentences(notes):
        t=compact(s)
        if not t or t in v:continue
        missing=[x for x in re.findall(r'(?<![\d.])\d+(?:\.\d+)?(?:%|mΩ|mV|Hz|秒|分钟|圈|倍|只)?',s)
                 if not re.search(r'(?<![\d.])'+re.escape(x)+r'(?!\d)',norm(visible))]
        cues=kinds(s)
        if not cues:continue
        if any(u in s for u in ('不能直接套用','不同解释','划分顺序','独立确认','没有直接比较')):
            pass
        elif not missing and len(t)>10 and all(t[j:j+2] in v for j in range(0,len(t)-1,2)):continue
        hit=sum(b.size for b in SequenceMatcher(None,t,v,autojunk=False).get_matching_blocks() if b.size>=2)/len(t)
        if hit>.74 and not missing:continue
        kind,action=cues[0]
        if re.search('先看|下面来看|下一页',s) and not missing and len(cues)==1:continue
        found.append(dict(kind=kind,quote=s,action=action,unmatched=missing))
    def priority(x):
        q=x['quote']
        if x['kind']=='证据错位' or re.search('独立确认|划分顺序|未.*消融|不同解释|不代表|仅指',q):return 0
        if re.search('初始学习率|优化器|讲一下|下一页|下面介绍',q):return 6
        if re.search('建议|复现时|可以尝试',q):return 5
        if re.search('积分|每升高|辨识|平方|分母|基线|反而|不能|未见|先.*再',q):return 1
        return 2 if x['unmatched'] else 3
    return sorted(found,key=priority)
def visible_text(slide):
    def walk(shapes):
        for a in shapes:
            if hasattr(a,'shapes'):yield from walk(a.shapes)
            if a.has_text_frame and not a.name.startswith('source_'):yield a.text
            if a.has_table:
                for c in a.table.iter_cells():yield c.text
            if a.has_chart:
                for s in a.chart.series:
                    yield str(s.name)
                    yield ' '.join(map(str,s.values))
    return '\n'.join(walk(slide.shapes))
def audit(deck):
    for i,slide in enumerate(deck.slides,1):
        if not slide.has_notes_slide or slide._element.get('show') in ('0','false'):continue
        frame=slide.notes_slide.notes_text_frame
        if frame is None:continue
        hits=gaps(visible_text(slide),frame.text)
        if hits:yield dict(page=i,candidates=hits)
def shared_comparison(left,right):
    """Identify two small standalone comparisons with an identical reference vector."""
    def extract(s):
        if len(s['parts'])!=1 or s['parts'][0].kind!='compare':return None
        d=s['parts'][0].data
        if len(d['metrics'])!=1 or not 2<=len(d['records'])<=3:return None
        rows=sorted(d['records'],key=lambda r:r[0])
        return (tuple(d['metrics'][0]),tuple(r[0] for r in rows)),{
            tuple(r[1][j] for r in rows):name for j,name in enumerate(d['models'])}
    a,b=extract(left),extract(right)
    if not a or not b or a[0]!=b[0]:return
    for values,label in a[1].items():
        if values in b[1] and len(set(values))>1:
            if (left.get('series') and left['series']==right.get('series')
                and left.get('fixed')==right.get('fixed') and len(set(left.get('fixed',())))>=2
                and left.get('condition') and right.get('condition')
                and left['condition']!=right['condition']):return
            return f"{label} 与 {b[1][values]} 在 {a[0][1]} 的 {a[0][0]} 均为 {values}"

def adjacent_review(data,folder,options):
    """Compare neighbouring evidence, without grading the scientific argument."""
    def strings(x):
        if isinstance(x,str):yield x
        elif isinstance(x,(list,tuple)):
            for v in x:yield from strings(v)
        elif isinstance(x,dict):
            for v in x.values():yield from strings(v)
        elif hasattr(x,'kind') and hasattr(x,'data'):yield from strings(x.data)
    lines=['# 正文连读','只读可见依据，检查旧判断留下的缺口与下一个动作。候选仅供复核。']
    prev=None
    flags=[]
    merge=[]
    problems=[]
    for field in (options.get('title'),(options.get('paper') or {}).get('summary') if isinstance(options.get('paper'),dict) else None):
        if isinstance(field,str) and re.search('[？?]',field):problems.append(field)
    for i,s in enumerate(data,1):
        phrases=[x for x in strings(s['parts']) if x.strip()]
        visible=[s['title'],s['claim'],*phrases]
        problems.extend(x for x in visible if re.search('[？?]',x) and '://' not in x)
        refs=[v for ref in s.get('outline',[]) for v in ref['evidence']]
        lines+=['',f"## 正文 {i}　{s['title']}",s['claim'],' / '.join(dict.fromkeys(refs or phrases))]
        if prev:
            overlap=shared_comparison(data[i-2],s)
            if overlap:
                merge.append(f'正文 {i-1}→{i}：'+overlap)
                lines.append(merge[-1])
            shared=sorted(set(phrases)&set(prev[0]),key=lambda x:(-len(x),x))
            repeated=any(k in prev[1] for k in ['compare','rows'] if any(p.kind==k for p in s['parts']))
            if shared or repeated or (len(refs)==1 and not s['series']):
                msg=f'{i-1}→{i} 尝试合并：'+('共同项 '+'、'.join(shared[:4]) if shared else '核实独立展开能增加的判断')
                flags.append(msg)
                lines.append(msg)
        prev=(phrases,{x.kind for x in s['parts']})
        for text in sentences(s.get('notes','')):
            if re.search('不足以|无法|不能|不代表|尚未|未说明|不等于|仍需|仅能|丢失|不保留|掩盖|归因|区分|因此|为此',text) and compact(text) not in compact(' '.join(visible)):
                lines.append('检查讲述中的转折是否需要上屏：'+text)
    Path(folder,'adjacent-review.md').write_text('\n\n'.join(lines),'utf8')
    if flags:print('相邻正文复核',*flags,sep='\n')
    if merge:
        raise ValueError('相邻小图整组读数重合，核对是否共用基准。'+ ' / '.join(merge)+
                         '。同基准优先合成一图，将输入条件列作类别，系列表示比较对象。若需分开，请用有独立证据的组合或真实同题系列，见 references/research.md。')
    if problems:raise ValueError('上屏改用陈述，讨论问题留在备注：'+' / '.join(problems[:4]))

def preview(data):
    def flatten(x):
        if isinstance(x,(tuple,list)):return ' '.join(map(flatten,x))
        if isinstance(x,dict):return flatten(list(x.values()))
        if hasattr(x,'kind') and hasattr(x,'data'):return flatten(x.data)
        return str(x) if isinstance(x,(str,int,float)) else ''
    result=[]
    for i,s in enumerate(data,1):
        hits=gaps(flatten([s['title'],s['claim'],s['parts']]),s['notes'])
        blocks=s['parts']
        if all(x.kind=='flow' for x in blocks):
            hits.append(dict(kind='方法缺展开',quote='只有节点与连接。检查一项输入如何具体变成输出。',action='将最难的一步改成 method 的具体操作和产出，或给原图补上变量关系。',unmatched=[]))
        if hits:result.append(dict(body=i,title=s['title'],candidates=hits))
    return result

def question(title):
    return bool(re.search(r'[？?]|(?:吗|呢|么)$|如何|能否|是否|为什么|怎样|为何|有何|哪些|怎么办|何以|到底怎么',title.strip().rstrip('。')))

def save(items,path):
    items=list(items)
    Path(path).write_text(json.dumps(items,ensure_ascii=False,indent=2),'utf8')
    for row in items:
        x=row['candidates'][0]
        print('待核正文',row.get('title',row.get('page')),x['kind'],x['quote'][:95])
    if items:print('对照图中文字和相邻页。只提升影响理解的内容，用它替换泛泛说明。详见',path)
if __name__=='__main__':
    import sys
    from pptx import Presentation
    save(audit(Presentation(sys.argv[1])),sys.argv[2])
