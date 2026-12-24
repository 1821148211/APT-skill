"""Build from checked relationships, with optional outline mapping and automatic placement."""
from dataclasses import dataclass
from pathlib import Path
from decimal import Decimal
import math, re, json, hashlib
from functools import lru_cache
from PIL import Image
from studio import Talk, Sketch, flow as draw_flow, open_heading, flow_link, bars, locate_region
from evidence_parts import _text_span
from research_layout import Panel, _insert, focus_stack
from materials import Paper
from content_probe import question

@dataclass
class Block:
    kind: str
    data: dict

def block(kind, args):
    return Block(kind,dict(args))

@dataclass(frozen=True)
class point:
    """放入读数格、方法说明、分题或图注。screen 是听众要看见的证据，detail 仅用于讲述。"""
    screen: str
    detail: str=''
    def __post_init__(self):
        if not isinstance(self.screen,str) or not self.screen.strip():raise ValueError('需要明确的上屏事实')

def _unpack_points(x,notes):
    if isinstance(x,point):
        if x.detail:notes.append(x.screen.rstrip('。')+'。'+x.detail)
        return x.screen
    if isinstance(x,Block):return Block(x.kind,_unpack_points(x.data,notes))
    if isinstance(x,dict):return {k:_unpack_points(v,notes) for k,v in x.items()}
    if isinstance(x,(list,tuple)):return type(x)(_unpack_points(v,notes) for v in x)
    return x

def paired_result(title,claim,source,conditions,before,after,metric,delta_unit,*,scope,notes='',digits=2,series=('调整前','调整后')):
    """同口径成对数值直接生成比较图和带单位的差值。scope 为随图可见的限定，可用 point。"""
    if not scope or len(before)!=len(after) or len(conditions)!=len(before):
        raise ValueError('逐条件配对，并注明比较范围')
    pairs=[(label,(u,v)) for label,u,v in zip(conditions,before,after)]
    return page(title,claim,source,compare(series,[(metric,delta_unit)],pairs,digits=digits,notes=[scope]),notes=notes)

def native(draw, facts, *, alternative=None, panels=(), edges=()):
    """Draw directly on the supplied page. facts are shared native evidence labels."""
    if not callable(draw) or alternative is not None and (not callable(alternative) or alternative is draw):
        raise ValueError('提供绘制函数，备选用另一种真实组织')
    if not isinstance(facts,dict) or not facts or not all(isinstance(v,(point,str)) for v in facts.values()):
        raise ValueError('facts 用字典传入须在图上查到的原生短句或读数')
    panels=tuple(Path(a) if isinstance(a,str) else a for a in panels)
    return block('native',locals())

def method(title,claim,source,steps,*,visual=None,notes='',fields=('输入','实际操作','产出')):
    """每行给出具体输入、动作和产出，说明可以用 point。visual 可为原图或流程。"""
    return page(title,claim,source,*([visual] if visual else []),rows(fields,steps),notes=notes)

def result(title,claim,source,contrasts,*,visual=None,notes='',fields=('比较对象','条件与参照','结果与边界')):
    """每行给出可比条件、直接观察和有边界的解释。保留反例，不强求数字。"""
    return page(title,claim,source,*([visual] if visual else []),rows(fields,contrasts),notes=notes)

def page(title,claim,source,*parts,notes='',series='',fixed=(),condition=''):
    if not parts or not all(isinstance(b,Block) for b in parts):raise ValueError('给出支撑主张的关系或证据')
    if not all(s.strip() for s in (title,claim,source)) or title==claim or question(title):
        raise ValueError('页眉、学术陈述与来源需明确，避免提纲式问句')
    if series and (not condition or len(set(fixed))<2):raise ValueError('对读组要有可见条件和共同读数')
    extra=[]
    parts=_unpack_points(parts,extra)
    notes='\n'.join(dict.fromkeys(v for v in [notes,*extra] if v))
    return dict(title=title,claim=claim,source=source,parts=parts,notes=notes,series=series,fixed=list(fixed),condition=condition)

def network(inputs,shared,outputs,*,features=()):
    """Each incoming or outgoing path: (input, transform, output[, widths])."""
    if not inputs or not outputs or any(len(a) not in (3,4) for a in [*inputs,*outputs]): raise ValueError('每路提供输入、动作、产出，可附层宽')
    return block('network',locals())

def flow(*columns,title=''):
    """Each column is one short operation or a list of parallel nodes."""
    if len(columns)<2 or any(not col for col in columns):raise ValueError('流程至少需要两个有依据的节点')
    return block('flow',locals())

def rows(fields,records,*,title=''):
    if not records or len(fields)<2 or any(len(r)!=len(fields) for r in records):raise ValueError('每项条件与其对应证据必须逐列齐全')
    return block('rows',locals())

def figures(*items,title=''):
    """(label, panel or path[, local reading[, xyxy locator]])."""
    if not items or any(len(i) not in (2,3,4) for i in items):raise ValueError('每图需对应标题，可附读数和原图框选范围')
    items=tuple((i[0],Path(i[1]) if isinstance(i[1],str) else i[1],*i[2:]) for i in items)
    return block('figures',locals())

def focus(original,*regions):
    if isinstance(original,str):original=Path(original)
    return block('focus',locals())

def compare(models,metrics,records,*,digits=2,notes=()):
    """metrics: [(metric incl. unit, delta unit)...]. records: [(id,(a,b),...),...]."""
    if len(models)!=2 or not records or not metrics or any(len(r)!=1+len(metrics) or any(len(v)!=2 for v in r[1:]) for r in records):
        raise ValueError('逐对象提供每个指标的基线和目标值')
    if len({r[0] for r in records})!=len(records) or any(len(m)!=2 for m in metrics):raise ValueError('核对对象唯一性和量纲')
    if len(set(models))!=2 or not isinstance(digits,int) or not 0<=digits<=8:raise ValueError('核实系列名和小数位')
    return block('compare',locals())

@lru_cache(maxsize=2048)
def _width(t):
    return _text_span(str(t),20,True)

def _cells(box,weights,vertical=False,gap=14):
    x,y,w,h=box
    size=(h if vertical else w)-gap*(len(weights)-1)
    if size<=0:raise ValueError('空间不足')
    for weight in weights:
        z=size*weight/sum(weights)
        yield (x,y,w,z) if vertical else (x,y,z,h)
        if vertical:y+=z+gap
        else:x+=z+gap

def _role(s):
    return 'dark_capsule' if _width(s)<=119 and not re.search('[。！？；，,;!?]',s) else 'dark_label'

def _tag(p,text,box,role):
    x,y,w,h=box
    if _width(text)>w-(36 if role in ('dark_capsule','pale_label') else 6):raise ValueError(f'题签过长 {text}，缩短名词或拆页')
    return p.text(role,text,x,y+(h-36)/2,w,36,center=True)

def _body(p,s,b,red=''):
    x,y,w,h=b
    if isinstance(s,(float,int)):s=str(s)
    n=sum(max(1,math.ceil(_text_span(t,18)/(w-17))) for t in s.splitlines())
    ht=8+25*n
    if ht>h+5:raise ValueError(f'说明需约 {ht} pt，可用 {h:.0f} pt，精简或拆页：{s}')
    return p.text('short_body',s,x,y+(h-ht)/2,w,center=True,highlight=red or ())

def _ratio(a):
    if isinstance(a,Panel):return a.pixels[0]/a.pixels[1]
    with Image.open(a) as im:return im.width/im.height

def _gallery(p,box,items,alt):
    # Search grid dimensions by fitted area, including captions and unequal aspect ratios.
    x,y,w,h=box
    if alt:
        # Index and caption each close reading alongside its image, instead of an image grid.
        for n,(it,slot) in enumerate(zip(items,_cells(box,[1]*len(items),True,8)),1):
            u,v,z,t=slot
            image_width=min(z*.4,t*_ratio(it[1]))
            pic=_insert(p,it[1],(u,v,image_width,t))
            if len(it)>3:locate_region(p,pic,it[3])
            left=u+image_width+16
            p.text('dark_label',str(n),left,v+t/2-18,36,36,oval=True)
            tw=_width(it[0])+24
            _tag(p,it[0],(left+48,v,tw,t),'pale_long_label')
            _body(p,it[2],(left+tw+60,v,z-image_width-tw-76,t))
        return
    choices=[]
    for cols in range(1,len(items)+1):
        n=math.ceil(len(items)/cols)
        cap=38 if any(len(i)>2 and i[2] for i in items) else 0
        hh=(h-12*(n-1))/n
        if hh<106+cap:continue
        boxes=[]; score=0
        for r,row in enumerate(_cells(box,[1]*n,True,12)):
            subset=items[r*cols:(r+1)*cols]
            ratios=[_ratio(i[1]) for i in subset]
            for b,a,it in zip(_cells(row,[q**.55 for q in ratios]),ratios,subset):
                width=b[2]
                if width<_width(it[0])+12 or (len(it)>2 and _text_span(it[2],18)>width-18):break
                used=min(hh-44-cap,width/a)
                score+=used*used*a
                boxes.append((b,cap))
        if len(boxes)==len(items):choices.append((score,boxes))
    if not choices:raise ValueError('证据组过密，缩短分题、分行或拆页')
    choices.sort(reverse=True)
    for it,((x,y,w,h),cap) in zip(items,choices[0][1]):
        _tag(p,it[0],(x,y,w,36),'pale_long_label')
        pic=_insert(p,it[1],(x,y+42,w,h-44-cap))
        if len(it)>3:locate_region(p,pic,it[3])
        if len(it)>2 and it[2]:
            note=_body(p,it[2],(x,y+h-cap,w,cap))
            p.plan.setdefault('evidence_pairs',[]).append([pic.shape_id,note.shape_id])

def _records(p,box,fields,records,alt):
    if alt:
        x,y,w,h=box
        values=[list(col) for col in zip(fields,*records)]
        weights=[max(74,max(map(_width,c))**.75*4) for c in zip(*values)]
        p.table(values,x,y,[w*q/sum(weights) for q in weights],h)
        return
    x,y,w,h=box
    need=[max(_width(v) for v in col)+ (42 if i==0 else 20) for i,col in enumerate(zip(fields,*records))]
    floor=[max(_width(v)+16,need[i] if i==0 else min(120,need[i])) for i,v in enumerate(fields)]
    space=w-14*(len(fields)-1)-sum(floor)
    if space<0:raise ValueError('并列维度过多，合并同类项或拆页')
    weights=[max(0,n-f) for n,f in zip(need,floor)]
    widths=[f+space*(a/sum(weights) if sum(weights) else 1/len(fields)) for f,a in zip(floor,weights)]
    for j,((u,v,z,t),field) in enumerate(zip(_cells((x,y,w,36),widths),fields)):
        _tag(p,field,(u,v,z,t),'dark_label' if j==0 else 'pale_long_label')
    for i,(b,row) in enumerate(zip(_cells((x,y+42,w,h-42),[1]*len(records),True,6),records)):
        if b[3]<36:raise ValueError('行数过多')
        for j,(s,slot) in enumerate(zip(row,_cells(b,widths))):
            if j==0:_tag(p,s,slot,'pale_label')
            else:_body(p,s,slot)

def _layers(p,box,widths,name):
    """Schematic section through successive dense layers. Labels give exact widths."""
    if any(type(z)!=int or z<1 for z in widths):raise ValueError('层宽应为正整数')
    sketch=Sketch(128,55)
    counts=[max(1,min(z,round(2+3*z/max(widths)))) for z in widths]
    cols=[[(8+i*112/max(1,len(widths)-1),27.5+10*(j-(c-1)/2)) for j in range(c)] for i,c in enumerate(counts)]
    for i,(a,b) in enumerate(zip(cols,cols[1:])):
        for j,s in enumerate(a):
            for k,t in enumerate(b):sketch.line(f'e{i}-{j}-{k}',*s,*t,stroke='divider',weight=.9)
    for i,col in enumerate(cols):
        for j,q in enumerate(col):sketch.dot(f'n{i}-{j}',*q,3.6,fill='blue' if i else 'white',stroke='blue')
    sketch.draw(p,box,name)

def _path(p,b,rec):
    x,y,w,h=b
    left,stage,right,*extra=rec
    caption=extra.pop() if extra and isinstance(extra[-1],str) else ''
    layers=extra
    titles=[left,stage,right]
    roles=['pale_label',_role(stage),'pale_long_label']
    mins=[_width(t)+(40 if role in ['pale_label','dark_capsule'] else 16) for t,role in zip(titles,roles)]
    if layers:mins[1]=max(mins[1],_width('–'.join(map(str,layers[0])))+19)
    slack=w-sum(mins)-48
    if slack<0:raise ValueError('缩短路径名词或减少并列项：'+str(titles))
    slots=list(_cells(b,[m+slack/3 for m in mins],False,24))
    # Put associated layer geometry immediately adjacent to the transform.
    yy=y+(h-36)/2
    if caption:
        yy=y+max(4,(h-118)/2)
        _body(p,caption,(x,yy+42,w,min(75,y+h-yy-42)))
    if layers:
        if h<116:raise ValueError('含层宽的路径需要更高空间')
        yy=y+max(1,(h-124)/2)
        u,_,z,_=slots[1]
        _layers(p,(u,yy+40,z,48),layers[0],stage+' · 隐层示意')
        _body(p,'–'.join(map(str,layers[0])),(u,yy+89,z,32))
    nodes=[_tag(p,t,(slot[0],yy,slot[2],36),role) for t,slot,role in zip(titles,slots,roles)]
    for a,b in zip(nodes,nodes[1:]):flow_link(p,a,b)
    return nodes

def _network(p,box,inputs,shared,outputs,features,alt):
    x,y,w,h=box
    if not alt:
        mid=max(_width(shared)+24,135,*( [_width(s)+48 for s in features] or [0]))
        minwidth=lambda rows:max(sum(_width(t) for t in row[:3])+144+max(0,125-_width(row[1])-40 if len(row)==4 and not isinstance(row[3],str) else 0) for row in rows)
        need=[minwidth(inputs),minwidth(outputs)]
        side=w-mid-64
        if side<sum(need):raise ValueError('并联路径过宽，精简各节点或用纵向共享带')
        a,b=_cells(box,[z+(side-sum(need))/2 for z in need],gap=mid+64)
        u=a[0]+a[2]+32
        p.frame(u,y,mid,h)
        head=_tag(p,shared,(u,y+(h-36)/2,mid,36),'dark_label')
        for j,s in enumerate(features):
            half=math.ceil(len(features)/2)
            i=j-half if j<half else j-half+1
            _tag(p,s,(u+5,y+h/2-18+i*min(62,(h-48)/2/half),mid-10,36),'pale_label')
        for isout,area,paths in [(False,a,inputs),(True,b,outputs)]:
            for rect,rec in zip(_cells(area,[1]*len(paths),True),paths):
                nodes=_path(p,rect,rec)
                first,last=(head,nodes[0]) if isout else (nodes[-1],head)
                flow_link(p,first,last,bend_x=(first.left.pt+first.width.pt+last.left.pt)/2)
    else:
        top,bottom=_cells(box,[max(1,len(inputs)/2),max(1,len(outputs)/2)],True,112)
        ymid=top[1]+top[3]+56
        # Join and split on a common native bus. Incoming paths terminate at the right,
        # outgoing paths start on the left. Dense-layer sketches stay clear of the vertical ports.
        unit=max(_width(shared)+32,w*.24)
        root=_tag(p,shared,(x+(w-unit)/2,ymid-18,unit,36),'dark_label')
        if features:
            half=math.ceil(len(features)/2)
            for left,seq in [(True,features[:half]),(False,features[half:])]:
                if not seq:continue
                span=(w-unit)/2-14
                for s,r in zip(seq,_cells((x if left else x+w-span,ymid-18,span,36),[1]*len(seq))):
                    _tag(p,s,r,'pale_label')
        for isout,area,seq in [(False,top,inputs),(True,bottom,outputs)]:
            for r,rec in zip(_cells(area,[1]*len(seq),gap=26),seq):
                nodes=_path(p,r,rec)
                first,last=(root,nodes[0]) if isout else (nodes[-1],root)
                flow_link(p,first,last,exit='bottom',entry='top',bend_y=ymid+(33 if isout else -33))

def _compare(p,box,models,metrics,records,digits,notes,alt):
    names=[r[0] for r in records]
    x,y,w,h=box
    nh=46*len(notes)
    main=h-nh
    if main<177:raise ValueError('图表区过矮，减少附注或拆页')
    for j,((title,unit),(u,v,z,t)) in enumerate(zip(metrics,_cells((x,y,w,main),[1]*len(metrics))),1):
        series=[(s,[r[j][i] for r in records]) for i,s in enumerate(models)]
        delta=[Decimal(str(b))-Decimal(str(a)) for a,b in (r[j] for r in records)]
        _tag(p,title,(u,v,z,36),'dark_label')
        if alt:
            vals=[[r[0],*[f'{a:.{digits}f}' for a in r[j]],f'{d:+.{digits}f}'] for r,d in zip(records,delta)]
            p.table([['对象',*models,'差值']]+vals,u,v+44,[z*.28,z*.24,z*.22,z*.26],t-48)
        else:
            vals=[v for _,seq in series for v in seq]
            high=max(0,max(vals)); low=min(0,min(vals))
            step=10**math.floor(math.log10((high-low or 1)/4))
            step*=next(m for m in (1,2,2.5,5,10) if step*m>=(high-low)/4)
            upper=max(1,math.ceil(high*1.13/step))*step
            lower=math.floor(low*1.13/step)*step
            bars(p,(u,v+40,z,t-86),names,series,upper=upper,lower=lower,step=step,fmt='0'+('.'+'0'*digits if digits else ''))
            i=max(range(len(names)),key=lambda i:abs(delta[i]))
            if min(delta)<0<max(delta):
                print(title,'差值方向不一致，须查例外',dict(zip(names,map(str,delta))))
                i=min(range(len(names)),key=lambda k:delta[k]) if sum(delta)>0 else max(range(len(names)),key=lambda k:delta[k])
            text=f'{names[i]}  {delta[i]:+.{digits}f} {unit}'
            _body(p,models[1]+' − '+models[0]+'    '+text,(u,v+t-42,z,42),text)
    for i,note in enumerate(notes):
        _body(p,note,(x,y+main+46*i,w,46))

def _height(b):
    d=b.data
    if b.kind=='flow':
        return 38+max(0,max(len(a) if not isinstance(a,str) else 1 for a in d['columns'])-1)*54+47*bool(d['title'])
    if b.kind=='rows':return 44+len(d['records'])*43+47*bool(d['title'])
    if b.kind=='compare':return 239+46*len(d['notes'])
    return 228+47*bool(d.get('title'))

def _draw(p,b,box,alt=False):
    d=b.data.copy()
    title=d.pop('title','')
    if title:box=open_heading(p,box,title)
    if b.kind=='native':
        import copy
        fn=d['alternative'] if alt else d['draw']
        start=len(p.spec['objects'])
        result=fn(p,box,copy.deepcopy(d['facts']))
        if getattr(p,'check_purpose',False):
            from studio import check_purposes
            check_purposes(p,start)
        return result
    if b.kind=='flow':
        cols=d['columns']
        if alt:
            # Read one complete path per row. Repeat shared nodes only where they truly fan out.
            count=max(len(c) if not isinstance(c,str) else 1 for c in cols)
            if count<2 or any(not isinstance(c,str) and len(c) not in (1,count) for c in cols):
                raise ValueError('只有串联或多级异构分支，换一项真正可对照的关键材料')
            for i,row in enumerate(_cells(box,[1]*count,True,12)):
                p.frame(*row)
                x,y,w,h=row
                nodes=[c if isinstance(c,str) else c[i%len(c)] for c in cols]
                draw_flow(p,(x+10,y,w-20,h),[('stage' if isinstance(c,str) and _role(t)=='dark_capsule' else 'subtopic',[t]) for c,t in zip(cols,nodes)],gap=38)
        else:
            draw_flow(p,box,[('stage' if _role(col)=='dark_capsule' else 'subtopic',[col]) if isinstance(col,str)
                     else ('condition' if i==0 else 'subtopic',col) for i,col in enumerate(cols)],gap=38)
    elif b.kind=='focus':
        focus_stack(p,box,d['original'],d['regions'],folder=Path(getattr(d['original'],'path',d['original'])).parent/'closeups')
    else:
        dict(rows=_records,network=_network,figures=_gallery,compare=_compare)[b.kind](p,box,alt=alt,**d)

def _compose(p,parts,variant):
    box=p.area()
    heights=[_height(b) for b in parts]
    if len(parts)==2 and {b.kind for b in parts}=={'figures','rows'}:
        # Long-form portrait evidence works better beside its conditions than above them.
        f=next(b for b in parts if b.kind=='figures')
        r=next(b for b in parts if b.kind=='rows')
        items=f.data['items']
        if len(items)==1 and _ratio(items[0][1])<=1.12 and len(r.data['fields'])<=3:
            share=min(.43,max(.29,_ratio(items[0][1])*.4))
            weights=[share if b is f else 1-share for b in parts]
            for i,(b,region) in enumerate(zip(parts,_cells(box,weights,gap=22))):
                _draw(p,b,region,variant==i)
            return
    if len(parts)>1 and sum(heights)+14*(len(parts)-1)>box[3]:
        # Allocate a shared stack first for full-width comparisons and graphs.
        fixed=sum(v for v,b in zip(heights,parts) if b.kind in ('flow','rows','compare'))
        flex=sum(v for v,b in zip(heights,parts) if b.kind not in ('flow','rows','compare'))
        free=box[3]-14*(len(parts)-1)-fixed
        if flex and free>0:
            heights=[v if b.kind in ('flow','rows','compare') else v*free/flex for v,b in zip(heights,parts)]
    for i,(b,r) in enumerate(zip(parts,_cells(box,heights,True))):
        _draw(p,b,r,variant==i)

def _source(a):
    if callable(a):return 'renderer'
    if isinstance(a,Panel):return [a.source_digest,a.page,a.bounds,a.digest,a.note]
    if isinstance(a,Path):return hashlib.sha256(a.read_bytes()).hexdigest()
    if isinstance(a,Block):return [a.kind,a.data]
    raise TypeError(type(a))

def _rank(data):
    candidates=[]
    for i,s in enumerate(data):
        for j,b in enumerate(s['parts']):
            d=b.data
            score=0
            if b.kind=='native' and d['alternative']:score=20
            elif b.kind=='network':score=10+len(d['inputs'])+len(d['outputs'])
            elif b.kind=='compare':score=5+len(d['metrics'])+min(4,len(d['records']))
            # A transposed table is not an independent evidence design.
            elif b.kind=='figures' and len(s['parts'])==1 and 2<=len(d['items'])<=4 and all(len(a)>2 and a[2] for a in d['items']):score=3+len(d['items'])
            elif b.kind=='flow' and len(s['parts'])==1 and any(not isinstance(c,str) and len(c)>1 for c in d['columns']):score=5+len(d['columns'])
            if score:candidates.append((score,i,j))
    return sorted(candidates,reverse=True)

def _render(data,path,options,changes,priority=None,trial=False):
    from relation_check import capture,expected
    library=Path(__file__).resolve().parents[2]/'engineering-academic-ppt-style/assets/bit-research-slide-library.pptx'
    if library.is_file() and not options.get('portable'):options.setdefault('library',library)
    deck=Talk(**options)
    for i,s in enumerate(data):
        p=deck.body(s['title'],s['claim'],None,s['source'],s['notes'])
        require=expected(s['parts'],changes.get(i))
        if s.get("outline"):
            require["outline"]=s["outline"]
            require["guide_source"]=s.get('guide_source')
            p.check_purpose=True
        try:_compose(p,s['parts'],changes.get(i))
        except ValueError as e:raise ValueError(s['title']+'：'+str(e)) from e
        if any(b.kind=='native' for b in s['parts']):
            require['regions']=len(p.plan.get('region_links',[]))
            require['native_zooms']=len(p.plan.get('zoom_pairs',[]))-len(p.plan.get('focus_rows',[]))
        if trial:require["trial"]=True
        if s.get('outline'):require['purposes']=p.plan.get('purposes',{})
        key=json.dumps(s,default=_source,sort_keys=True,ensure_ascii=False)
        fact=hashlib.sha256(key.encode()).hexdigest()
        p.plan['research']=capture(p.slide,s,fact,i==priority,require)
    if any(s.get('outline') for s in data):
        from deck_review import composition_watch
        for issue,ids in composition_watch(deck.p).items():
            print('实图复核',','.join(ids),issue)
    return deck.save(path)

def build(data,path,*,pair=False,choice='A',key=None,**options):
    """pair=True makes two candidate slides only. key is 1-based within body."""
    data=list(data)
    if not data or choice not in ('A','B'):raise ValueError('需正文与 A/B 选择')
    if (options.get('title') or options.get('paper') or len(data)>=5) and not all(s.get('guide_source') for s in data):
        raise ValueError('完整新稿请按 SKILL.md 通读后调用 produce，并传入 outline 和 links。单页试排请只传试排页。')
    ranked=_rank(data)
    if key is not None:
        ranked=[row for row in ranked if row[1]==key-1]
        if not ranked:raise ValueError('关键页没有可比较的第二种组织，按同一事实设计不同分组')
    _,i,j=ranked[0] if ranked else (0,None,None)
    if pair:
        if i is None:raise ValueError('不能凭空生成第二种读法，改用原生组合接口同题试排')
        print('选取正文',i+1,data[i]['title'])
        return _render([data[i]]*2,path,{k:v for k,v in options.items() if k in ('library','portable')},{1:j},trial=True)
    return _render(data,path,options,{i:j} if choice=='B' else {},i)

def select(draft,pair,choice,tradeoff):
    """Bind a real pair report to a rendered draft after inspecting the two slides."""
    draft=Path(draft)
    r=json.loads(draft.read_text('utf8'))
    target=next(n for n,row in r['pages'].items() if row.get('priority'))
    r.update(key_page=int(target),pair_report=str(Path(pair).resolve()),pair_pages=[1,2],choice=choice,tradeoff=tradeoff)
    draft.write_text(json.dumps(r,ensure_ascii=False,indent=2),'utf8')


def bind_outline(data,outline,links,folder):
    """Map chapter bullets to native evidence. Keep headings separate from slide titles."""
    topics=[]
    chapter=None
    for raw in Path(outline).read_text('utf-8-sig').splitlines():
        line=raw.strip()
        if not line or line.startswith('# '):continue
        if line.startswith('## ') and line[3:].strip():
            chapter=line[3:].strip()
        elif chapter and line.startswith('- ') and line[2:].strip():
            topics.append((chapter,line[2:].strip()))
        else:raise ValueError('提纲用 ## 章节 和 - 要点，其他说明保存在工作笔记：'+line)
    if not topics or not isinstance(links,(list,tuple)) or len(data)!=len(links):
        raise ValueError('提纲不能为空，每张正文按顺序给出要点与证据对应')
    seen=set()
    mapped=[]
    trace=[]
    for n,(s,group) in enumerate(zip(data,links),1):
        if not isinstance(group,dict) or not group:raise ValueError(f'正文{n}没有对应提纲')
        refs=[]
        for k,v in group.items():
            if type(k)!=int or not 1<=k<=len(topics):raise ValueError(f'提纲序号无效 {k}')
            chapter,topic=topics[k-1]
            excerpts=[v] if isinstance(v,str) else v
            if not isinstance(excerpts,(list,tuple)) or not excerpts:raise ValueError('需要可见证据')
            for text in excerpts:
                if not isinstance(text,str) or not text.strip() or text.strip() in (chapter,topic,s['title'],s['source'],s['claim']):
                    raise ValueError(f'正文{n}须指向支撑事实，不能只复述标题或提纲')
            seen.add(k)
            refs.append(dict(index=k,chapter=chapter,topic=topic,evidence=list(excerpts)))
        mapped.append(dict(s,outline=refs))
        trace.append(dict(body=n,title=s['title'],claim=s['claim'],source=s['source'],outline=refs))
    missing=[topic for k,(_,topic) in enumerate(topics,1) if k not in seen]
    if missing:raise ValueError('提纲未落实：'+'、'.join(missing))
    Path(folder,'outline-review.json').write_text(json.dumps(trace,ensure_ascii=False,indent=2),'utf8')
    return mapped

def produce(data,folder,*,outline=None,links=None,choice=None,reason='',key=None,engine='wps',**options):
    """First call renders pair, second renders selected draft. Proof alone exports."""
    from proof import proof
    folder=Path(folder)
    folder.mkdir(parents=True,exist_ok=True)
    from content_probe import preview,save
    data=list(data)
    if len(data)>=5 or outline is not None or links is not None or options.get('paper') or options.get('title'):
        if outline is None or links is None:
            raise ValueError('整稿需传 outline 和 links，见 references/research.md 提纲与正文对应')
        from study import require
        source=require(Path(outline).resolve().parent)
        data=bind_outline(data,outline,links,folder)
        for item in data:item['guide_source']=source
    from content_probe import adjacent_review
    adjacent_review(data,folder,options)
    save(preview(data),folder/'before-layout.json')
    series={s['series'] for s in data}
    trial=len(data)>=5 and not (len(series)==1 and all(series))
    if trial and not choice:
        path=build(data,folder/'pair.pptx',pair=True,key=key,**options)
        from deck_review import visual_errors
        issues=visual_errors(path,{},pair=True)
        if issues:raise ValueError(issues)
        report=proof(path,folder/'ab',engine,engine=='wps')
        if engine=='office':
            from shutil import copy2
            for source in (path,path.with_suffix('.layout.json')):copy2(source,folder/'ab'/source.name)
        if report['delivery']['errors']:raise ValueError(report['delivery']['errors'])
        print('同尺寸查看 ab 的两页实图，按科学关系与查证效率选稿，再传 choice 和 reason。')
        return report
    if trial and (not reason.strip() or not (folder/'ab/report.json').is_file()):
        raise ValueError('先实排两案并比较，再给出取舍。')
    path=build(data,folder/'draft.pptx',choice=choice or 'A',key=key,**options)
    review=None
    if trial:
        from deck_review import check
        from proof import layout_for
        review=folder/'choice.json'
        plan,_=check(path,plans=layout_for(path,[]))
        review.write_text(json.dumps(plan,ensure_ascii=False),'utf8')
        select(review,folder/'ab/report.json',choice,reason)
    return proof(path,folder/'qa',engine,engine=='wps',review)

