"""Build from checked relationships, with optional outline mapping and automatic placement."""
from dataclasses import dataclass
from pathlib import Path
from decimal import Decimal
import math, re, json, hashlib
from functools import lru_cache
from contextlib import contextmanager
from textbox_geometry import wps_batch
from PIL import Image
from studio import Talk, Sketch, flow as draw_flow, open_heading, flow_link, bars, locate_region
from evidence_parts import _text_span
from research_layout import Panel, _insert, focus_stack
from materials import Paper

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

def paired_result(title,claim,source,conditions,before,after,metric,delta_unit,*,scope=None,notes='',digits=2,series=('调整前','调整后'),focus=None):
    """定义相同的成对数据直接生成比较图和带单位的差值。scope 仅在图上还缺必要条件时使用，可用 point。"""
    if not conditions or len(before)!=len(after) or len(conditions)!=len(before):
        raise ValueError('核实条件与读数逐项配对')
    pairs=[(label,(u,v)) for label,u,v in zip(conditions,before,after)]
    return page(title,claim,source,compare(series,[(metric,delta_unit)],pairs,digits=digits,focus=focus,notes=[scope] if scope else []),notes=notes)

def native(draw, facts, *, alternative=None, panels=(), edges=(), conclusion=""):
    """Draw directly on the supplied page. facts are shared native evidence labels."""
    if not callable(draw) or alternative is not None and (not callable(alternative) or alternative is draw):
        raise ValueError('提供绘制函数，备选用另一种真实组织')
    panels=tuple(Path(a) if isinstance(a,str) else a for a in panels)
    if not isinstance(facts,dict) or not all(isinstance(v,(point,str)) for v in facts.values()):
        raise ValueError('facts 按名称给出需要回读的文字或数值')
    if not facts and not panels:raise ValueError('请提供用于回读的正文或原图')
    if conclusion:
        if not isinstance(conclusion,str) or '_joint' in facts:raise ValueError('页末结论传整句，_joint 是保留键')
        facts={**facts,'_joint':conclusion}
    return block('native',locals())

@dataclass(frozen=True)
class group:
    """One independent region. main can be a source Panel, a path, or a native drawing."""
    title: str
    main: object
    note: str = ''
    weight: float | None = None
    focus: tuple = ()
    readings: tuple = ()
    caption: str = ''
    region: tuple = ()


def spread(*groups, shared='', conclusion='', role='section', style=None, gap=18, chain=False):
    """独立证据组用 section，组内分题用 subtopic，短阶段用 stage，局部条件用 condition。chain 仅连接分区，输入、操作与输出用 flow 或 native 直接绘制。"""
    from evidence_parts import readings
    from studio import evidence_tab, labels, _fit_columns, _aspect
    if not groups or any(not isinstance(g,group) or not g.title.strip() or
                         (g.weight is not None and (not math.isfinite(g.weight) or g.weight<=0)) for g in groups):
        raise ValueError('各证据区需要题名，指定的宽度权重应为正')
    if style is None:style='panel' if role=='section' else 'band'
    if role not in ('section','subtopic','stage','condition') or gap<0 or style not in ('panel','tab','band','open'):
        raise ValueError('请核对分组层级、样式与间隔')
    if style=='tab' and role!='section':raise ValueError('贴框短主签用 section，子组可用 band 或 panel')
    facts={}; pictures=[]; edges=[]
    if shared:facts['shared']=shared
    if conclusion:facts['conclusion']=conclusion
    for i,g in enumerate(groups):
        if isinstance(g.main,Block):
            if g.region:raise ValueError('多物件区在自绘函数里对具体图调用 locate_region')
            if g.main.kind!='native' or 'trajectory' in g.main.data:raise ValueError('自绘分区请传 native，或直接给图。trajectory 按整页使用以保留图表回读')
            d=g.main.data
            if d.get('conclusion'):
                raise ValueError('页末结论放在整页层')
            pictures.extend(d['panels'])
            edges.extend(d['edges'])
            for j,val in enumerate(d['facts'].values()):facts[f'{i}/main/{j}']=val
        else:pictures.append(g.main)
        for name in ('note','caption'):
            if getattr(g,name):facts[f'{i}/{name}']=getattr(g,name)
        for j,(k,v) in enumerate(g.readings):
            facts[f'{i}/{j}/key']=k
            facts[f'{i}/{j}/value']=v
    def draw(p,box,f):
        x,y,w,h=box
        if shared:
            if _width(f['shared'],18,False)>w-44:raise ValueError('共同条件需一行，分组特有条件移入组内')
            p.text('independent_condition',f['shared'],x,y,w)
            y+=42;h-=42
        space=max(54,gap) if chain else gap
        weights=[g.weight or 1 for g in groups]
        if len(groups)>1 and all(g.weight is None and not isinstance(g.main,Block) for g in groups):
            # Match image heights where possible. Reserve space for actual titles and readings.
            mins=[]
            for i,g in enumerate(groups):
                title=_width(g.title)
                need=max(114,title+56) if style=='tab' else title+(36 if role in ('stage','condition') else 15)
                inset=16 if style in ('tab','panel') else 0
                if g.caption:need=max(need,_width(f[f'{i}/caption'])+15+inset)
                if g.readings:
                    count=len(g.readings)
                    cell=max(max(_width(f[f'{i}/{j}/key'])+32,_width(f[f'{i}/{j}/value'],24)+15,49)
                             for j in range(count))
                    need=max(need,cell*count+10*(count-1)+inset)
                mins.append(max(45+inset,need)+1)
            weights=_fit_columns(w-space*(len(groups)-1),[_aspect(g.main) for g in groups],mins)
        cells=_cells((x,y,w,h),weights,gap=space)
        for i,(g,(a,b,c,d)) in enumerate(zip(groups,cells)):
            if _width(g.title)>c-15:raise ValueError('加宽组题或缩短文字：'+g.title)
            frame=label=None
            if chain and i:p.arrow(a-space/2-17,b+d/2-15.5,34,31)
            if style=='tab':
                frame=p.frame(a,b+19,c,d-19)
                label=evidence_tab(p,g.title,a,b,c)
            elif style=='open':p.text('group',g.title,a,b,c,center=True)
            else:
                if style=='panel':frame=p.frame(a,b,c,d)
                label,=labels(p,[(a,b,c)],[g.title],role=role)
                if frame is not None and role in ('section','subtopic'):
                    p.plan.setdefault('section_frames',[]).append([frame.shape_id,label.shape_id])
            pad=8 if frame is not None else 0
            a+=pad;c-=pad*2
            bottom=b+d-pad
            top=b+(40 if label is None else 47 if style=='tab' else label.height.pt+8)
            if g.readings:
                bottom-=90
                readings(p,[(f[f'{i}/{j}/key'],f[f'{i}/{j}/value']) for j in range(len(g.readings))],
                         a,bottom,c,pale=False,framed=True)
                bottom-=6
            if g.note:
                note=f[f'{i}/note']
                net=c-14.4-(22.5 if label is not None else 0)
                lines=sum(max(1,math.ceil(_width(t,18,False)/max(net,1))) for t in note.splitlines())
                bottom-=8+33*lines
                text=p.text('body',note,a,bottom,c,parent=label,
                            highlight=[g.focus] if isinstance(g.focus,str) else g.focus)
                if frame is not None and not g.readings:p.bottom(frame,text)
                bottom-=5
            if g.caption:
                bottom-=33
                p.text('figure_title',f[f'{i}/caption'],a,bottom,c,center=True)
                bottom-=5
            if bottom<=top or c<45:raise ValueError('请给「'+g.title+'」主证据留出空间')
            slot=(a,top,c,bottom-top)
            if isinstance(g.main,Block):
                g.main.data['draw'](p,slot,{k:f[f'{i}/main/{j}'] for j,k in enumerate(g.main.data['facts'])})
            else:
                pic=_insert(p,g.main,slot)
                if g.region:
                    from studio import locate_region
                    locate_region(p,pic,g.region)
    part=native(draw,facts,panels=pictures,edges=edges)
    part.data['conclusion']=conclusion
    part.data['regions']=[(g.title,g.weight,g.focus,g.region) for g in groups]
    part.data['composition']=(style,gap,chain,role)
    return part


def _from_plan(topics,designs):
    """Bind the page order to the outline, leaving visible wording to the author."""
    from collections import Counter
    if not topics.plan:raise ValueError('按主题制作需要逐页大纲')
    names=Counter(a['subject'] for a in topics.plan)
    pages=[];links=[];unused=set(designs)
    for n,a in enumerate(topics.plan,1):
        subject=a['subject']
        key=subject if names[subject]==1 else (n,subject)
        if key not in designs:raise ValueError(f'未给出「{key}」的构图：'+a['relation'])
        unused.remove(key)
        item=designs[key]
        evidence=None
        if isinstance(item,tuple) and len(item)==2:
            item,evidence=item
        if isinstance(item,Block):
            item=page(subject,a['content'],a['material'],item)
        if not isinstance(item,dict) or not item.get('parts'):
            raise ValueError(f'「{key}」请给出构图或 page')
        if evidence is None:
            evidence=[v.screen if isinstance(v,point) else v for b in item['parts']
                      if b.kind=='native' for v in b.data['facts'].values()]
        pages.append(item)
        links.append(evidence)
    if unused:raise ValueError('提纲中找不到这些主题：'+str(unused))
    return pages,links





def _illustrated(draw, facts, panels, settings, alternative=None):
    """Bind image order, reading positions and emphasis to the same trial facts."""
    from functools import partial
    from copy import deepcopy
    args=dict(panels=tuple(Path(a) if isinstance(a,str) else a for a in panels),
              settings=deepcopy(settings))
    b=native(partial(draw,**args),facts,panels=args['panels'],
             alternative=partial(alternative,**args) if alternative else None)
    b.data['illustration']=args['settings']
    return b


def guide(picture,*sentences,focus=(),region=None,zoom=False):
    """整图共用解释。多处对应按图序拆分或用 row_readings 对齐。focus 只强调文字，图上定位用 region=(左,上,右,下) 比例，zoom=True 另配放大图。"""
    from research_layout import draw_guide
    if not 1<=len(sentences)<=3:raise ValueError('主图配一至三句图上可核对的说明')
    if type(zoom) is not bool:raise ValueError('局部放大传 zoom=True，选区传 region')
    if zoom:
        from research_layout import guide_detail,draw_detail
        return _illustrated(draw_detail,dict(enumerate(sentences)),[picture,guide_detail(picture,region)],
                            dict(focus=[focus] if isinstance(focus,str) else list(focus),region=tuple(region),zoom=True))
    return _illustrated(draw_guide,dict(enumerate(sentences)),[picture],
                        dict(focus=[focus] if isinstance(focus,str) else list(focus),region=region))


def studies(*items,shared='',focus=()):
    """Two or three independent (title, picture, finding) groups under one condition."""
    from research_layout import draw_studies
    if not 2<=len(items)<=3 or any(len(i)!=3 for i in items):
        raise ValueError('并读两至三项，每项给出组题、原图、独立发现')
    facts={'shared':shared} if shared else {}
    for i,(title,art,finding) in enumerate(items):
        facts[f't{i}']=title
        facts[f'f{i}']=finding
    return _illustrated(draw_studies,facts,[i[1] for i in items],
                        dict(focus=[focus] if isinstance(focus,str) else list(focus)))


def row_readings(picture,fields,rows,*,centers,region=None,focus=()):
    """Read down the actual image rows, or compare the same cases in a native table."""
    from research_layout import draw_aligned,draw_lookup,check_centers
    fields=tuple(fields)
    rows=tuple(tuple(row) for row in rows)
    centers=tuple(centers)
    focus=(focus,) if isinstance(focus,str) else tuple(focus)
    check_centers(centers)
    if (len(centers)!=len(rows) or len(fields)!=2 or any(len(row)!=2 for row in rows)
            or any(not isinstance(v,str) or not v.strip() or v!=v.strip() or len(v.splitlines())!=1
                   for row in (fields,*rows) for v in row)
            or len({row[0] for row in rows})!=len(rows) or fields[0]==fields[1]
            or not set(focus)<={row[0] for row in rows}):
        raise ValueError('两列用单行原文。每行依次给出唯一对象和读数，等量配图中行中心。强调指定对象名')
    facts={f'{i}.{j}':v for i,row in enumerate((fields,*rows)) for j,v in enumerate(row)}
    return _illustrated(draw_aligned,facts,[picture],dict(centers=centers,focus=focus,region=region),draw_lookup)


def contrast(fields,records,*,shared,focus=()):
    """Two cases, named readings. Keep shared conditions outside both cases.
    A reads along a field across cases. B follows each case from start to finish.
    """
    fields=tuple(fields)
    records=tuple(tuple(r) for r in records)
    if (len(fields) not in (2,3,4) or len(records)!=2 or
        any(len(r)!=len(fields) for r in records)):
        raise ValueError('contrast 用两个对象，首列为对象名，后面一到三列给可对读的短句或读数')
    values=(*fields,shared,*records[0],*records[1])
    if not all(isinstance(t,str) and t.strip() and t==t.strip() and not any(c in t for c in "\n\r\t") for t in values):
        raise ValueError('用单行非空原文，数值照原精度写成字符串')
    names=[r[0] for r in records]
    if len(set(names))!=2 or len(set(fields))!=len(fields):
        raise ValueError('对象和栏名分别要能辨认')
    chosen=set()
    for pair in focus:
        if not isinstance(pair,(tuple,list)) or len(pair)!=2 or pair[0] not in names or pair[1] not in fields[1:]:
            raise ValueError('强调项给出 (对象名, 栏名)，请按实表核对')
        chosen.add((names.index(pair[0]),fields.index(pair[1])))
    n=len(fields)
    data={'shared':shared}
    for j,t in enumerate(fields):data[f'h{j}']=t
    for i,row in enumerate(records):
        for j,t in enumerate(row):data[f'r{i}_{j}']=t
    # Include the choices in the serialization used by the two-pass identity check.
    def prep(p,box,f):
        x,y,w,h=box
        if _text_span(f['shared'],18)>w-45:
            raise ValueError('共同条件需放在两组之外，缩短为一行或另作图示')
        p.text('body',f['shared'],x,y+4,w,center=True)
        head=[f[f'h{j}'] for j in range(n)]
        a=[[f[f'r{i}_{j}'] for j in range(n)] for i in range(2)]
        return (x,y+53,w,h-53),head,a
    def by_field(p,box,f):
        (x,y,w,h),head,a=prep(p,box,f)
        grid=[[head[0],a[0][0],a[1][0]]]+[[head[j],a[0][j],a[1][j]] for j in range(1,n)]
        stub=max(126,max(_text_span(v,20,True) for v in head)+32)
        col=(w-stub)/2
        ht=min(h, max(164,82*n))
        if col<110 or ht<n*36 or any(_text_span(t,20,True)>col-15 for t in names):
            raise ValueError('表格区放不下两组题名，缩短题名或单独设计')
        for j,row in enumerate(grid[1:],1):
            for i,t in enumerate(row[1:]):
                if _text_span(t,18,(i,j) in chosen)>max(1,math.floor((ht/n-10)/25))*(col-24):
                    raise ValueError('请保留可对读的短句，展开解释留给讲稿：'+t)
        p.table(grid,x,y+(h-ht)/2,[stub,col,col],ht,
                emphasize=[(j+1,i+2,a[i][j]) for i,j in sorted(chosen)])
    def by_case(p,box,f):
        (x,y,w,h),head,a=prep(p,box,f)
        from studio import peers
        region=open_heading(p,(x,y,w,h),head[0])
        blocks=peers(p,list(_cells(region,[1,1],gap=22)),[r[0] for r in a],frame=True)
        for i,area in enumerate(blocks):
            # Group each observation with its own field. A reader can follow one
            # complete case vertically without jumping to the other case's labels.
            for j,(u,v,c,d) in enumerate(_cells(area,[1]*(n-1),vertical=True,gap=5),1):
                value=a[i][j]
                marked=(i,j) in chosen
                if _text_span(head[j],20,True)>c-18:raise ValueError('分题过宽：'+head[j])
                lines=max(1,math.ceil(_text_span(value,18,marked)/(c-30)))
                full=32+8+25*lines
                if full>d+1:raise ValueError('对象内读数过长，请拆出解释：'+value)
                top=v+(d-full)/2
                p.text('group',head[j],u+5,top,c-10,center=True)
                _body(p,value,(u+5,top+32,c-10,full-32),value if marked else '')
    b=native(by_field,data,alternative=by_case)
    b.data['focus_cells']=sorted(chosen)
    return b


def trajectory(x, series, axes, *, focus, reading, digits=None, stub=None, palette=None, marks=None):
    """One quantitative comparison, two readable views from the same observations.

    x: ordered numerical observations, not equally spaced categories.
    series: ordered mapping name -> y values with explicit None for missing points.
    axes: two (title with unit, minimum, maximum, major tick) tuples.
    focus: actual x values for the compact readout. reading: one or more sentences.
    """
    from studio import explain
    from visual_data import trend
    from copy import deepcopy
    from collections.abc import Mapping
    from composition import _tick_range
    xs=list(x)
    def numeric(v):return type(v) in (float,int) and math.isfinite(v)
    if (len(xs)<2 or not all(map(numeric,xs)) or
        any(b<=a for a,b in zip(xs,xs[1:]))):
        raise ValueError('横轴用严格递增的实际观测值，不用等距序号代替')
    if not isinstance(series,Mapping) or not 1<=len(series)<=4:
        raise ValueError('每图 1 至 4 个有名称的系列')
    series={k:list(v) for k,v in series.items()}
    for k,ys in series.items():
        if (not isinstance(k,str) or not k.strip() or k.strip()!=k or k.startswith('=') or len(ys)!=len(xs) or
            sum(y is not None for y in ys)<2 or any(not numeric(y) for y in ys if y is not None)):
            raise ValueError('每组至少两个读数，与横轴逐项对应。缺测写 None，不补零')
    axes=deepcopy(axes)
    if len(axes)!=2:raise ValueError('给出横纵两轴，含单位、范围和步长')
    for (label,lo,hi,tick),values in zip(axes,[xs,[y for ys in series.values() for y in ys if y is not None]]):
        if (not isinstance(label,str) or not label.strip() or not all(map(numeric,(lo,hi,tick))) or
                not _tick_range(lo,hi,tick) or min(values)<lo or max(values)>hi):
            raise ValueError('检查坐标轴范围、单位和步长，不可截去观测值')
    focus=list(focus)
    if (not 1<=len(focus)<=4 or any(not numeric(v) or v not in xs for v in focus)
        or focus!=sorted(set(focus)) or any(all(ys[xs.index(v)] is None for ys in series.values()) for v in focus)):
        raise ValueError('取 1 至 4 个递增的已观察横坐标作对读，不能插值')
    if digits is not None and (type(digits)!=int or not 0<=digits<=6):
        raise ValueError('读数小数位需在 0 至 6 之间')
    def number(y):
        if y is None:return '—'
        if digits is None:return format(Decimal(str(y)),'f')
        text=f'{y:.{digits}f}'
        if Decimal(text)!=Decimal(str(y)):raise ValueError('精度不足，读数与数据源不一致，请增加小数位')
        return text
    def table(values):
        return [[stub or axes[0][0],*series]]+[[format(Decimal(str(v)),'f'),*[number(ys[xs.index(v)]) for ys in series.values()]] for v in values]
    all_rows=table(xs)
    if not isinstance(all_rows[0][0],str) or not all_rows[0][0].strip():raise ValueError('横轴读数需有表头')
    selected=table(focus)
    point_rows={k:list(zip(xs,ys)) for k,ys in series.items()}
    pins={k:[v for v in focus if ys[xs.index(v)] is not None] for k,ys in series.items()}
    pins={k:v for k,v in pins.items() if v}
    # Reading a value in the table and stressing a turning point are different decisions.
    if marks is None:
        if sum(map(len,pins.values()))>2:pins={}
    else:
        if not isinstance(marks,Mapping) or not set(marks)<=set(series):
            raise ValueError('marks 应按系列名指定实测横坐标')
        pins={k:list(v) for k,v in marks.items()}
        for k,values in pins.items():
            if (any(not numeric(v) or v not in xs or series[k][xs.index(v)] is None for v in values)
                    or len(set(values))!=len(values)):
                raise ValueError('标记仅限各组已有的实测点，各点不重复')
    palette=deepcopy(palette)
    sentences=[reading] if isinstance(reading,(point,str)) else list(reading)
    facts={str(i):v for i,v in enumerate(sentences)}
    def widths(rows):
        # Size headers and numeric columns independently. Never shrink the font.
        return [max(60,18+max(_text_span(t,18 if i else 20,not i) for i,t in enumerate(col))) for col in zip(*rows)]
    def grid(p,x,y,w,h,rows,mark=()):
        need=widths(rows)
        free=w-sum(need)
        if free<-.1:raise ValueError('读数表太宽，精简表头或减系列，单位保留在轴题')
        p.table(rows,x,y,[v+free/len(need) for v in need],h,emphasize=mark)
    def chart_view(p,box,f):
        x,y,w,h=box
        aside=max(.34*w,sum(widths(selected)))
        # Keep the table compact when more points are selected. Reserve real area
        # for the explanation instead of trying to fit it by shrinking the type.
        top=min(42,max(34,(h-172)/len(selected)))*len(selected)
        if w-aside-22<365 or h<max(220,top+65):raise ValueError('请给趋势和旁读留足整页宽度，或直接用 visual_data.trend')
        left=w-aside-22
        chart=trend(p,(x,y,left,h),point_rows,axes,marks=pins,show_markers=True,palette=palette)
        # The same rows drive the data, the selected markers and the readout.
        from relation_check import check_curve
        check_curve(chart.chart,point_rows,axes,pins)
        side=x+w-aside
        grid(p,side,y,aside,top,selected)
        explain(p,(side,y+top+10,aside,h-top-10),list(f.values()))
    def table_view(p,box,f):
        x,y,w,h=box
        col=max(.56*w,sum(widths(all_rows)))
        if w-col<268 or h/len(all_rows)<32:raise ValueError('表格过密，保留趋势图或拆分读数')
        marks=[(xs.index(t)+2,j+2) for j,k in enumerate(series) for t in pins.get(k,[])]
        # The full view keeps both units, including a shortened stub in the readout.
        head=axes[1][0]+'随'+axes[0][0]+'的变化'
        p.text('figure_title',head,x,y,col,center=True)
        grid(p,x,y+47,col,h-47,all_rows,marks)
        explain(p,(x+col+22,y,w-col-22,h),list(f.values()))
    alt=table_view if len(xs)<=8 and sum(widths(all_rows))<610 else None
    data=native(chart_view,facts,alternative=alt)
    data.data['trajectory']=dict(x=xs,series=series,axes=axes,pins=pins,focus=focus,digits=digits,stub=stub,palette=palette,order=list(series),all_rows=all_rows)
    return data


def method(title,claim,source,steps,*,visual=None,notes='',fields=('输入','实际操作','产出')):
    """每行给出具体输入、动作和产出，说明可以用 point。visual 可为原图或流程。"""
    return page(title,claim,source,*([visual] if visual else []),rows(fields,steps),notes=notes)

def result(title,claim,source,contrasts,*,visual=None,notes='',fields=('比较对象','条件与参照','观察结果')):
    """每行给出可比条件、直接观察和有边界的解释。保留反例，不强求数字。"""
    return page(title,claim,source,*([visual] if visual else []),rows(fields,contrasts),notes=notes)

def page(title,claim,source,*parts,notes='',series='',fixed=(),condition=''):
    if not parts or not all(isinstance(b,Block) for b in parts):raise ValueError('给出支撑主张的关系或证据')
    if not isinstance(title,str) or not title.strip():raise ValueError('页眉不能为空')
    claim='' if claim is None else claim
    source='' if source is None else source
    if not isinstance(claim,str) or not isinstance(source,str):raise TypeError('总述和页注使用文字或留空')
    claim=claim.strip()
    source=source.strip()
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

def rows(fields,records,*,title='',role='condition',separate=False):
    """逐行对读。首列局部条件用 condition，独立短阶段用 stage。相邻行易串读用 separate=True。推导在对应行写出关键运算。"""
    if role not in ('stage','condition') or type(separate) is not bool:raise ValueError('行签用 stage 或 condition，separate 传布尔值')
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

def compare(models,metrics,records,*,digits=2,notes=(),focus=None):
    """metrics: [(metric incl. unit, delta unit)...]. records: [(id,(a,b),...),...]."""
    if len(models)!=2 or not records or not metrics or any(len(r)!=1+len(metrics) or any(len(v)!=2 for v in r[1:]) for r in records):
        raise ValueError('请按系列顺序给出每个对象在各指标下的两个数值')
    if len({r[0] for r in records})!=len(records) or any(len(m)!=2 for m in metrics):raise ValueError('核对对象唯一性和量纲')
    if len(set(models))!=2 or not isinstance(digits,int) or not 0<=digits<=8:raise ValueError('核实系列名和小数位')
    if focus is not None and focus not in [r[0] for r in records]:raise ValueError('差值标注请选择实际比较对象')
    return block('compare',locals())

@lru_cache(maxsize=2048)
def _width(t,size=20,bold=True):
    return _text_span(str(t),size,bold)

def _cells(box,weights,vertical=False,gap=14):
    x,y,w,h=box
    size=(h if vertical else w)-gap*(len(weights)-1)
    if size<=0:raise ValueError('空间不足')
    for weight in weights:
        z=size*weight/sum(weights)
        yield (x,y,w,z) if vertical else (x,y,z,h)
        if vertical:y+=z+gap
        else:x+=z+gap

def _tag(p,text,box,role):
    x,y,w,h=box
    if _width(text)>w-(36 if role in ('dark_capsule','pale_label') else 6):raise ValueError(f'题签过长 {text}，缩短名词或拆页')
    purpose={'pale_label':'condition','pale_long_label':'subtopic','dark_capsule':'stage','dark_label':'section'}[role]
    return p.tag(purpose,role,text,x,y+(h-36)/2,w,36,center=True)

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

def _paired_gallery(box,items,ratios):
    """Recover a side-by-side reading when a single-line caption forced a stack."""
    from rich_deck import _can_break
    from itertools import product
    def variants(item):
        title=_width(item[0])+16
        text=item[2] if len(item)>2 else ''
        width=_text_span(text,18)
        yield max(title,width+18),text,38 if text else 0
        if not 9<=len(text)<=160 or len(text.splitlines())!=1:return
        # Break only at a complete clause. No word splitting or change of precision.
        cuts=[]
        for k,ch in enumerate(text[:-1],1):
            if ch not in '，。；！？' or text[k].isspace() or not _can_break(text,k):continue
            a=_text_span(text[:k],18)
            if min(a,width-a)>=width*.25:cuts.append((max(a,width-a),k))
        if cuts:
            need,k=min(cuts)
            yield max(title,need*1.035+18),text[:k]+'\v'+text[k:],68
    x,y,w,h=box
    room=w-14
    best=None
    for left,right in product(*(variants(item) for item in items)):
        lo,hi=left[0],room-right[0]
        cap=max(left[2],right[2])
        if lo>hi or h<106+cap:continue
        # Equal physical heights subject to the two independent minimum widths.
        high=h-44-cap
        a,b=ratios
        ideal=room*a/(a+b)
        if high*(a+b)<=room:
            ideal=max(high*a,min(room/2,room-high*b))
        split=max(lo,min(ideal,hi))
        hs=[min(high,split/a),min(high,(room-split)/b)]
        score=sum(t*t*q for t,q in zip(hs,ratios))
        rank=min(hs),score,-cap
        if best is None or rank>best[0]:
            slots=[(x,y,split,h),(x+split+14,y,room-split,h)]
            best=rank,[(slot,cap,v[1]) for slot,v in zip(slots,(left,right))]
    return best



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
            p.tag('index','dark_label',str(n),left,v+t/2-18,36,36,oval=True)
            tw=_width(it[0])+24
            _tag(p,it[0],(left+48,v,tw,t),'pale_long_label')
            _body(p,it[2],(left+tw+60,v,z-image_width-tw-76,t))
        return
    has_pair=False
    choices=[]
    aspects=[_ratio(i[1]) for i in items]
    for cols in range(1,len(items)+1):
        n=math.ceil(len(items)/cols)
        cap=38 if any(len(i)>2 and i[2] for i in items) else 0
        hh=(h-12*(n-1))/n
        if hh<106+cap:continue
        boxes=[]; score=0
        for r,row in enumerate(_cells(box,[1]*n,True,12)):
            subset=items[r*cols:(r+1)*cols]
            ratios=aspects[r*cols:(r+1)*cols]
            for b,a,it in zip(_cells(row,[q**.55 for q in ratios]),ratios,subset):
                width=b[2]
                if width<_width(it[0])+12 or (len(it)>2 and _text_span(it[2],18)>width-18):break
                used=min(hh-44-cap,width/a)
                score+=used*used*a
                boxes.append((b,cap,it[2] if len(it)>2 else ''))
        if len(boxes)==len(items):
            choices.append((score,boxes))
            if cols==2:has_pair=True
    if len(items)==2 and not has_pair:
        candidate=_paired_gallery(box,items,aspects)
        if candidate:
            (small,area,_),slots=candidate
            # Do not sacrifice either picture to increase the total footprint.
            if not choices or small>=max(b[3]-44-cap for b,cap,_ in choices[0][1]):
                choices.append((area,slots))
    if not choices:raise ValueError('证据组过密，缩短分题、分行或拆页')
    choices.sort(key=lambda c:c[0],reverse=True)
    for it,((x,y,w,h),cap,caption) in zip(items,choices[0][1]):
        _tag(p,it[0],(x,y,w,36),'pale_long_label')
        pic=_insert(p,it[1],(x,y+42,w,h-44-cap))
        if len(it)>3:locate_region(p,pic,it[3])
        if caption:
            note=_body(p,caption,(x,y+h-cap,w,cap))
            p.plan.setdefault('evidence_pairs',[]).append([pic.shape_id,note.shape_id])

def _record_widths(fields,records):
    # Measure once per panel. The draw pass and every trial use the same allocator.
    need=[max(_width(v) for v in col)+(42 if i==0 else 20)
          for i,col in enumerate(zip(fields,*records))]
    floor=[max(_width(v)+16,need[i] if i==0 else min(120,need[i])) for i,v in enumerate(fields)]
    weights=[max(0,n-f) for n,f in zip(need,floor)]
    total=sum(weights)
    shares=[a/total if total else 1/len(fields) for a in weights]
    gaps=14*(len(fields)-1)
    minimum=sum(floor)
    def allocate(w):
        space=w-gaps-minimum
        if space<0:raise ValueError('并列维度过多，合并同类项或拆页')
        return [f+space*s for f,s in zip(floor,shares)]
    return allocate


def _record_fit(fields,records):
    allocate=_record_widths(fields,records)
    spans=[(j,tuple(_width(part,18,False) for part in str(val).splitlines()))
           for row in records for j,val in enumerate(row[1:],1)]
    count=len(records)
    def fit(w,h):
        line=(h-42-6*(count-1))/count
        if line<40:raise ValueError('标题或行高不足')
        widths=allocate(w)
        # The allocator already reserves each header width plus at least 16 pt.
        extra=0
        for j,parts in spans:
            lines=sum(max(1,math.ceil(v/(widths[j]-20))) for v in parts)
            if 25*lines+12>line:raise ValueError('读数行过窄')
            extra+=lines-1
        return 1/(1+.18*extra)
    return fit


def _records(p,box,fields,records,alt,role='condition',separate=False):
    if alt:
        x,y,w,h=box
        values=[list(col) for col in zip(fields,*records)]
        weights=[max(74,max(map(_width,c))**.75*4) for c in zip(*values)]
        p.table(values,x,y,[w*q/sum(weights) for q in weights],h)
        return
    x,y,w,h=box
    if p is None:return _record_fit(fields,records)(w,h)
    widths=_record_widths(fields,records)(w)
    for j,((u,v,z,t),field) in enumerate(zip(_cells((x,y,w,36),widths),fields)):
        _tag(p,field,(u,v,z,t),'dark_label' if j==0 and role=='condition' else 'pale_long_label')
    previous=[]
    for b,row in zip(_cells((x,y+42,w,h-42),[1]*len(records),True,6),records):
        if b[3]<36:raise ValueError('行数过多')
        group=[]
        for j,(s,slot) in enumerate(zip(row,_cells(b,widths))):
            if j==0:obj=_tag(p,s,slot,'dark_capsule' if role=='stage' else 'pale_label')
            else:
                obj=_body(p,s,slot)
                if separate:p.plan.setdefault('row_bounds',[]).append([obj.shape_id,b[1],b[1]+b[3]])
            group.append(obj)
        if separate and previous:
            from evidence_parts import divider
            divider(p,x,x+w,previous,group)
        previous=group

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
    roles=['pale_label','dark_label','pale_long_label']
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

def _compare(p,box,models,metrics,records,digits,notes,alt,focus=None):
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
            height=t-(86 if focus is not None else 44)
            bars(p,(u,v+40,z,height),names,series,upper=upper,lower=lower,step=step,fmt='0'+('.'+'0'*digits if digits else ''))
            if min(delta)<0<max(delta):
                print(title,'差值方向不一致，请核对各组',dict(zip(names,map(str,delta))))
            if focus is not None:
                i=names.index(focus)
                text=f'{names[i]}  {delta[i]:+.{digits}f} {unit}'
                _body(p,models[1]+' − '+models[0]+'    '+text,(u,v+t-42,z,42),text)
    for i,note in enumerate(notes):
        _body(p,note,(x,y+main+46*i,w,46))

def _height(b):
    d=b.data
    if b.kind=='flow':
        return 38+max(0,max(len(a) if not isinstance(a,str) else 1 for a in d['columns'])-1)*54+47*bool(d['title'])
    if b.kind=='rows':return 44+len(d['records'])*43+47*bool(d['title'])
    if b.kind=='compare':return (239 if d.get('focus') is not None else 197)+46*len(d['notes'])
    return 228+47*bool(d.get('title'))

def _draw(p,b,box,alt=False):
    d=b.data.copy()
    title=d.pop('title','')
    if title:box=open_heading(p,box,title)
    if b.kind=='native':
        import copy
        fn=d['alternative'] if alt else d['draw']
        return fn(p,box,copy.deepcopy(d['facts']))
    if b.kind=='flow':
        cols=d['columns']
        if alt:
            # Read one complete path per row. Repeat shared nodes only where they truly fan out.
            count=max(len(c) if not isinstance(c,str) else 1 for c in cols)
            if count<2 or any(not isinstance(c,str) and len(c) not in (1,count) for c in cols):
                raise ValueError('逐行试排需要可对应的分支')
            for i,row in enumerate(_cells(box,[1]*count,True,12)):
                p.frame(*row)
                x,y,w,h=row
                nodes=[c if isinstance(c,str) else c[i%len(c)] for c in cols]
                draw_flow(p,(x+10,y,w-20,h),[('subtopic',[t]) for t in nodes],gap=38)
        else:
            draw_flow(p,box,[('subtopic',[col]) if isinstance(col,str)
                            else ('condition' if i==0 else 'subtopic',col) for i,col in enumerate(cols)],gap=38)
    elif b.kind=='focus':
        focus_stack(p,box,d['original'],d['regions'],folder=Path(getattr(d['original'],'path',d['original'])).parent/'closeups')
    else:
        dict(rows=_records,network=_network,figures=_gallery,compare=_compare)[b.kind](p,box,alt=alt,**d)

def _picture_and_records(box,parts):
    """Try image beside/above readings. Score the contained image, not its frame."""
    if len(parts)!=2 or {b.kind for b in parts}!={'figures','rows'}:return
    f=next(b for b in parts if b.kind=='figures')
    r=next(b for b in parts if b.kind=='rows')
    if len(f.data['items'])!=1:return
    item=f.data['items'][0]
    aspect=_ratio(item[1])
    caption=item[2] if len(item)>2 else ''
    top=44+47*bool(f.data['title'])+38*bool(caption)
    min_w=max(_width(item[0])+12, _width(caption,18,False)+18 if caption else 0)
    fit=_record_fit(r.data['fields'],r.data['records'])
    head=47*bool(r.data['title'])
    if f.data['title']:min_w=max(min_w,_width(f.data['title'])+48)
    min_table=_width(r.data['title'])+48 if head else 0
    # Only allocate rectangles for the winner. Use the same multiply/divide
    # order as _cells even at exact line breaks. Keep the first maximum.
    W,H=box[2:]
    best=0
    for stack in (False,True):
        for share in range(28,78,2):
            if stack:
                w=tw=W
                h=(H-14)*share/100
                th=(H-14)*(100-share)/100
            else:
                h=th=H
                w=(W-22)*share/100
                tw=(W-22)*(100-share)/100
            if w<min_w or h-top<106 or tw<min_table:continue
            area=min(h-top,w/aspect)**2*aspect
            # Extra lines never improve the score.
            if area<=best:continue
            try:score=area*fit(tw,th-head)
            except ValueError:continue
            if score>best:best,chosen,vertical=score,share,stack
    if best:
        weights=[chosen if b is f else 100-chosen for b in parts]
        return list(_cells(box,weights,vertical,14 if vertical else 22))


def _compose(p,parts,variant):
    joint=[b.data['conclusion'] for b in parts if b.data.get('conclusion')]
    if len(joint)>1:raise ValueError('页底只保留一个跨组结论')
    box=p.area(summary=bool(joint))
    if joint:
        if _width(joint[0],24)>box[2]-14:raise ValueError('跨组结论压缩到一行，条件与读数归回各组')
        p.summary(joint[0])
    heights=[_height(b) for b in parts]
    cells=_picture_and_records(box,parts)
    if cells:
        for i,(b,region) in enumerate(zip(parts,cells)):_draw(p,b,region,variant==i)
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
    if isinstance(a,Block):
        facts=a.data.get('facts')
        # A native conclusion adds a string key to an author's numbered facts.
        if isinstance(facts,dict) and any(isinstance(k,str) for k in facts) and any(isinstance(k,int) for k in facts):
            return [a.kind,dict(a.data,facts=list(facts.items()))]
        return [a.kind,a.data]
    raise TypeError(type(a))

def preview_geometry(deck):
    """Advisory only: native text reflow may change the final geometry."""
    from hierarchy import geometry_alerts
    if (deck.slide_width.pt,deck.slide_height.pt)==(960,540):
        for n,slide in enumerate(deck.slides,1):
            yield from geometry_alerts(slide._element,n)

def _render(data,path,options,changes,trial=False):
    from relation_check import capture,expected
    library=Path(__file__).resolve().parents[2]/'engineering-academic-ppt-style/assets/bit-research-slide-library.pptx'
    if library.is_file() and not options.get('portable'):options.setdefault('library',library)
    deck=Talk(**options)
    for i,s in enumerate(data):
        p=deck.body(s['title'],s['claim'] or None,None,s['source'],s['notes'])
        require=expected(s['parts'],changes.get(i))
        if s.get("outline"):
            require["outline"]=[{k:v for k,v in ref.items() if k!="observations"} for ref in s["outline"]]
            require["sources"]=sorted({a['pdf'] for ref in s['outline'] for a in ref.get('observations',[])}
                                      | set(s.get('_sources',())))
            p.check_purpose=True
        try:_compose(p,s['parts'],changes.get(i))
        except ValueError as e:raise ValueError(s['title']+'：'+str(e)) from e
        if p.plan.get('auto_dividers'):
            require['divider_groups']={str(e['shape_id']):e['group_spacing'] for e in p.plan['auto_dividers']
                                       if e['role']=='divider' and 'exemption' not in e['group_spacing']}
        if any(b.kind=='native' for b in s['parts']):
            require['regions']=len(p.plan.get('region_links',[]))
            require['native_zooms']=len(p.plan.get('zoom_pairs',[]))-len(p.plan.get('focus_rows',[]))
        if trial:require["trial"]=True
        if s.get('outline'):require['purposes']=p.plan.get('purposes',{})
        key=json.dumps(s,default=_source,sort_keys=True,ensure_ascii=False)
        fact=hashlib.sha256(key.encode()).hexdigest()
        p.plan['research']=capture(p.slide,s,fact,False,require)
    for alert in preview_geometry(deck.p):
        print('适配前几何预警，最终以实测为准', alert, flush=True)
    return deck.save(path)

def build(data,path,*,pair=False,choice='A',key=None,**options):
    """Local experiment only. Explicitly select a page when comparing arrangements."""
    data=list(data)
    if not data or choice not in ('A','B'):raise ValueError('请提供试排内容和有效选项')
    if options.get('title') or options.get('paper') or any(s.get('outline') for s in data):
        raise ValueError('整稿使用 produce。build 只作局部试排。')
    if not pair and choice=='A':return _render(data,path,options,{},trial=True)
    if key is None and len(data)==1:key=1
    if type(key)!=int or not 1<=key<=len(data):raise ValueError('用 key 指定要试排的正文序号')
    target=data[key-1]
    for j,b in enumerate(target['parts']):
        if (b.kind=='native' and b.data.get('alternative')) or b.kind in ('network','compare','figures','flow'):
            break
    else:raise ValueError('该部件没有备选。可单独绘制需验证的局部。')
    if pair:return _render([target,target],path,options,{1:j},trial=True)
    return _render([target],path,options,{0:j},trial=True)


def outline_text(path):
    """Optional unpaged explanation, before the first chapter. Never counts as evidence."""
    return _split_outline(Path(path).read_text('utf-8-sig').splitlines())

def _split_outline(lines):
    story=[]
    rest=[]
    started=False
    for raw in lines:
        line=raw.strip()
        if line.startswith('## '):started=True
        if line.startswith('@ '):continue
        if line.startswith('> '):
            if started:raise ValueError('连贯讲解放在首个 ## 章节前，每段以 > 加空格起行')
            story.append(line[2:].strip())
        else:rest.append(raw)
    return '\n'.join(story),rest


class _Topics(list):
    """Page plans carry chapter context. Historic bullet outlines remain readable."""
    focus=None
    opening=''
    plan=None

def _page_plan(lines,facts):
    from materials import cited_topic
    topics=_Topics()
    topics.plan=[]
    chapter=section=summary=''
    def fields(line,n):
        parts=[v.strip() for v in re.split('[|｜]',line,maxsplit=n-1)]
        if len(parts)!=n or not all(parts):raise ValueError('请补全章节或逐页大纲字段：'+line)
        return parts
    pending=None
    for raw in lines:
        line=raw.strip()
        if not line or line.startswith('@ '):continue
        if line.startswith('# ') and not chapter and not topics.opening:
            topics.opening=line[2:].strip()
        elif line.startswith('## ') and topics.opening:
            if pending:raise ValueError('没有安排正文页：'+pending)
            chapter,summary=fields(line[3:],2)
            section=''
            pending=chapter
        elif line.startswith('### ') and chapter:
            if pending and section:raise ValueError('没有安排正文页：'+pending)
            section=pending=line[4:].strip()
        elif line.startswith('- ') and chapter:
            body,refs=cited_topic(line[2:].strip(),facts)
            if body.startswith('[') and re.match(r'^\[\d',body):
                raise ValueError('核对观察编号、方括号和来源索引')
            fields_page=[v.strip() for v in re.split('[|｜]',body,maxsplit=3)]
            if len(fields_page)<2 or not fields_page[0]:
                raise ValueError('逐页提纲从主题和内容开始，以 | 分隔')
            subject,detail,material,relation=(fields_page+['',''])[:4]
            if not (detail or relation or material):raise ValueError('请写明本页要讲的内容或所用材料')
            topics.append((' / '.join(filter(None,[chapter,section])),body,refs))
            topics.plan.append(dict(chapter=chapter,summary=summary,section=section,
                                    subject=subject,content=detail,material=material,relation=relation))
            pending=None
        else:raise ValueError('按 # 主线、## 章名 | 概括、可选 ### 小节、- 正文页填写：'+line)
    if pending or not topics:raise ValueError('请补齐正文页：'+(pending or '逐页大纲为空'))
    return topics,{},facts

def _paragraphs(outline,paper=None):
    """Parse once per read, shared by the author, preview and slide mapping."""
    from materials import _observations,cited_topic
    path=Path(outline)
    lines=path.read_text('utf-8-sig').splitlines()
    facts=_observations(path,lines,paper)
    if any(line.strip().startswith('## ') and re.search('[|｜]',line) for line in lines):
        return _page_plan(lines,facts)
    # Compatibility for pre-existing, unpaged outlines only.
    topics=_Topics()
    topics.opening,body=_split_outline(lines)
    spoken={}
    chapter=None
    current=None
    for raw in body:
        line=raw.strip()
        if not line or line.startswith('# '):continue
        if line.startswith('## ') and line[3:].strip():
            chapter=line[3:].strip()
            current=None
        elif chapter and line.startswith(('- ','* ')) and line[2:].strip():
            topics.append((chapter,*cited_topic(line[2:].strip(),facts)))
            current=len(topics)
            if line.startswith('* '):
                topics.focus=topics.focus or current
        elif current and line.startswith('~ ') and line[2:].strip():
            spoken.setdefault(current,[]).append(line[2:].strip())
        else:raise ValueError('提纲用 ## 章节 和 - 要点，其他说明保存在工作笔记：'+line)
    return topics,spoken,facts

class Narration(dict):
    """Numbered paragraphs with an opt-in opening. Keep iteration and link IDs unchanged."""
    def __init__(self,topics,preamble):
        super().__init__((i,t) for i,(_,t,_) in enumerate(topics,1))
        self.focus=getattr(topics,'focus',None)
        self.opening=preamble.partition('\n')[0].strip()

def narration(outline):
    """Read the original spoken text, omitting all source and editorial markup."""
    topics,_,_=_paragraphs(outline)
    if topics.plan is not None:raise ValueError('逐页计划用于制作页面。讲稿请根据审定后的实页撰写。')
    return Narration(topics,topics.opening)

def bind_outline(data,outline,links,folder,*,paper=None):
    """Map chapter bullets to native evidence. Keep headings separate from slide titles."""
    return _map_topics(data,links,folder,*_paragraphs(outline,paper))

def _map_topics(data,links,folder,topics,spoken,facts):
    if not topics or not isinstance(links,(list,tuple)) or len(data)!=len(links):
        raise ValueError('提纲不能为空，每张正文按顺序给出要点与证据对应')
    plan=getattr(topics,'plan',None)
    if plan is not None:
        if len(plan)!=len(data):raise ValueError('逐页大纲与正文页数不同，调整拆分、合并或顺序后请同步大纲')
        links=[{i:v} if not isinstance(v,dict) else v for i,v in enumerate(links,1)]
        if any(list(group)!=[i] for i,group in enumerate(links,1)):
            raise ValueError('逐页大纲按正文顺序对应本页证据')
    seen=set()
    mapped=[]
    trace=[]
    for n,(s,group) in enumerate(zip(data,links),1):
        if not isinstance(group,dict) or not group:raise ValueError(f'正文{n}没有对应提纲')
        refs=[]
        for k,v in group.items():
            if type(k)!=int or not 1<=k<=len(topics):raise ValueError(f'提纲序号无效 {k}')
            chapter,topic,anchors=topics[k-1]
            excerpts=[v] if isinstance(v,str) else v
            if not isinstance(excerpts,(list,tuple)):raise ValueError('文字依据须按项给出')
            # Structured parts already verify the actual pictures, edges, cells and chart data.
            if not excerpts and not any(b.kind in ('compare','rows','figures','flow','network','focus')
                                        or (b.kind=='native' and b.data.get('panels')) for b in s['parts']):
                raise ValueError(f'正文{n}请提供可核实的图或正文依据')
            for text in excerpts:
                if not isinstance(text,str) or not text.strip():
                    raise ValueError(f'正文{n}的文字依据不能为空')
            seen.add(k)
            refs.append(dict(index=k,chapter=chapter,topic=topic,evidence=list(excerpts)))
            if plan is not None:
                refs[-1]['plan']=plan[n-1]
            if anchors:refs[-1]['observations']=anchors
        mapped.append(dict(s,outline=refs,_sources=sorted({a['pdf'] for a in facts})))
        trace.append(dict(body=n,title=s['title'],claim=s['claim'],source=s['source'],outline=refs))
    missing=[topic for k,(_,topic,_) in enumerate(topics,1) if k not in seen]
    if missing:raise ValueError('提纲未落实：'+'、'.join(missing))
    # A subordinate remark follows the last slide resolving its numbered parent.
    # Never credit the remark as visible evidence. Keep the existing list schema.
    for index,extra in spoken.items():
        at=max(i for i,v in enumerate(links) if index in v)
        before=mapped[at]['notes']
        add=[line for line in dict.fromkeys(extra) if line not in before]
        mapped[at]['notes']='\n'.join(v for v in (before,*add) if v)
        trace[at].setdefault('spoken',[]).extend(extra)
    Path(folder,'outline-review.json').write_text(json.dumps(trace,ensure_ascii=False,indent=2),'utf8')
    return mapped

@contextmanager
def _production_slot(folder):
    """Reserve a round before writing review sidecars. OS releases locks on exit."""
    import os
    folder.mkdir(parents=True,exist_ok=True)
    # Leave the empty inode in place. Unlinking it can split concurrent locks.
    with (folder/'.produce.lock').open('a+b') as lock:
        try:
            if os.name=='nt':
                import msvcrt
                lock.seek(0)
                msvcrt.locking(lock.fileno(),msvcrt.LK_NBLCK,1)
            else:
                import fcntl
                fcntl.flock(lock,fcntl.LOCK_EX|fcntl.LOCK_NB)
        except OSError as exc:
            raise ValueError(f'无法独占本轮目录 {folder}，检查并发任务或换新目录。') from exc
        yield


def produce(data,folder,*,outline=None,links=None,engine='wps',**options):
    """Render the complete draft once. No implicit variants, even for long talks."""
    from proof import proof
    from content_probe import trace_readings
    folder=Path(folder)
    if {'key','choice','reason','pair'} & options.keys():
        raise ValueError('produce 直接生成整稿，移除 key、choice、reason、pair。局部试排用 build。')
    if outline is None or (links is None and not isinstance(data,dict)):
        raise ValueError('整稿传 outline 与主题构图字典，旧列表另传 links。局部试排用 build 或 Talk。')
    paper=options.get('paper')
    opening=Path(outline).resolve().parent/'material/p01.png'
    fallback=isinstance(paper,dict) and not paper.get('image')
    if fallback and opening.is_file():options['paper']=dict(paper,image=opening)
    topics,spoken,facts=_paragraphs(outline,options.get('paper'))
    legacy=options.pop('legacy_outline',False)
    if fallback:
        from native_style import source_label
        if topics.plan is not None and source_label(paper.get('journal') or '未注明',image=opening)=='期刊':
            raise ValueError('先查期刊对应卷期，用 image 传当期封面。无法核实时明确传论文首页。')
        if not opening.is_file():raise ValueError('请用 image 指定导读图片')
    if topics.plan is None:
        if not legacy:raise ValueError('沿用既有旧稿可显式传 legacy_outline=True。')
    elif facts:
        from evidence_trace import review
        review(outline,facts,topics,spoken)
    if isinstance(data,dict):
        if links is not None:raise ValueError('按主题绘制从部件直接取可见证据，无需另传 links')
        data,links=_from_plan(topics,data)
    data=list(data)
    if topics.plan is not None and (any(s.get('notes') for s in data) or
            any(options.get(k) for k in ('cover_notes','opening_notes','closing_notes'))):
        raise ValueError('新整稿先审定页面，再用 add_notes 写入讲稿。point.detail 也会写入备注。')
    with _production_slot(folder):
        if any(p.name!='.produce.lock' for p in folder.iterdir()):
            raise ValueError(f'保留已有文件 {folder}，请换空目录。')
        data=_map_topics(data,links,folder,topics,spoken,facts)
        with wps_batch():
            path=_render(data,folder/'draft.pptx',options,{})
            trace_readings(path,options.get('paper'),data)
            return proof(path,folder/'qa',engine,engine=='wps')

def add_notes(qa, notes, folder, *, peer, engine='wps'):
    """Write speaker notes on a copy of the reviewed deck, then re-proof that copy."""
    from pptx import Presentation
    from file_records import digest,load
    from rich_deck import _speaker_notes
    from proof import proof,layout_for
    from shutil import copy2
    qa,folder=Path(qa),Path(folder)
    report=load(qa/'report.json')
    decision=load(qa/'review-plan.json')
    from peer import deck_for,verify
    src=deck_for(qa)
    plans=layout_for(src,[])
    if (report.get('technical',{}).get('status')!='READY' or report['alerts']
            or not digest(src)==report['sha256']==decision['sha256']
            or any(v.get('research',{}).get('required',{}).get('trial') for v in plans.values())):
        raise ValueError('请使用初检通过的整稿及其同版布局与复核记录')
    if not (Path(peer)/'decision.json').is_file():
        raise ValueError('独立评审尚未裁决，暂不写讲稿。')
    verify(Path(peer),qa,src)
    deck=Presentation(src)
    if not isinstance(notes,dict) or not notes or any(
        type(n)!=int or not 1<=n<=len(deck.slides) or not isinstance(t,str) or not t.strip()
        for n,t in notes.items()):
        raise ValueError('讲稿按实体页码给出非空文字，含固定页，未指定页保留原备注')
    for n,t in notes.items():
        _speaker_notes(deck.slides[n-1],t)
    folder.mkdir(parents=True,exist_ok=False)
    out=folder/'noted.pptx'
    deck.save(out)
    saved=Presentation(out)
    if len(saved.slides)!=len(deck.slides) or any(
        saved.slides[n-1].notes_slide.notes_text_frame.text!=t for n,t in notes.items()):
        raise ValueError('讲稿回读不符，请检查实体页与换行')
    layout=out.with_suffix('.layout.json')
    if plans:layout.write_text(json.dumps(dict(sha256=digest(out),pages=plans),ensure_ascii=False),'utf8')
    dest=folder/'qa'
    result=proof(out,dest,engine,False)
    copy2(out,dest/out.name)
    if plans:copy2(layout,dest/layout.name)
    changed=[i for i in range(1,len(deck.slides)+1) if digest(qa/f'{i:02}.png')!=digest(dest/f'{i:02}.png')]
    (folder/'notes-check.json').write_text(json.dumps(dict(source=report['sha256'],result=result['sha256'],
        notes=sorted(notes),changed_images=changed),indent=2),'utf8')
    (folder/'notes-review.md').write_text('\n\n'.join(
        f'## 实体页 {i}\n'+(slide.notes_slide.notes_text_frame.text if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None else '')
        for i,slide in enumerate(saved.slides,1)),'utf8')
    if result['technical']['errors']:raise ValueError(result['technical']['errors'])
    if changed:raise ValueError(f'写入讲稿改变画面 {changed}。回到审定版排查，不能沿用原审阅。')
    return result
