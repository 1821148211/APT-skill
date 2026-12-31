"""Plan one continuous evidence area first. Native objects, dimensions in points."""
from math import isfinite
import re

def _words(s):
    return re.sub(r'[\W_]+','',str(s)).casefold()

def _span(s,size=18,bold=False):
    from evidence_parts import _text_span
    return _text_span(s,size,bold)

def _single(text,width,size=18,bold=False):
    if not isinstance(text,str) or not text.strip() or text!=text.strip() or any(c in text for c in '\n\r\v'):
        raise ValueError('一项给出一条完整读数或短句')
    if _span(text,size,bold)>width-18:
        raise ValueError('单行空间不足，请合并共用单位、改短标签或另排：'+text[:24])

def region(p,*,box=None,condition=None,tail=None,readings=None):
    """按已有总述和可用版心分配整页。返回主体区域与可绑定的条件/读数/边界。传 box=(x,y,w,h) 可限定旧稿空区。"""
    from evidence_parts import readings as add_values
    limit,bottom=p.content_limits
    if box is None:
        if abs(limit-960)>.1 or bottom<505 or 'content_limits' in vars(p):
            raise ValueError('自带模板或非标准版心请按实际空区传 box')
        y=max(116,p.lead.top.pt+p.lead.height.pt+4) if p.lead is not None else 76
        box=(34,y,892,504-y)
    x,y,w,h=box
    if not all(isfinite(v) for v in box) or min(x,y)<0 or x+w>limit+.05 or y+h>bottom+.05 or w<270:
        raise ValueError('检查可用版心和页脚')
    end=y+h
    if condition:_single(condition,w-42)
    if tail:_single(tail,w-16)
    if condition and tail and _words(condition)==_words(tail):raise ValueError('条件和页底重复')
    if readings:
        if not 2<=len(readings)<=4:raise ValueError('只列 2 至 4 个可以对读的量')
        cell=(w-14*(len(readings)-1))/len(readings)
        for a,b in readings:
            _single(a,cell,20,True);_single(b,cell,24,True)
    height=h-(42 if condition else 0)-(84 if readings else 0)-(43 if tail else 0)
    if height<195:raise ValueError('主证据高度不足，先移走重复解释或拆分独立问题')
    items=[]
    if condition:
        items.append(p.text('independent_condition',condition,x+8.2,y,w-8.2))
        y+=42
    if readings:
        items.extend(add_values(p,readings,x,y,w,gap=14))
        y+=84
    if tail:
        items.append(p.text('body',tail,x+3,end-34,w-6,center=True))
    return (x,y,w,height),items

def main_plot(p,e,*,condition=None,tail=None,readings=None,box=None,kind,**data):
    """明确给出主图类型，按对应部件传完整数据。"""
    from composition import scatter
    from visual_data import trend,compare_points,difference_plot
    k=kind
    fn={'bars':compare_points,'trend':trend,'scatter':scatter,'delta':difference_plot}.get(k)
    if not fn:raise ValueError('仅供单一主图。核实读法后显式指定 kind 或另选部件。')
    if k=='bars':
        if 'points' not in data:raise ValueError('显式传完整 points，不能假定提纲里列了所有点')
        from visual_data import category_data
        cats,sets=category_data(data['points'])
        width=box[2] if box else 892
        if 'horizontal' not in data and max(_span(a,14) for a in cats)*len(cats)>width-52:
            data['horizontal']=True
    if k in ('trend','scatter') and ('series' not in data or 'specs' not in data):
        raise ValueError('需要完整的同源序列和双轴 specs，不能用提纲核对点推算')
    area,items=region(p,box=box,condition=condition,tail=tail,readings=readings)
    shape=fn(p,area,**data)
    return [shape,*items]

def fit_pair(sizes,box=(34,155,892,344),*,gap=20,same_scale=False):
    """根据两幅图的裁后像素比较左右、上下，优先保住较弱一图。same_scale 仅适用于像素代表同一物理尺度时。"""
    if len(sizes)!=2 or any(len(s)!=2 or not all(isfinite(t) and t>0 for t in s) for s in sizes):raise ValueError('需要两幅有效图的宽和高')
    x,y,w,h=box
    if not all(isfinite(v) for v in (*box,gap)) or min(x,y,gap)<0 or w<=gap or h<=gap:raise ValueError('核对两图的边界和间隔')
    rows=[]
    for side in (True,False):
        available=(w if side else h)-gap
        for cut in range(25,76):
            a=available*cut/100
            spans=[a,available-a]
            zoom=[min(sw/u,h/v) if side else min(w/u,sw/v) for sw,(u,v) in zip(spans,sizes)]
            if same_scale:zoom=[min(zoom)]*2
            extent=[(u*z,v*z) for z,(u,v) in zip(zoom,sizes)]
            aa,bb=[u*v for u,v in extent]
            score=(min(aa,bb)*.7+(aa+bb)*.15,-abs(cut-50))
            boxes=[]
            for i,(u,v) in enumerate(extent):
                left=x+(a+gap if i and side else 0)
                top=y+(a+gap if i and not side else 0)
                ww,hh=(spans[i],h) if side else (w,spans[i])
                boxes.append((left+(ww-u)/2,top+(hh-v)/2,u,v))
            rows.append((score,dict(layout='左右' if side else '上下',boxes=boxes,scale=zoom,fill=(aa+bb)/(w*h))))
    return max(rows,key=lambda r:r[0])[1]

def plate(p,pictures,*,condition=None,tail=None,box=None,same_scale=False,letters=None):
    """共题原图。pictures 传一或两个 panel_crop 返回的 Panel，或图片三元组 (路径,原图路径,裁切说明)，未裁切用 (路径,路径,None)。letters 可传每个关键字的像素高度。返回对象列表。"""
    from PIL import Image
    if len(pictures) not in (1,2):raise ValueError('此处仅用一组原图，逐图说明请另用 paired_columns')
    sizes=[]
    from research_layout import Panel
    from pathlib import Path
    for entry in pictures:
        if isinstance(entry,Panel):
            sizes.append(entry.pixels)
            continue
        if not isinstance(entry,(list,tuple)) or len(entry)!=3:raise ValueError('请给 panel_crop 的返回对象或原图三元组')
        f,original,panel=entry
        if original and Path(original).suffix.lower()=='.pdf':
            raise ValueError('PDF 须传 panel_crop(pdf,bounds,scope,page=实体页码) 返回的 Panel，提纲使用它的 .path。已有裁片可用整页原始 PNG 作 original 并说明裁切范围。')
        if not original:raise ValueError('原图和裁片都要回指原件，未裁切时给两次相同路径')
        if Path(f).resolve()!=Path(original).resolve() and not panel:raise ValueError('局部图需要说明裁切范围')
        with Image.open(f) as im:sizes.append(im.size)
    area,items=region(p,box=box,condition=condition,tail=tail)
    if len(sizes)==1:
        boxes=[area];zoom=[min(area[2]/sizes[0][0],area[3]/sizes[0][1])]
    else:
        result=fit_pair(sizes,area,same_scale=same_scale)
        boxes=result['boxes'];zoom=result['scale']
    if letters is not None:
        if len(letters)!=len(zoom) or any(not isfinite(b) or b<=0 for b in letters):raise ValueError('每幅提供关键字像素高')
        if min(a*b for a,b in zip(zoom,letters))<12:
            raise ValueError('关键字预计低于 12 pt。先放大局部并保留轴、图例和反例，或分开讲。')
    shapes=[]
    for b,entry in zip(boxes,pictures):
        if isinstance(entry,Panel):
            shapes.append(entry.put(p,b))
        else:
            f,original,panel=entry
            shapes.append(p.picture(f,*b,original=original,panel=panel))
    return shapes+items

def open_row(p,items,*,box,gap=22):
    """一排并列问题，2–3 个 (短题,说明)。说明统一为单行字符串或两行短句的二元组。返回说明对象供 p.claim。"""
    from evidence_parts import divider
    x,y,w,h=box
    n=len(items)
    if n not in (2,3) or not all(isfinite(v) for v in (*box,gap)) or min(x,y)<0 or gap<14 or x+w>p.content_limits[0]+.05 or y+h>p.content_limits[1]+.05:
        raise ValueError('需 2 或 3 列，检查版心与分隔线间距')
    width=(w-(n-1)*gap)/n
    if width<115:raise ValueError('栏位过窄，改用逐行对齐')
    counts=[]
    for title,detail in items:
        _single(title,width,20,True)
        rows=detail if isinstance(detail,(tuple,list)) else (detail,)
        if len(rows) not in (1,2):raise ValueError('说明最多两行')
        counts.append(len(rows))
        for s in rows:_single(s,width-6)
    if len(set(counts))!=1:raise ValueError('一行与两行说明分开编排，优先精简长项')
    if h<51+34*counts[0]+7:raise ValueError('原生行高不足，先换排法')
    columns=[]
    for i,(title,detail) in enumerate(items):
        u=x+i*(width+gap)
        if isinstance(detail,(tuple,list)) and len(detail)==1:detail=detail[0]
        label=p.text('group',title,u,y,width,center=True)
        note=p.text('body',detail,u+3,y+49,width-6,center=True)
        columns.append((label,note))
    for a,b in zip(columns,columns[1:]):
        divider(p,y,y+h,a,b,axis='x')
    return [b for a,b in columns]

def shared_plots(p,groups,specs,*,kind='scatter',box=None,condition=None,tail=None,
                 colors=None,labels=None,font='Microsoft YaHei',exception='图表使用统一中西文字体'):
    """2 至 3 幅同轴散点或趋势。groups 为组名到完整 (x,y) 对序列的有序字典，specs 为统一双轴。labels 可给同键的精确短读数。"""
    from composition import scatter
    from visual_data import trend
    from evidence_parts import divider
    if not isinstance(groups,dict) or len(groups) not in (2,3) or kind not in ('trend','scatter'):
        raise ValueError('需要可直接比较的 2 至 3 组散点或时间序列')
    if labels is not None and set(labels)!=set(groups):raise ValueError('题签和读数未对齐')
    if len(specs)!=2 or any(len(ax)!=4 or not ax[0].strip() for ax in specs):raise ValueError('横纵轴各给题名、两端与步长')
    count=len(groups)
    colors=colors or [p.colors['blue']]*count
    if len(colors)!=count:raise ValueError('每组指定一个颜色')
    for name,seq in groups.items():
        if not isinstance(name,str) or not name.strip() or not seq:raise ValueError('每个组都有名称和原始点')
        if labels is not None and (not isinstance(labels[name],str) or not labels[name].strip()):raise ValueError('读数不可缺')
    (x,y,w,h),notes=region(p,box=box,condition=condition,tail=tail)
    gap=22;cw=(w-(count-1)*gap)/count
    if cw<245 or h<243:raise ValueError('图幅不足，分到下一页或改共图加分组读数')
    for name in groups:
        _single(name+('   '+labels[name] if labels else ''),cw,20,True)
    all_items=[]
    for i,(name,seq) in enumerate(groups.items()):
        left=x+i*(cw+gap)
        title=name+('   '+labels[name] if labels else '')
        heading=p.text('group',title,left,y,cw,center=True)
        draw=trend if kind=='trend' else scatter
        g=draw(p,(left,y+43,cw,h-43),{name:seq},specs,font=font,exception=exception,palette=[colors[i]])
        g.chart.has_legend=False
        all_items.append((heading,g))
    for prev,nxt in zip(all_items,all_items[1:]):
        divider(p,y,y+h,prev,nxt,axis='x')
    return [sh for pair in all_items for sh in pair]+notes

def figure_keys(p,picture,breaks,items,*,y=None,end=None,gap=20):
    """对应原图左右分区。breaks 为在最终入稿图片实测的分界横坐标比例，例如 [0.68]。items 为同序 (短题,一行或两行说明)。返还说明对象。"""
    from evidence_parts import divider
    if picture.part is not p.slide.part or picture.shape_type!=13:
        raise ValueError('分区依据必须是本页实际图片对象')
    if not 1<=len(breaks)<=2 or len(items)!=len(breaks)+1:
        raise ValueError('两至三栏，一条边界分开相邻两项')
    limits=(0,*breaks,1)
    if any(type(v) not in (float,int) or not isfinite(v) for v in limits) or not all(b>a for a,b in zip(limits,limits[1:])):
        raise ValueError('边界应当从左至右严格递增并位于图内')
    if any(abs(v)>1e-5 for v in (picture.crop_left,picture.crop_top,picture.crop_bottom,picture.crop_right)) or picture.rotation:
        raise ValueError('请固定入稿像素和方向后再按图内比例定位')
    left=picture.left.pt;width=picture.width.pt
    baseline=picture.top.pt+picture.height.pt
    y=baseline+10 if y is None else y
    bottom=p.content_limits[1]-8 if end is None else end
    if gap<14 or y-baseline<5.35 or bottom>p.content_limits[1] or left<0 or left+width>p.content_limits[0]+.1:
        raise ValueError('说明不能覆盖原件或越出版心，请为分隔线和页脚留足间隙')
    columns=[]
    for i,(title,content) in enumerate(items):
        x=left+limits[i]*width+(gap/2 if i else 0)
        right=left+limits[i+1]*width-(gap/2 if i<len(items)-1 else 0)
        w=right-x
        if w<112:raise ValueError('原分区过窄，保留图号，改用侧边短注或另页放大')
        lines=(content,) if isinstance(content,str) else content
        if len(lines) not in (1,2) or bottom-y<50+len(lines)*34:raise ValueError('说明太长。先提取共用条件，或改用侧注')
        _single(title,w,20,True)
        for line in lines:_single(line,w-4)
        columns.append((x,w,title,lines[0] if len(lines)==1 else lines))
    objects=[]
    for x,w,title,lines in columns:
        heading=p.text('group',title,x,y,w,center=True)
        details=p.text('body',lines,x+2,y+44,w-4,center=True)
        objects.append((heading,details))
    for a,b in zip(objects,objects[1:]):divider(p,y,bottom,a,b,axis='x')
    return [b for a,b in objects]


def compare_groups(p,points,*,better,unit,condition,exclude=(),digits=1,axis=None,
                   box=None,font=None,exception=None):
    """两个或三个工况同尺度比方法。points 为 [工况名,方法,分数]，顺序由首个工况给定。以非评比参照作图时指定 exclude。先用 visual_data.group_bindings 拆成每图一项。每幅图下就近标明并列或最近对手。返回对象列表。"""
    from evidence_parts import divider
    from visual_data import rank_groups,category_data,compare_points,_range
    if not isinstance(unit,str) or not unit.strip() or not condition:
        raise ValueError('给共享指标、单位和范围，明确比较集合')
    data=list(points)
    cats,sets=category_data(data)
    if isinstance(exclude,str):raise ValueError('排除名单使用列表')
    exclude=tuple(exclude)
    ranks=rank_groups(data,better=better,exclude=exclude)
    if len(sets) not in (2,3) or type(digits)!=int or not 0<=digits<=6:raise ValueError('取两个或三个可比工况，核实有效位数')
    values=[v for k,c,v in data]
    if len(set(values))!=len(set(f'{v:.{digits}f}' for v in values)):
        raise ValueError('显示精度可能抹去排序差异，请提高精度或换用差值')
    scale=axis if axis is not None else _range(values)
    x,y,w,h=box or (34,118,892,382)
    col=(w-(len(sets)-1)*22)/len(sets)
    if min(x,y)<0 or x+w>p.content_limits[0]+.1 or y+h>p.content_limits[1]+.1 or h<325 or col<245:
        raise ValueError('比较区过窄，减少工况或另排')
    header=condition+'（'+unit+'，'+('越高越好' if better=='high' else '越低越好')+'）'
    _single(header,w-14)
    labels=[]
    for g in ranks:
        names='、'.join(g['best'])
        if len(g['best'])>1:
            label=names+'并列第一'
        else:
            gap=f"{g['margin']:.{digits}f}"
            if not float(gap):raise ValueError('差异显示为零，重新核对精度')
            label=names+' 比 '+'、'.join(g['next'])+(' 高 ' if better=='high' else ' 低 ')+gap+(' 个百分点' if '%' in unit or '％' in unit else '')
        _single(label,col-4)
        _single(g['group'],col,20,True)
        labels.append(label)
    lead=p.text('independent_condition',header,x+8.2,y,w-8.2)
    objects=[]
    for i,((name,line),text) in enumerate(zip(sets,labels)):
        left=x+(col+22)*i
        title=p.tag('section','dark_label',name,left,y+44,col)
        colors=['9EADB9' if c in exclude else 'CA541D' if c in ranks[i]['best'] else p.colors['blue'] for c in cats]
        chart=compare_points(p,(left+4,y+95,col-8,h-145),[[name,c,v] for c,v in zip(cats,line)],
                             axis=scale,digits=digits,horizontal=True,font=font,exception=exception,point_colors=colors)
        note=p.text('body',text,left+2,y+h-39,col-4,center=True,parent=title)
        objects.append((title,chart,note))
    for a,b in zip(objects,objects[1:]):divider(p,y+44,y+h,a,b,axis='x')
    return [lead]+[v for group in objects for v in group[1:]]



def paired_picture(p,rows,order,*,specs,variable,object_unit,condition,
                   missing='error',digits=1,box=None,show_values=True,font='Microsoft YaHei',
                   exception='图表使用统一中西文字体'):
    """同一批对象的均值轨迹与个人方向分组。可用 visual_data.change_classes 核算分组，chart_side 分别为 left、right。rows 是 (编号,时点,值)。specs 两轴，variable 为测量名称，object_unit 为人或件等。"""
    from visual_data import change_classes,compare_points,trend
    from evidence_parts import divider
    a=change_classes(rows,order,missing=missing)
    if not isinstance(variable,str) or not variable.strip() or not isinstance(object_unit,str) or not object_unit.strip():
        raise ValueError('缺测量名或计数单位')
    if not condition or type(digits)!=int or not 0<=digits<=6:
        raise ValueError('请交代比较条件，核对小数位')
    if any(type(t) not in (int,float) for t,v in a['means']):raise ValueError('时间轴必须是原始数值')
    n=a['n']
    if a['excluded']:condition+=f"。{len(a['excluded'])} {object_unit}因记录不全未纳入"
    x,y,w,h=box or (34,118,892,383)
    if min(x,y)<0 or x+w>p.content_limits[0]+.1 or y+h>p.content_limits[1]+.1 or w<750 or h<348:
        raise ValueError('需保留双图的轴标题、单位和底部说明')
    gap=24;cw=(w-gap)/2
    left=x;right=x+cw+gap
    def show(x):return f'{x:.{digits}f}'
    start,end=a['means'][0][1],a['means'][-1][1]
    if start!=end and show(start)==show(end):raise ValueError('端点经舍入后相等，先核显示精度')
    if a['net']['mean'] and not float(show(a['net']['mean'])):raise ValueError('非零差值显示为零，请提高精度')
    note1='均值由 '+show(start)+' 变为 '+show(end)
    c=a['net']
    note2=f"末次与首次相比，{c['up']} {object_unit}上升、{c['down']} {object_unit}下降"
    if c['tie']:note2+=f"、{c['tie']} {object_unit}持平"
    titles=[f'{variable}的均值',f'{n} {object_unit}的变化趋势']
    for title in titles:_single(title,cw,20,True)
    for text in [note1,note2]:_single(text,cw-6)
    _single(condition,w-14)
    lead=p.text('independent_condition',condition,x+8.2,y,w-8.2)
    objs=[]
    for i,xx in enumerate([left,right]):
        title=p.tag('section','dark_label',titles[i],xx,y+44,cw)
        area=(xx+4,y+97,cw-8,h-149)
        if i==0:
            g=trend(p,area,{variable:a['means']},specs,font=font,exception=exception,point_digits=digits if show_values else None)
            g.chart.has_legend=False
        else:
            pts=[[object_unit,k,len(v)] for k,v in a['classes'].items() if v]
            g=compare_points(p,area,pts,digits=0,horizontal=True,font=font,exception=exception)
        note=p.text('body',(note1,note2)[i],xx+2,y+h-39,cw-4,center=True,parent=title)
        objs.append((title,g,note))
    divider(p,y+44,y+h,*objs,axis='x')
    return [lead]+[obj for group in objs for obj in group[1:]]


def adjacent_pairs(points,*,compare):
    """把要贴在一起比较的对象放在系列位置。compare='series' 直接比较各系列，'categories' 对调分类与系列。使用完整数据。"""
    from visual_data import category_data
    cats,series=category_data(points)
    if compare not in ('series','categories'):raise ValueError('指明要紧挨着比较的是系列还是类别')
    if compare=='categories':
        return [[c,s,vs[i]] for i,c in enumerate(cats) for s,vs in series]
    return [[s,c,v] for s,vs in series for c,v in zip(cats,vs)]


def direct_order(points, *, order='source', by=None):
    """纯数据准备。order 为 source、high、low。多系列排序时 by 指明唯一参照系列。按同一排列返回全部 points。"""
    from visual_data import category_data
    cats,series=category_data(points)
    if order not in ('high','low','source'):raise ValueError('选择原顺序、从高到低或从低到高')
    if order=='source' and by is not None:raise ValueError('保留原序时无需排序依据')
    if order!='source':
        if by is None and len(series)>1:raise ValueError('多系列排序请用 by 指定排序依据，保持类别顺序一致')
        key=by if by is not None else series[0][0]
        if key not in dict(series):raise ValueError('排序系列缺失')
        indices=sorted(range(len(cats)),key=dict(series)[key].__getitem__,reverse=order=='high')
    else:indices=range(len(cats))
    return [[s,cats[i],vs[i]] for s,vs in series for i in indices]


def direct_bars(p,points,*,condition,order='source',by=None,reference=None,focus=(),
                colors=None,digits=1,axis=None,tail=None,box=None,horizontal=None,local_title=False,
                font='Microsoft YaHei',exception='图表使用统一中西文字体'):
    """整幅可编辑柱图。condition 写指标、单位和共用条件。无序类别比较选 order='high' 或 'low'。时点、等级或跨页对应保持 source。单系列 reference 为参照类别名，focus 为强调类别名列表。多系列仅按系列着色。横条仍按显示顺序查值。"""
    from visual_data import category_data,compare_points
    rows=direct_order(points,order=order,by=by)
    cats,series=category_data(rows)
    if not local_title and (not isinstance(condition,str) or not condition.strip()):raise ValueError('请说明指标和共同单位')
    if type(digits)!=int or not 0<=digits<=6:raise ValueError('核对标签精度')
    if not isinstance(focus,(list,tuple)) or len(focus)!=len(set(focus)) or not set(focus)<=set(cats):
        raise ValueError('强调项必须逐个列为真实类别名')
    if reference is not None and (reference not in cats or reference in focus):raise ValueError('参照与强调项分开指定')
    palette=None
    if focus or reference is not None:
        if len(series)!=1 or colors is not None:raise ValueError('多系列按系列同色，勿叠加类别色')
        palette={c:p.colors['red'] for c in focus}
        if reference is not None:palette[reference]='596879'
    if len(series)==2 and colors is None:
        base=p.colors['blue'].lstrip('#')
        colors=[''.join(f'{round(v*.49+130):02X}' for v in bytes.fromhex(base)),base]
    if horizontal is not None and type(horizontal)!=bool:raise ValueError('horizontal 应为布尔值')
    area,items=region(p,box=box,condition=condition,tail=tail)
    w,h=area[2:]
    n=len(series)
    longest=max(_span(k,14) for k in cats)
    number=max(_span(f'{v:.{digits}f}',14,True) for _,_,v in rows)
    if horizontal is None:
        horizontal=(max(longest+7,n*(number+9))*len(cats)>w-55 or longest>78) and h>=48+len(rows)*18
    g=compare_points(p,area,rows,axis=axis,digits=digits,horizontal=horizontal,colors=colors,
                     category_colors=palette,font=font,exception=exception)
    if len(rows)<=8:g.chart.plots[0].gap_width=105 if n==1 else 85
    return [g,*items]


def aligned_facts(p,items,*,box=(34,153,892,292),label_width=None):
    """并列的 2–4 行，items 为 (短题,单句) 列表。题签同宽，数字与条件一起保留。返回各行正文用于 claim。"""
    from evidence_parts import label_row
    x,y,w,h=box
    if not 2<=len(items)<=4 or len({k for k,v in items})!=len(items):raise ValueError('2 至 4 个不重复的对应项')
    if not all(isfinite(v) for v in box) or min(x,y)<0 or h<59*len(items) or x+w>p.content_limits[0]+.1 or y+h>p.content_limits[1]+.1:raise ValueError('检查各行净空和版心')
    lw=label_width if label_width is not None else max(128,36+max(_span(k,20,True) for k,v in items))
    if not isfinite(lw) or lw>w*.42:raise ValueError('共用单位提到题外，题签改用对象短名')
    for k,v in items:
        _single(k,lw-8,20,True)
        _single(v,w-lw-44)
    pitch=min(104,h/len(items))
    y0=y+(h-(len(items)-1)*pitch-38)*.5
    return [label_row(p,k,v,x,y0+i*pitch,w,label_width=lw,gap=15)[1] for i,(k,v) in enumerate(items)]


def paired_readouts(rows, *, left, right, unit, digits=2):
    """以同一方向比较两种条件下的 2–3 项。rows 为 [(指标名,左原值,右原值)]。仅同单位、同分母定义且可相减时使用。返回可交 comparison_rows 的 records 及同源差值明细。差由未舍入原值计算。"""
    from decimal import Decimal,ROUND_HALF_UP
    from visual_data import _finite,_label
    for s in (left,right,unit):_label(s)
    if left==right or type(digits)!=int or not 0<=digits<=5:raise ValueError('核对条件与精度')
    if any(ch in unit for ch in ('%','％','百分比','百分点','‰')):raise ValueError('比率与百分点分开，核对分母后另排')
    rows=list(rows)
    if not 2<=len(rows)<=3 or len({k for k,a,b in rows})!=len(rows):raise ValueError('用二到三个唯一指标名')
    records=[];checks=[]
    def fmt(v,precision):
        r=v.quantize(Decimal(1).scaleb(-precision),rounding=ROUND_HALF_UP)
        if v and not r:raise ValueError('非零值会显示为零，增加显示精度或换单位')
        return format(r if r else abs(r),'f').replace('-','−')
    for k,a,b in rows:
        _label(k)
        if not _finite(a) or not _finite(b):raise ValueError('两个条件均须有可比原值')
        x,y=Decimal(str(a)),Decimal(str(b))
        diff=y-x
        precision=0 if type(a)==type(b)==int else digits
        a1,b1=fmt(x,precision),fmt(y,precision)
        if diff and a1==b1:raise ValueError('端点显示相同，增加精度')
        detail=f'{left} {a1}，{right} {b1}'
        value=('+' if diff>0 else '')+fmt(diff,precision)+' '+unit
        records.append(dict(condition=k,detail=detail,value=value))
        checks.append(dict(key=k,original=[a,b],direction=[left,right],unit=unit,delta=str(diff),rounded=Decimal(a1.replace('−','-'))+Decimal(fmt(diff,precision).replace('−','-'))!=Decimal(b1.replace('−','-'))))
    return records,checks


def figure_rows(p,picture,breaks,items,*,right=None,gap=20):
    """给原图上下分区配右侧同高短注。breaks 为最终入稿图的纵向分界比例。items 从上到下为 (短题, 一行文字或两行元组)。返回给 claim 的正文对象。"""
    if picture.part is not p.slide.part or picture.shape_type!=13:
        raise ValueError('必须使用本页实际图片')
    if any(abs(v)>1e-5 for v in (picture.crop_left,picture.crop_top,picture.crop_bottom,picture.crop_right)) or picture.rotation or picture._element.xpath('.//a:xfrm[@flipV="1" or @flipH="1" or @flipV="true" or @flipH="true"]'):
        raise ValueError('先确定最终方向和裁区，再量分界比例')
    limits=(0,*breaks,1)
    if not 2<=len(items)<=4 or len(limits)!=len(items)+1 or any(type(v) not in (int,float) or not isfinite(v) for v in limits) or any(b<=a for a,b in zip(limits,limits[1:])):
        raise ValueError('从上到下给两至四个区域，分界比例严格递增且位于图内')
    end,bottom=p.content_limits
    if right is None:right=end-34
    left=picture.left.pt+picture.width.pt+gap
    top=picture.top.pt
    w=right-left
    h=picture.height.pt
    if not all(isfinite(v) for v in (right,gap)) or gap<14 or w<155 or right>end or top<0 or picture.left.pt<0 or top+h>bottom+.05:
        raise ValueError('图和说明应在版心内，图片右侧预留说明空间')
    rows=[]
    for i,(title,text) in enumerate(items):
        lines=(text,) if isinstance(text,str) else tuple(text)
        if not 1<=len(lines)<=2:raise ValueError('一行短题，最多两行证据。长条件移到图上方')
        _single(title,w-16,20,True)
        for line in lines:_single(line,w-16)
        height=37+40+34*(len(lines)-1)
        available=h*(limits[i+1]-limits[i])
        if available<height+12:raise ValueError('分区太矮。相邻行确属同一命题时合并，或另页放大')
        y=top+h*limits[i]+(available-height)/2
        rows.append((title,lines[0] if len(lines)==1 else lines,y))
    result=[]
    for title,text,y in rows:
        label=p.text('group',title,left,y,w,center=False)
        result.append((label,p.text('body',text,left,y+37,w,center=False)))
    from evidence_parts import divider
    for a,b in zip(result,result[1:]):divider(p,left,right,a,b)
    return [text for label,text in result]
