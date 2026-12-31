"""Native charts backed by a single ordered data source."""

from math import ceil, floor, isfinite, log10
import re

from evidence_parts import bars, _text_span
from pptx.dml.color import RGBColor
from pptx.util import Pt

def _finite(x):
    return type(x) in (int,float) and isfinite(x)

def _label(s):
    if not isinstance(s,str) or not s.strip() or s!=s.strip() or s.startswith('='):
        raise ValueError('需要不重复且非空的原文标签，不能用公式')
    return s

def category_data(points):
    """把完整的 [系列,类别,原值] 列表按首见类别对齐。仅绑定部分点时请另传完整数据。"""
    data={}
    cats=[]
    for name,cat,v in points:
        row=data.setdefault(_label(name),{})
        if _label(cat) in row or not _finite(v):
            raise ValueError(f'{name}/{cat} 重复或缺测，先核实原值，勿补零')
        if cat not in cats:cats.append(cat)
        row[cat]=v
    if not data:raise ValueError('无可用类别')
    for name,row in data.items():
        if set(row)!=set(cats):raise ValueError(f'{name} 缺少类别 {set(cats)-set(row)}')
    return cats,[(s,[row[k] for k in cats]) for s,row in data.items()]

def points_from_cells(cells,*,percent=False):
    """同单位原表转图。行名作类别，列名作系列。percent=True 把 5% 转为 5，不重新计算。"""
    points=[]
    for row,col,s in cells:
        raw=str(s).strip().replace('−','-').replace('％','%')
        if not re.fullmatch(r'[+-]?(?:\d+(?:\.\d+)?|\.\d+)%?',raw) or raw.endswith('%')!=percent:
            raise ValueError(f'{row}/{col} 单位不符或含复合值，保留原表')
        points.append([col,row,float(raw.rstrip('%'))])
    category_data(points)
    return points

def _range(values):
    low=min(0,min(values));high=max(0,max(values))
    if high==low:return 0,1,.25
    target=(high-low)/5
    power=10**floor(log10(target))
    step=next(s for s in (1,2,2.5,5,10) if s*power>=target)*power
    pad=.115*(high-low)
    a=floor((low-pad)/step) if low<0 else 0
    b=ceil((high+pad)/step) if high>0 else 1
    return tuple(float(f'{n:.12g}') for n in (a*step,b*step,step))

def compare_points(p,box,points,*,axis=None,digits=2,horizontal=False,colors=None,point_colors=None,category_colors=None,
                   font=None,exception=None):
    """同单位分类比较。单系列用 category_colors={类别名:颜色} 标注，不按横条存储顺序改色。box 为 x,y,w,h。points 给全组数据，axis 可传 (下限,上限,步长)。返回原生图。"""
    cats,series=category_data(points)
    x,y,w,h=box
    if min(x,y)<0 or x+w>p.content_limits[0]+.05 or y+h>p.content_limits[1]+.05:
        raise ValueError('图超出可用版心')
    if len(series)>4 or type(digits)!=int or not 0<=digits<=6:raise ValueError('检查系列数与有效位')
    if category_colors is not None:
        if not isinstance(category_colors,dict) or not category_colors or point_colors is not None or len(series)!=1 or not set(category_colors)<=set(cats):
            raise ValueError('单系列按原类别名称配色。不得混入未知对象或同时给两套颜色。')
        base=colors[0] if colors else p.colors['blue']
        point_colors=[category_colors.get(c,base) for c in cats]
    values=[v for _,line in series for v in line]
    fmt='0'+('.'+'0'*digits if digits else '')
    def show(v):return f'{v:.{digits}f}'
    if any(v and not float(show(v)) for v in values):
        raise ValueError('非零读数会显示为零，请提高精度或换单位')
    if len(set(map(show,values)))!=len(set(values)):
        raise ValueError('不同读数舍入后相同，请提高精度或给出区分读数的差值')
    if colors is not None and len({str(c).lower() for c in colors[:len(series)]})!=len(series):
        raise ValueError('核对系列与色义的一一对应')
    legend=sum(28+_text_span(k,14,False) for k,_ in series)
    if len(series)>1 and legend>w-12:raise ValueError('图例占位过大，改短标签或分图')
    if not horizontal and any('\n' in c for c in cats):
        if h<195 or any(c.count('\n')>1 or any(not line.strip() for line in c.split('\n')) for c in cats):
            raise ValueError('类别名只允许另起一行短注，核对图高和行数')
    if horizontal:
        if h < 48+len(values)*18 or max(_text_span(s,14,False) for s in cats)>w*.43:
            raise ValueError('横条图太密，减少并列项或扩大图幅')
    elif max(max(_text_span(line,14,False) for s in cats for line in s.split("\n")),
             len(series)*(max(_text_span(show(v),14,True) for v in values)+6))*len(cats)>w-45:
        raise ValueError('数值或横轴标签将挤在一起，改横条、扩大图幅或按问题拆分')
    lo,hi,step=axis if axis is not None else _range(values)
    if not all(_finite(v) for v in (lo,hi,step)) or step<=0 or (hi-lo)/step>12:
        raise ValueError('检查量程和刻度密度')
    if lo>0 or hi<=0 or min(values)<lo or max(values)>hi:raise ValueError('柱图量程须包含零和所有读数')
    palette=colors or [p.colors['blue'],'D07826','308277','86599B']
    g=bars(p,box,cats,series,lower=lo,upper=hi,step=step,fmt=fmt,horizontal=horizontal,
           colors=palette,font=font,exception=exception,point_colors=point_colors)
    g.chart.plots[0].data_labels.font.bold=True
    g.chart.plots[0].gap_width=90
    if lo<0:g.chart.category_axis.format.line.width=Pt(1.5)
    return g

def _point_values(chart,series,specs,width,height,digits):
    """Short, well-separated XY trajectories only. Leave time geometry and caches unchanged."""
    from decimal import Decimal, ROUND_HALF_UP
    if len(series)!=1 or type(digits)!=int or not 0<=digits<=4:return False
    pts=next(iter(series.values()))
    if not 3<=len(pts)<=10 or any(y is None for x,y in pts):return False
    (_,lo,hi,_),(_,bottom,top,_)=specs
    visible=[]
    for x,y in pts:
        text=format(Decimal(str(y)).quantize(Decimal(1).scaleb(-digits),rounding=ROUND_HALF_UP),'f')
        if y and Decimal(text)==0:return False
        visible.append(text)
    if len(set(visible))!=len({y for x,y in pts}):return False
    widths=[_text_span(t,14,False) for t in visible]
    for i,((x,y),(xx,yy)) in enumerate(zip(pts,pts[1:])):
        dx=(xx-x)/(hi-lo)*(width-90)
        if dx<(widths[i]+widths[i+1])/2+6:return False
        if abs(yy-y)/(top-bottom)*(height-57)>.72*dx:return False
    if min(top-y for _,y in pts)/(top-bottom)*(height-55)<11:return False
    from pptx.oxml.xmlchemy import OxmlElement
    sc=chart._chartSpace.xpath('.//c:scatterChart')[0]
    def tag(node,key,**attrs):
        elem=OxmlElement(key)
        for k,v in attrs.items():elem.set(k,v)
        node.append(elem)
        return elem
    labels=OxmlElement('c:dLbls')
    tag(labels,'c:numFmt',formatCode='0'+('.'+'0'*digits if digits else ''),sourceLinked='0')
    props=tag(labels,'c:txPr')
    tag(props,'a:bodyPr')
    tag(props,'a:lstStyle')
    font=tag(tag(tag(props,'a:p'),'a:pPr'),'a:defRPr',sz='1400')
    tag(tag(font,'a:solidFill'),'a:srgbClr',val='202A35')
    for key in ('latin','ea','cs'):
        tag(font,'a:'+key,typeface=chart.font.name or 'Microsoft YaHei')
    tag(labels,'c:dLblPos',val='t')
    for k in ['showLegendKey','showVal','showCatName','showSerName','showPercent','showBubbleSize']:
        tag(labels,'c:'+k,val='1' if k=='showVal' else '0')
    # WPS centers the first label on the vertical axis. Reserve an actual
    # gap after numeric ticks without moving any point or changing the scale.
    axis=chart._chartSpace.xpath('.//c:valAx')[1]
    nf=axis.xpath('./c:numFmt')
    if not nf:return False
    code=nf[0].get('formatCode','')
    if not re.fullmatch(r'0(?:\.0+)?',code):return False
    if max(widths)>42:return False
    nf[0].set('formatCode',code+'"\u2002\u2002\u2002"')
    chart.value_axis.format.line.fill.background()
    sc.xpath('./c:axId')[0].addprevious(labels)
    return True


def trend(p,box,series,specs,*,font='Microsoft YaHei',exception='图表使用统一中西文字体',
          palette=None,show_markers=None,max_gap=None,line_styles=None,point_digits=None,marks=None):
    """数值折线。series 名称到 [(x,y),...]，缺测写 None。marks={系列名:[x,...]} 突出指定实测点。point_digits 可为 0 至 4，单条短曲线且读数能排开时标值。specs 横纵各 (轴名含单位,下限,上限,步长)。"""
    from composition import scatter
    from pptx.enum.chart import XL_MARKER_STYLE
    from pptx.oxml.xmlchemy import OxmlElement
    if max_gap is not None and (not _finite(max_gap) or max_gap<=0):raise ValueError('max_gap 为相邻点允许的最大横轴间距')
    if not series or len(series)>4:raise ValueError('每图 1 到 4 条曲线')
    rows={}
    for k,seq in series.items():
        _label(k)
        line=[]
        for x,y in seq:
            if not _finite(x) or (y is not None and not _finite(y)) or (line and x<=line[-1][0]):
                raise ValueError(f'{k} 横坐标须严格递增；缺测用 None')
            if max_gap and line and x-line[-1][0]>max_gap and y is not None and line[-1][1] is not None:
                raise ValueError(f'{k} 在 {line[-1][0]} 至 {x} 之间缺记录，请按原采样计划显式标出缺测')
            line.append((x,y))
        if sum(y is not None for x,y in line)<2:raise ValueError('至少两个有效点才可读趋势')
        rows[k]=line
    from pptx.enum.dml import MSO_LINE_DASH_STYLE as Line
    styles={'solid':Line.SOLID,'dash':Line.DASH,'long_dash':Line.LONG_DASH,'dash_dot':Line.DASH_DOT}
    if line_styles is None:
        line_styles=['solid','dash','long_dash','dash_dot'][:len(rows)] if max(map(len,rows.values()))<=22 and not any(y is None for seq in rows.values() for _,y in seq) else ['solid']*len(rows)
    if len(line_styles)!=len(rows) or any(s not in styles for s in line_styles):
        raise ValueError('按系列次序指定 solid、dash、long_dash 或 dash_dot')
    colors=palette or [p.colors['blue'],'D07826','308277','86599B']
    chart_shape=scatter(p,box,rows,specs,font=font,exception=exception,palette=colors,_lines=True,marks=marks)
    chart=chart_shape.chart
    # Draw actual gaps. Smooth interpolation would invent extrema.
    for i,(ser,seq) in enumerate(zip(chart.series,rows.values())):
        ser.format.line.color.rgb=RGBColor.from_string(colors[i])
        ser.format.line.width=Pt(2.3)
        ser.smooth=False
        if line_styles[i]!='solid':ser.format.line.dash_style=styles[line_styles[i]]
        isolated=[j for j,(_,v) in enumerate(seq) if v is not None and
                  (j==0 or seq[j-1][1] is None) and (j+1==len(seq) or seq[j+1][1] is None)]
        if show_markers is False or (show_markers is None and len(seq)>22):
            ser.marker.style=XL_MARKER_STYLE.NONE
            for j in isolated:
                if marks and any(v in marks.get(ser.name,()) for v in (seq[j][0],seq[j])):continue
                marker=ser.points[j].marker
                marker.style=XL_MARKER_STYLE.CIRCLE
                marker.size=7
                marker.format.fill.solid()
                marker.format.fill.fore_color.rgb=RGBColor.from_string(colors[i])
    base=chart._chartSpace.xpath('.//c:chart')[0]
    old=base.xpath('./c:dispBlanksAs')
    if old:old[0].set('val','gap')
    else:
        node=OxmlElement('c:dispBlanksAs');node.set('val','gap')
        base.insert_element_before(node,'c:showDLblsOverMax','c:extLst')
    if len(rows)==1:chart.has_legend=False
    if point_digits is not None:
        if type(point_digits)!=int or not 0<=point_digits<=4:
            raise ValueError('曲线读数位数需为 0 至 4')
        if not _point_values(chart,rows,specs,box[2],box[3],point_digits):
            print('曲线过密、标签可能被截断或精度不足，不自动标值。请保留关键原值或换图。')
    return chart_shape

def increment_balance(*,reference,total,after,reference_after=None):
    """Amounts in one unit, as decimal strings. Rates are fractions, not percent points.

    Compare an initially larger total before and after a change. Omit the adjusted
    reference when unavailable. A negative saving or an overshoot is meaningful.
    """
    from decimal import Decimal, Context, localcontext
    def amount(v):
        if not isinstance(v,str) or not re.fullmatch(r'[0-9]{1,14}(?:[.][0-9]{1,12})?',v):
            raise ValueError('请用相同单位的非负十进制字符串。缺少调整后的对照值时省略 reference_after')
        return Decimal(v)
    base,start,end=map(amount,(reference,total,after))
    if start<=base:raise ValueError('total 必须大于 reference，否则不能计算 offset_rate')
    with localcontext(Context(prec=32)):
        extra=start-base
        saved=start-end
        return dict(extra=extra,saved=saved,total_rate=saved/start,offset_rate=saved/extra,
                    gap=end-base,matched_gap=None if reference_after is None else end-amount(reference_after))


def difference_points(target,controls,*,unit):
    """一项与多个参照之差。target=(名称,十进制原值文本)，controls 为同格式列表，unit 为共同单位，百分数按 75.3 传。"""
    from decimal import Decimal
    if not isinstance(unit,str) or not unit.strip() or unit!=unit.strip() or any(c in unit for c in '％‰\n\r') or ('%' in unit and unit!='%'):
        raise ValueError('只提供一个共同单位，百分数请使用 %')
    if not isinstance(controls,(list,tuple)) or not 2<=len(controls)<=6:
        raise ValueError('一项对 2 至 6 个不同参照，单个差值直接标读数')
    names=set()
    rows=[]
    for name,s in (target,*controls):
        if _label(name) in names or not isinstance(s,str) or not re.fullmatch(r'[+−-]?(?:0|[1-9][0-9]*)(?:\.[0-9]{1,6})?',s):
            raise ValueError('对象名须唯一，原值只写十进制数字，保留原文精度')
        names.add(name)
        v=Decimal(s.replace('−','-'))
        if len(v.as_tuple().digits)>14:raise ValueError('有效位过多，先换单位')
        rows.append((name+'  '+s+('' if unit=='%' else ' ')+unit,v))
    title=rows[0][0]+'  − 各组读数（'+('百分点' if unit=='%' else unit)+'）'
    return [[title,label,float(rows[0][1]-val)] for label,val in rows[1:]]

def difference_plot(p,box,target,controls,*,unit,axis=None,digits=None,font=None,exception=None):
    """按 difference_points 的同一组参数绘制原生横条和题签。返回图形对象，由调用方 p.claim。只用于同量纲、同指标的算术差。"""
    from decimal import Decimal
    pts=difference_points(target,controls,unit=unit)
    x,y,w,h=box
    if _text_span(pts[0][0],19,True)>w-24 or h<175:raise ValueError('给图题和条形留出完整空间')
    precision=max(-Decimal(str(t[2])).normalize().as_tuple().exponent for t in pts)
    if digits is None:digits=max(0,precision)
    if type(digits)!=int or digits<precision:raise ValueError('不能隐去由原值算出的差异')
    shape=compare_points(p,(x,y+52,w,h-52),pts,axis=axis,digits=digits,horizontal=True,
                         font=font,exception=exception)
    p.tag('section','dark_label',pts[0][0],x,y,w)
    return shape


def endpoint_readings(series,key,start,end,labels,*,digits=2,unit=''):
    """从 trend 同源序列取指定两点及净差，供 readings 直接排成三项。用原值相减后再舍入。"""
    from decimal import Decimal,ROUND_HALF_UP
    if key not in series or not all(_finite(v) for v in (start,end)) or start>=end:
        raise ValueError('确认系列和起止横坐标')
    if not isinstance(labels,(tuple,list)) or len(labels)!=3 or len({_label(s) for s in labels})!=3:
        raise ValueError('依次给出起点、终点和净变化的三个不同标签')
    if type(digits)!=int or not 0<=digits<=6 or not isinstance(unit,str):
        raise ValueError('复核精度和单位')
    row={}
    prev=None
    for x,y in series[key]:
        if not _finite(x) or (prev is not None and x<=prev) or not (_finite(y) or y is None):
            raise ValueError('横坐标须严格递增，缺测值需标为 None')
        row[x]=y
        prev=x
    if row.get(start) is None or row.get(end) is None:
        raise ValueError('起止读数缺测或不存在，不能替用邻点')
    a,b=map(lambda t:Decimal(str(row[t])),(start,end))
    step=Decimal(1).scaleb(-digits)
    def show(x,signed=False):
        v=x.quantize(step,rounding=ROUND_HALF_UP)
        if x and not v:raise ValueError('显示精度不足以辨认变化，先换单位或调整小数位')
        return ('+' if signed and v>0 else '')+format(v if v else abs(v),'f')+((' ' if unit!='%' else '')+unit if unit else '')
    if b.quantize(step,rounding=ROUND_HALF_UP)-a.quantize(step,rounding=ROUND_HALF_UP)!=(b-a).quantize(step,rounding=ROUND_HALF_UP):
        import warnings
        warnings.warn('净差按原值相减再舍入，与显示值直接相减不同。请增加精度或在图旁交代。',stacklevel=2)
    if unit=='%' and '%' in labels[2]:
        raise ValueError('百分数净差使用百分点')
    values=[show(a),show(b),show(b-a,True)]
    if unit=='%':values[-1]=values[-1][:-1]+' 个百分点'
    if a!=b and values[0]==values[1]:raise ValueError('两端舍入后重合，请增加显示精度')
    return list(zip(labels,values))


def paired_steps(rows, order, *, missing='error'):
    """一人或一个对象一编号。rows 每行 (编号,时点,实测值)，order 显式给比较时点。返回原单位均值、逐对净差、相邻区间与全程同向对象。缺测默认报错，missing='complete' 只用完整组并列出排除项。"""
    from decimal import Decimal
    from collections import Counter
    def key(v):
        if type(v) not in (str,int,float) or (type(v)==float and not isfinite(v)) or (isinstance(v,str) and not v.strip()):
            raise ValueError('编号和时点必须非空且可区分')
        return v
    if missing not in ('error','complete'):raise ValueError('缺测仅支持 error / complete')
    order=[key(v) for v in order]
    if len(order)<2 or len(set(order))!=len(order) or len(set(map(str,order)))!=len(order):
        raise ValueError('比较时点至少两个，含义和显示都不能重复')
    chosen=set(order);by={};obs=set();outside=0
    for ident,t,value in rows:
        ident=key(ident);t=key(t)
        if (ident,t) in obs:raise ValueError('同一对象在同一时点有多条记录，请明确如何合并这些记录')
        obs.add((ident,t))
        if t not in chosen:
            outside+=1
            continue
        g=by.setdefault(ident,{})
        if value is None:continue
        if not _finite(value):raise ValueError('原值必须为有限数字，明确缺测用 None')
        g[t]=Decimal(str(value))
    if len(set(map(str,by)))!=len(by):raise ValueError('编号转为文字后相同，请统一编码')
    excluded=[i for i,g in by.items() if set(g)!=chosen]
    if excluded and missing=='error':raise ValueError(f'{len(excluded)} 组不完整。核实缺测或选 complete 并披露排除数')
    good={i:g for i,g in by.items() if set(g)==chosen}
    if not good:raise ValueError('没有完整配对')
    def avg(values):
        result=float(sum(values,Decimal(0))/len(good))
        if not isfinite(result):raise ValueError('均值超出浮点范围')
        return result
    def compare(a,b):
        d={i:g[b]-g[a] for i,g in good.items()}
        signs={i:int(v>0)-int(v<0) for i,v in d.items()}
        counts=Counter(signs.values())
        values=[(i,float(v)) for i,v in d.items()]
        if not all(isfinite(x) for _,x in values):raise ValueError('差值超出浮点范围')
        return dict(start=a,end=b,up=counts[1],down=counts[-1],tie=counts[0],
                    mean=avg(d.values()),delta=values)
    steps=[compare(a,b) for a,b in zip(order,order[1:])]
    totals={k:sum(s[k] for s in steps) for k in ('up','down','tie')}
    seq={i:[g[b]-g[a] for a,b in zip(order,order[1:])] for i,g in good.items()}
    return dict(n=len(good),ids=list(good),excluded=excluded,other_rows=outside,
                means=[(t,avg(g[t] for g in good.values())) for t in order],
                net=compare(order[0],order[-1]),steps=steps,comparisons=totals,
                all_up=[i for i,v in seq.items() if min(v)>0],
                all_down=[i for i,v in seq.items() if max(v)<0],
                all_tie=[i for i,v in seq.items() if not any(v)])


def rank_groups(points, *, better, exclude=()):
    """同一指标各工况的第一名和最近对手。完整 [工况,方法,值] 交叉表，better='high' 或 'low'，不参评的方法列入 exclude。并列全保留。"""
    from decimal import Decimal
    if better not in ('high','low') or isinstance(exclude,str):raise ValueError('指定优劣方向及非参评对象列表')
    cats,sets=category_data(points)
    skip=set(exclude)
    if skip-set(cats) or len(set(cats)-skip)<2:raise ValueError('参照名称有误或比较对象不足')
    result=[]
    for name,line in sets:
        scores={c:Decimal(str(v)) for c,v in zip(cats,line) if c not in skip}
        levels=sorted(set(scores.values()),reverse=better=='high')
        first=[c for c,s in scores.items() if s==levels[0]]
        second=[c for c,s in scores.items() if len(levels)>1 and s==levels[1]]
        gap=float(abs(levels[0]-levels[1])) if len(levels)>1 else None
        if gap is not None and not isfinite(gap):raise ValueError('差值超出范围')
        result.append(dict(group=name,best=first,score=float(levels[0]),next=second,
                           next_gap=gap,margin=0 if len(first)>1 else gap))
    return result



def group_bindings(points,*,scale):
    """为 compare_groups 的每幅原生图拆出单独的提纲绑定。返回 {工况: {points,need,scale_group,chart_side?}}，给每项另写真实问题、主张和来源。"""
    if not isinstance(scale,str) or not scale.strip():
        raise ValueError('共同比例尺需有名称')
    pts=list(points)
    cats,sets=category_data(pts)
    if len(sets) not in (2,3):raise ValueError('同页两到三个工况')
    if len({label_key(a).casefold() for a,line in sets})!=len(sets):
        raise ValueError('组名需要能唯一定位')
    result={}
    for i,(name,line) in enumerate(sets):
        entry=dict(points=[[name,c,v] for c,v in zip(cats,line)],need=['chart'],scale_group=scale)
        if len(sets)==2:entry['chart_side']=('left','right')[i]
        result[name]=entry
    return result



def change_classes(rows,order,*,missing='error'):
    """离散时点的严格方向。净增且每步都增加、净增但不连续、首尾持平、净降但不连续、每步都下降互斥。至少三个时点。"""
    s=paired_steps(rows,order,missing=missing)
    if len(s['steps'])<2:raise ValueError('两点不能区分全程与首尾')
    classes={'每步都升':[],'净升但未连升':[],'首尾持平':[],'净降但未连降':[],'每步都降':[]}
    up,down=set(s['all_up']),set(s['all_down'])
    for i,d in s['net']['delta']:
        name=('每步都升' if i in up else '每步都降' if i in down else
              '净升但未连升' if d>0 else '净降但未连降' if d<0 else '首尾持平')
        classes[name].append(i)
    s['classes']=classes
    return s



def paired_differences(table, *, groups, references, unit):
    """两种条件下两个对象分别对两项参照。table 是标题行、两行参照、两行目标的三列原生表原文。
    groups 为两列的短名，references 为前两行参照的短名。结果给提纲 cells 和 points。
    正负一律按目标减参照。百分数按 75.3 传，差的单位为百分点。"""
    from decimal import Decimal
    if not isinstance(table,(list,tuple)) or len(table)!=5 or any(not isinstance(row,(list,tuple)) or len(row)!=3 for row in table):
        raise ValueError('三列，栏目行、两行参照、两行待比较的对象')
    def labels(seq,n):
        if not isinstance(seq,(list,tuple)) or len(seq)!=n or len({_label(k) for k in seq})!=n or any(re.search(r'[\n\r\t\v]',k) for k in seq):
            raise ValueError('给出与原表同序的独立标签')
    labels(table[0],3)
    labels([row[0] for row in table[1:]],4)
    labels(groups,2);labels(references,2)
    tags=[g+r for g in groups for r in references]
    labels(tags,4)
    values=[list(row) for row in table]
    points=[]
    for target in values[3:]:
        for j in [1,2]:
            computed=difference_points((target[0],target[j]),[(row[0],row[j]) for row in values[1:3]],unit=unit)
            for k,(_name,_label_text,v) in enumerate(computed):
                if unit=='%' and not all(0<=Decimal(s.replace('−','-'))<=100 for s in (target[j],values[k+1][j])):
                    raise ValueError('比例按 0 至 100 的百分数给原值')
                if Decimal(str(v))!=Decimal(target[j].replace('−','-'))-Decimal(values[k+1][j].replace('−','-')):
                    raise ValueError('图表值不足以保留原精度，请先换单位')
                points.append([target[0],tags[2*(j-1)+k],v])
    places=max(0,*[-Decimal(str(v)).normalize().as_tuple().exponent for _,_,v in points])
    cells=[[row[0],values[0][j],row[j]] for row in values[1:] for j in (1,2)]
    return dict(cells=cells,points=points,digits=places,unit='百分点' if unit=='%' else unit)




def sample_pair(groups,*,scale):
    """整数原始记录。同批样本两个统计量，生成并列图的两份证据字段。排除缺失由制作者按任务定义处理。"""
    if not isinstance(groups,dict) or len(groups)<2:
        raise ValueError('至少两组有效数据')
    _label(scale)
    rows=[]
    for key,vs in groups.items():
        if not isinstance(vs,(list,tuple)) or not vs or any(type(x)!=int or abs(x)>10**12 for x in vs):
            raise ValueError('每组提供已筛选的有值整数，缺失不得补零')
        v=sorted(vs)
        n=len(v)
        rows.append([key,n,sum(v),v[(n-1)//2],v[n//2]])
    return [dict(scale_group=scale,chart_side=side,need=['chart'],
            points=sample_points(rows,stat),sample_basis=[r[:] for r in rows],sample_stat=stat)
            for side,stat in [('left','均值'),('right','中位数')]]


def sample_points(rows,stat):
    """按类别、个数、和、居中二值复核两种读数。奇数个重复居中项。"""
    from fractions import Fraction
    if stat not in ('均值','中位数') or not isinstance(rows,list) or len(rows)<2:
        raise ValueError('需要同组统计量及依据')
    seen=set()
    result=[]
    for r in rows:
        if not isinstance(r,list) or len(r)!=5:
            raise ValueError('每组给出名称、样本数、总和和两个居中项')
        key,n,total,a,b=r
        if any(c in _label(key) for c in '\n\r\t') or key in seen:
            raise ValueError('用不同的单行组名')
        seen.add(key)
        if any(type(x)!=int for x in r[1:]) or n<1 or a>b or (n%2 and a!=b) or (n==1 and total!=a) or (n==2 and total!=a+b):
            raise ValueError('检查整数观测的数量与中间值')
        if max(abs(a),abs(b))>10**12 or abs(total)>n*10**12:
            raise ValueError('原值超出范围')
        if stat=='均值':
            y=Fraction(total,n)
            tip=f'{total}÷{n}'
        else:
            y=Fraction(a+b,2)
            tip=str(a) if n%2 else f'{a}、{b}'
        result.append([stat,key+'\n'+tip,float(y)])
    category_data(result)
    return result

def label_key(text):
    # Fold width and whitespace without flattening exponents or subscripts.
    return ''.join(chr(ord(c)-0xFEE0) if '！'<=c<='～' else c
                   for c in text.replace('−','-') if not c.isspace())


def contrast(panels,baseline,target,*,overall=None):
    """各组按 target − baseline 计算差值，标出方向与总体不同或随条件反转的项。
    panels 与 paired_bars 同型。百分数按 75.3 输入得百分点。符号不说明显著性或优劣。
    panels 传入 [(条件名,{系列名:{类别:数值}}), ...]。"""
    from decimal import Decimal
    import math
    if not panels or baseline==target:raise ValueError('指定不同的目标和参照')
    diffs={}
    against={}
    for title,series in panels:
        if title in diffs or not all(k in series for k in (baseline,target)):
            raise ValueError('情境名必须唯一，且都含目标与参照')
        a,b=series[baseline],series[target]
        if not a or set(a)!=set(b) or (overall is not None and overall not in a):
            raise ValueError('同一情境需覆盖相同对象和总体，缺测不能补零')
        row={}
        for k in a:
            if any(type(v) not in (int,float,Decimal) or not math.isfinite(v) for v in (a[k],b[k])):
                raise ValueError('差值需要有限数值')
            row[k]=Decimal(str(b[k]))-Decimal(str(a[k]))
        diffs[title]=row
        if overall is not None:against[title]=[k for k,v in row.items() if row[overall]*v<0]
    common=set.intersection(*(set(row) for row in diffs.values()))
    reverse=[k for k in next(iter(diffs.values())) if k in common and
             min(row[k] for row in diffs.values())<0<max(row[k] for row in diffs.values())]
    return dict(delta=diffs,against_overall=against,reversed=reverse)
