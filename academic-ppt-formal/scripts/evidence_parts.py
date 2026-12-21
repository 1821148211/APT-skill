"""Composable native evidence parts for rich_deck.Page. Layout and scientific meaning stay with the author."""
import math
from decimal import Decimal
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from rich_deck import C, PROFILE, paint
from template_guard import interval
from copy import deepcopy



def axis_positions(values, start, end, *, domain=None, log=False):
    """Map numeric points onto shared plot centres in pt, preserving input order."""
    vals = tuple(float(x) for x in values)
    if not vals:
        raise ValueError("Provide at least one coordinate")
    a, b = (vals[0], vals[-1]) if domain is None else map(float, domain)
    if not all(math.isfinite(x) for x in (*vals, a, b, start, end)) or start == end:
        raise ValueError("Use finite coordinates and distinct physical endpoints")
    if a == b or min(vals) < min(a,b) or max(vals) > max(a,b):
        raise ValueError("Use distinct domain limits spanning all points")
    if log and min(a,b) <= 0:
        raise ValueError("Logarithmic limits must be positive")
    scale = math.log if log else float
    lo, hi = scale(a), scale(b)
    if lo == hi or not math.isfinite(hi-lo):
        raise ValueError("Rescale the domain before mapping")
    return tuple(start + (scale(x)-lo)/(hi-lo)*(end-start) for x in vals)


def grid(box, *, columns, rows, gap_x=0, gap_y=0):
    """Return cell(row, column, rowspan=1, colspan=1) in points. No shapes or style.
    Indices start at zero. Positive weights divide the space left after gaps.
    """
    x,y,w,h=box
    def tracks(start,length,weights,gap):
        weights=tuple(weights)
        if (not weights or not all(isinstance(v,(int,float)) and math.isfinite(v)
                                   for v in (start,length,gap,*weights))
                or gap<0 or min(weights)<=0):
            raise ValueError('Use positive finite weights and nonnegative gaps')
        usable=length-gap*(len(weights)-1)
        total=math.fsum(weights)
        if usable<=0:
            raise ValueError('Gaps leave no usable area')
        edges=[]
        pos=start
        for weight in weights:
            end=pos+usable*(weight/total)
            edges.append((pos,end))
            pos=end+gap
        return edges
    xs=tracks(x,w,columns,gap_x)
    ys=tracks(y,h,rows,gap_y)
    def cell(row,column,*,rowspan=1,colspan=1):
        if (not all(type(v) is int for v in (row,column,rowspan,colspan)) or
                min(row,column)<0 or min(rowspan,colspan)<1 or
                row+rowspan>len(ys) or column+colspan>len(xs)):
            raise ValueError('Cell or span outside grid')
        left,top=xs[column][0],ys[row][0]
        return left,top,xs[column+colspan-1][1]-left,ys[row+rowspan-1][1]-top
    return cell


class _CategoryGrid(tuple):
    """Unpack as the historical cells, keys pair or use .objects for Page.claim."""
    def __new__(cls,cells,keys,titles):
        obj=super().__new__(cls,(cells,keys))
        obj.objects=tuple(titles)+tuple(sh for row in cells+keys for sh in row)
        return obj


def _component_rgb(p,value,field):
    """Resolve a page palette key or an explicit six-digit RGB before drawing."""
    import re
    key=str(value)
    rgb=p.colors.get(key,key).removeprefix('#').upper()
    if not re.fullmatch('[0-9A-F]{6}',rgb):
        raise ValueError(f'{field} 的 {value!r} 无效。请用页面主题色键（如 blue、red）或六位 RGB（如 #1F4E79、1F4E79）')
    return rgb


def category_grid(p,box,values,palette=None,*,legend=None,size=22,row_labels=None,
                  column_labels=None,corner=None,symbols=None,column_groups=None,footer=None):
    """按行列定位离散状态。box 包含标题和右侧图例。示例为教学模拟。
    g = category_grid(p,(34,150,892,260),[['缺测','正常'],['正常','警报']],
        {'正常':'blue','警报':'red','缺测':'divider'},row_labels=['甲','乙'],
        column_labels=['常温','高温'],symbols={'正常':'square','警报':'triangle','缺测':'dash'})
    p.claim(*g.objects)
    可省颜色和符号，或用主题色键、RGB 与 square/circle/diamond/triangle/plus/cross/dash。
    分组 column_groups=[(组名,列数), ...]，汇总 footer=(行名,读数列表)。
    旧调用省略行列名时须传外置 legend=(x,y,w,step)，仍可解包 cells,keys。
    详见 references/native_workflow.md 的“分类状态矩阵”。
    """
    import sys
    rows=[list(row) for row in values]
    def text_ok(t):
        return isinstance(t,str) and bool(t.strip()) and t.strip()==t and len(t.splitlines())==1
    if not rows or not rows[0] or any(len(r)!=len(rows[0]) for r in rows):
        raise ValueError('每行须对应同一组列，缺测单列为一种状态')
    if any(not text_ok(t) for row in rows for t in row):
        raise ValueError('每格填一个状态名。缺测须单列状态，不能填空或按零绘制')
    n,m=len(rows),len(rows[0])
    auto=row_labels is not None or column_labels is not None
    if not auto and (legend is None or corner is not None or column_groups is not None or footer is not None):
        raise ValueError('自动布局请同时传 row_labels 和 column_labels。自行排标题时另传 legend=(x,y,w,step)')
    if not auto:
        print('矩阵只生成数据格和图例，请核对外置行名、列名及放映辨识度。自动排题请传 row_labels 和 column_labels。',file=sys.stderr)
    if not isinstance(size,(int,float)) or not math.isfinite(size) or size<=0:
        raise ValueError('size 须为正数，单位 pt')
    if palette is None:
        kinds=list(dict.fromkeys(t for row in rows for t in row))
        if len(kinds)>4:raise ValueError('超过四种状态请明确给出 palette 和 symbols，或拆分比较')
        palette=dict(zip(kinds,('blue','divider','ink','pale_blue')))
    if not isinstance(palette,dict) or not palette or not all(text_ok(k) for k in palette):
        raise ValueError('palette 应按图例顺序给出状态名与主题色名或 RGB')
    colors={k:_component_rgb(p,v,f'palette[{k!r}]') for k,v in palette.items()}
    if len(set(colors.values()))!=len(colors):
        raise ValueError('不同状态不可共用同色')
    missing={t for r in rows for t in r}-colors.keys()
    if missing:raise ValueError(f'图例未定义状态 {sorted(missing)}，缺测也须明示')
    shapes={'square':MSO_SHAPE.RECTANGLE,'circle':MSO_SHAPE.OVAL,'diamond':MSO_SHAPE.DIAMOND,
            'triangle':MSO_SHAPE.ISOSCELES_TRIANGLE,'plus':MSO_SHAPE.CROSS,
            'cross':MSO_SHAPE.MATH_MULTIPLY,'dash':MSO_SHAPE.RECTANGLE}
    if symbols is None and auto:
        symbols=dict(zip(colors,shapes))
    if symbols is not None and (not isinstance(symbols,dict) or set(symbols)!=set(colors)
        or any(not isinstance(v,str) or v not in shapes for v in symbols.values())
        or len(set(symbols.values()))!=len(symbols)):
        raise ValueError('symbols 逐一对应状态并使用不同符号，可用 '+', '.join(shapes))
    symbols=symbols or dict.fromkeys(colors,'square')
    x,y,w,h=box
    max_x,max_y=p.content_limits
    if not all(math.isfinite(z) for z in box) or min(x,y)<0 or min(w,h)<=0 or x+w>max_x+.25 or y+h>max_y+.25:
        raise ValueError('矩阵越出内容区，按实际页眉、页脚及版心重分图幅')
    titles=[]
    def label_list(seq,count,key,unique=True):
        if not isinstance(seq,(list,tuple)) or len(seq)!=count or not all(text_ok(v) for v in seq):
            raise ValueError(f'{key}应有 {count} 个非空单行名称')
        if unique and len(set(seq))!=count:raise ValueError(f'{key}重复，请写明对象或条件')
    legend_width=math.ceil(max(40,max(_text_span(key,18) for key in colors)+26)+size)
    if auto:
        label_list(row_labels,n,'row_labels 行名')
        label_list(column_labels,m,'column_labels 列名',not column_groups)
        column_keys=column_labels
        stubs=list(row_labels)
        if corner is not None:
            if not text_ok(corner):raise ValueError('corner 用单行文字标出行或列的含义')
            stubs.append(corner)
        if footer is not None:
            if not isinstance(footer,(tuple,list)) or len(footer)!=2 or not text_ok(footer[0]):
                raise ValueError('footer 传入 (合计行名称, 各列读数列表)')
            label_list(footer[1],m,'footer 各列读数',False)
            stubs.append(footer[0])
        if column_groups is not None:
            if (not isinstance(column_groups,(list,tuple)) or any(not isinstance(v,(tuple,list))
                or len(v)!=2 or not text_ok(v[0]) or type(v[1])!=int or v[1]<1 for v in column_groups)
                or sum(v[1] for v in column_groups)!=m):
                raise ValueError(f'column_groups 传 [(组名,列数), ...]，应覆盖 {m} 列')
            bands=[name for name,count in column_groups for _ in range(count)]
            column_keys=[a+' / '+b for a,b in zip(bands,column_labels)]
            label_list(column_keys,m,'组内列名')
        stub=math.ceil(max(_text_span(t,18,True) for t in stubs)+25)
        header=44+(42 if column_groups else 0)
        data_h=h-header-(44 if footer else 0)
        data_w=w-stub
        if legend is None:
            step=max(50,size+14)
            data_w-=legend_width+max(size,18)
            if step*len(colors)>h:
                raise ValueError(f'图例至少需要 {step*len(colors):.0f} pt 高度，换较高版心或另传 legend')
            top=min(y+h-step*len(colors),max(y,y+header+(data_h-step*len(colors))/2))
            legend=(x+w-legend_width,top,legend_width,step)
        cw=data_w/m
        need_w=max(size+6,math.ceil(max(_text_span(t,18) for t in list(column_labels)+
                       (list(footer[1]) if footer else []))+19))
        if data_h<n*max(40,size+6) or cw<need_w:
            raise ValueError(f'数据区每格可用 {cw:.1f}×{data_h/n:.1f} pt，至少需 {need_w:.1f}×{max(40,size+6):.1f} pt。缩短行列名、外置图例或按对象分组，勿缩字')
        left=x+stub
        if column_groups:
            j=0
            for name,count in column_groups:
                _fit_line(name,count*cw-22,20,True)
                titles.append(('pale_long_label',name,left+j*cw+3,y,count*cw-6,False))
                j+=count
        def title(t,a,cy,width,bold=False):
            titles.append(('body',t,a,cy-23.4,width,bold))
        top=y+header
        if corner:title(corner,x,top-22,stub,True)
        for j,key in enumerate(column_labels):title(key,left+j*cw,top-22,cw)
        for i,key in enumerate(row_labels):title(key,x,top+(i+.5)*data_h/n,stub,True)
        if footer:
            title(footer[0],x,top+data_h+22,stub,True)
            for j,key in enumerate(footer[1]):title(key,left+j*cw,top+data_h+22,cw)
        data=(left,top,data_w,data_h)
    else:
        data=box
    cell=grid(data,rows=[1]*n,columns=[1]*m)
    if not isinstance(legend,(list,tuple)) or len(legend)!=4 or not all(isinstance(v,(int,float)) and math.isfinite(v) for v in legend):
        raise ValueError('legend 应为 (x,y,w,step)，单位 pt')
    lx,ly,lw,step=legend
    if size>=min(cell(0,0)[2:]) or step<max(44,size+4) or lw<size+36:
        raise ValueError('核对方块大小、单元格净距与图例空间。图例步距至少为 44 pt 且比符号宽 4 pt')
    if min(lx,ly)<0 or lx+lw>max_x+.25 or ly+step*len(colors)>max_y+.25:
        raise ValueError('图例超出可用区域，请调整图例列或矩阵范围')
    if auto and lw<legend_width-6:raise ValueError(f'图例预计需 {legend_width} pt，当前 {lw:.1f} pt，请增宽')
    if not auto:width_hint('矩阵图例',max(colors,key=lambda t:_text_span(t,18)),lw-size-17.4)
    dx,dy,dw,dh=data
    # Test actual symbol edges, not the outer box. An external legend may be above,
    # below or to the left. Auto titles are part of the reserved layout.
    a,b,r,t=(x,y,dx+dw,y+h) if auto else (dx+dw/(2*m)-size/2,dy+dh/(2*n)-size/2,
                                         dx+dw-dw/(2*m)+size/2,dy+dh-dh/(2*n)+size/2)
    gap=max(lx-r,a-lx-lw,ly-t,b-ly-step*len(colors))
    if gap<-.25:
        raise ValueError(f'矩阵图例与数据或标题区域重叠 {-gap:.1f} pt。右置图例请将 lx 调至 {r+size:.1f} pt 以上，或缩减矩阵宽度')
    if gap<size-.25:
        print(f'矩阵图例净距约 {gap:.1f} pt，建议至少 {size:.1f} pt，避免误读为额外一列。',file=sys.stderr)
    proof={'marks':[],'titles':[]}
    def mark(cx,cy,key,where):
        kind=symbols[key]
        width=size*(.78 if kind=='circle' else 1)
        height=width*(.22 if kind=='dash' else 1)
        shape=p.slide.shapes.add_shape(shapes[kind],*map(Pt,(cx-width/2,cy-height/2,width,height)))
        paint(shape,colors[key])
        shape.name=f'{where}_{key}_{shape.shape_id}' if auto else f'{key}_{shape.shape_id}'
        prst=shape._element.xpath('./p:spPr/a:prstGeom')[0].get('prst')
        proof['marks'].append([shape.shape_id,where,key,prst,colors[key],[cx,cy,width,height]])
        return p.reg(shape,'shape')
    def words(role,t,a,b,w,bold,center=True):
        shape=p.text(role,t,a,b,w,center=center,bold_prefix=t if bold else None)
        proof['titles'].append([shape.shape_id,t,a,b,w])
        return shape
    headers=[words(*entry) for entry in titles]
    cells=[]
    for i,row in enumerate(rows):
        cells.append([])
        for j,key in enumerate(row):
            a,b,c,d=cell(i,j)
            where=(f'{row_labels[i]} / {column_keys[j]}' if auto else f'{i+1}行{j+1}列')
            cells[-1].append(mark(a+c/2,b+d/2,key,where))
    keys=[]
    for i,key in enumerate(colors):
        cy=ly+step*(i+.5)
        keys.append((mark(lx+size/2,cy,key,'图例'),
                     words('body',key,lx+size+3,cy-23.4 if auto else cy-24,lw-size-3,False,False)))
    p.plan.setdefault('category_grids',[]).append(proof)
    return _CategoryGrid(cells,keys,headers)


def check_category_grids(nodes,roles,plans,n):
    """Recheck symbol identity, fill, coordinates, titles and key on save and final readback."""
    from strict_delivery import box_pt,NS
    for plan in plans:
        for k,where,key,prst,rgb,expected in plan['marks']:
            node=nodes.get(k)
            pos=box_pt(node) if node is not None else None
            geom=node.find('p:spPr/a:prstGeom',NS) if node is not None else None
            ink=node.find('p:spPr/a:solidFill/a:srgbClr',NS) if node is not None else None
            if (not pos or (roles is not None and roles.get(k)!='shape') or geom is None or geom.get('prst')!=prst
                or ink is None or ink.get('val','').upper()!=rgb
                or any(abs(a-b)>.5 for a,b in zip((pos[0]+pos[2]/2,pos[1]+pos[3]/2,*pos[2:]),expected))):
                yield dict(kind='category_mark_changed',slide=n,shape=k,fix=f'{where} 应为“{key}”。核对状态、图例与行列位置，修改数据请从原清单重建')
        for k,text,x,y,w in plan['titles']:
            node=nodes.get(k)
            pos=box_pt(node) if node is not None else None
            if (not pos or ''.join(v.text or '' for v in node.findall('.//a:t',NS))!=text
                or max(abs(pos[j]-v) for j,v in enumerate((x,y,w)))>.5):
                yield dict(kind='category_label_changed',slide=n,shape=k,fix=f'矩阵标题或图例“{text}”发生变化，核对行列归属及图例')


def figure_title(p,text,figures,y=None,*,width=None):
    """Center on the union of the inserted pictures/charts, including letterboxing."""
    figures=tuple(figures)
    ids=[o.shape_id for o in figures]
    allowed={o['shape_id'] for o in p.spec['objects'] if o['role'] in ('picture','chart')}
    if (not ids or len(set(ids))!=len(ids) or not set(ids)<=allowed
            or any(o.part is not p.slide.part for o in figures)):
        raise ValueError('Bind distinct pictures or charts on this slide')
    bottom=max((o.top+o.height)/12700 for o in figures)
    if y is None:y=bottom+6
    if y<bottom and y+31.4>min(o.top.pt for o in figures):
        raise ValueError(f'图题 y={y:.1f} 与图区交叠，图底为 {bottom:.1f} pt。省略 y 自动放在图下，或先为图题留足空间。')
    lo=min(o.left.pt for o in figures)
    hi=max(o.left.pt+o.width.pt for o in figures)
    width=hi-lo if width is None else width
    if not math.isfinite(width) or width<=0:
        raise ValueError('Use a positive title width')
    return p.text('figure_title',text,(lo+hi-width)/2,y,width,center=True,figure_ids=ids)


def locator(p,picture,box,detail,*,color=None):
    """Mark a region of an inserted picture. Fractional left, top, width, height."""
    u,v,w,h=box
    if (picture.part is not p.slide.part or not any(
            o['role']=='picture' and o['shape_id']==picture.shape_id for o in p.spec['objects'])
            or not isinstance(detail,str) or not detail.strip()
            or not all(math.isfinite(a) for a in box)
            or min(u,v)<0 or min(w,h)<=0 or u+w>1 or v+h>1):
        raise ValueError('Identify a visible region in a picture on this slide')
    rgb=_component_rgb(p,color or p.line_color,'locator.color')
    shape=p.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
        round(picture.left+picture.width*u),round(picture.top+picture.height*v),
        round(picture.width*w),round(picture.height*h))
    paint(shape,None,rgb)
    shape.line.width=Pt(2)
    return p.reg(shape,'shape',outline_usage='locator',
                 exception=f'图内定位，对象 {picture.shape_id}，{detail.strip()}')


def divider(p,start,end,before,after,axis='y'):
    """A divider midway between declared neighboring groups. Coordinates along the other axis."""
    if axis not in ('x','y') or not before or not after or end<=start:
        raise ValueError('Choose an axis and two neighboring groups')
    pos,extent=('top','height') if axis=='y' else ('left','width')
    lo=max(getattr(o,pos)+getattr(o,extent) for o in before)
    hi=min(getattr(o,pos) for o in after)
    mid=(lo+hi)//2
    args=(Pt(start),mid,Pt(end),mid) if axis=='y' else (mid,Pt(start),mid,Pt(end))
    line=p.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*args)
    line.line.width=Pt(1)
    line.line.color.rgb=RGBColor.from_string(p.colors['divider'])
    for effect in line._element.xpath('.//a:effectRef'):
        effect.set('idx','0')
    line.name='auto_divider_'+str(line.shape_id)
    group=dict(axis=axis,before=[o.shape_id for o in before],after=[o.shape_id for o in after])
    if getattr(p,'theme',None):
        p.plan.setdefault('auto_dividers',[]).append(dict(role='divider',shape_id=line.shape_id,group_spacing=group))
    return p.reg(line,'divider',group_spacing=group)


def fit_template_notes(source, plans):
    """Measure a custom draft in WPS. Return an unsaved deck and the changed notes."""
    from pathlib import Path
    from pptx import Presentation
    from textbox_geometry import open_wps, match_wps_box
    path=Path(source).resolve()
    deck=Presentation(path)
    from production import reflow
    reflow(path,deck)
    changes=[]
    with open_wps(path) as (_, live):
        for page, spec in plans.items():
            groups=[e['group_spacing'] for e in spec.get('auto_dividers',[])
                    if e['group_spacing'].get('axis')=='y' and 'exemption' not in e['group_spacing']]
            ids={i for g in groups for side in ('before','after') for i in g[side]}
            # Page.text records these roles even in standalone trial layouts.
            # Do not infer permission from a matching name on an old slide.
            ids.update(int(i) for i,role in spec.get('theme_roles',{}).items()
                       if role in ('body','short_body'))
            if not ids:
                continue
            n=int(page)
            shapes={sh.shape_id:sh for sh in deck.slides[n-1].shapes}
            live_shapes=live.Slides(n).Shapes
            for i in sorted(ids):
                sh=shapes[i]
                if sh.name not in ('body_'+str(i),'short_body_'+str(i)) or not sh.has_text_frame:
                    continue
                obj=match_wps_box(live_shapes,n,i,sh.name)
                if abs(obj.Width-sh.width.pt)>.5 or abs(obj.Top-sh.top.pt)>.5:
                    raise ValueError(f'WPS moved note on page {n}, shape {i}')
                text=obj.TextFrame.TextRange
                h=float(text.BoundHeight)
                if not math.isfinite(h) or h<=0:
                    raise ValueError(f'Invalid WPS note height on page {n}, shape {i}')
                needed=max(h,float(text.BoundTop)-obj.Top+h)+sh.text_frame.margin_bottom.pt
                if needed>sh.height.pt+0.5:
                    if sh.top.pt+needed>deck.slide_height.pt+.5:
                        raise ValueError(f'第 {n} 页正文 {i} 实测需 {needed:.1f} pt，扩高将越过页底。请改写或重排')
                    changes.append((n,i,sh.height.pt,needed))
                    sh.height=Pt(needed)
    position_template_dividers(deck,plans)
    return deck,changes


def position_template_dividers(deck,plans,measurements=()):
    """Recenter only registered lines after custom text layout, in memory."""
    slides={str(n):dict(objects=spec['auto_dividers']) for n,spec in plans.items()
            if spec.get('auto_dividers')}
    position_dividers(deck,dict(slides=slides),measurements)


def position_dividers(deck,data,measurements):
    """Recenter opted-in dividers using WPS heights. Never move neighboring text."""
    heights={(m['slide'],m['shape_id']):round(m['natural_height_pt']*12700) for m in measurements}
    for number,spec in data['slides'].items():
        n=int(number)
        shapes={a.shape_id:a for a in deck.slides[n-1].shapes}
        for entry in spec['objects']:
            if entry['role']!='divider' or 'shape_id' not in entry or 'group_spacing' not in entry:
                continue
            line=shapes[entry['shape_id']]
            if line.name!='auto_divider_'+str(line.shape_id):
                continue
            group=entry['group_spacing']
            if 'exemption' in group:
                continue
            vertical=group['axis']=='x'
            def edge(idx):
                node=deepcopy(shapes[idx]._element)
                if (n,idx) in heights:
                    node.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm/{http://schemas.openxmlformats.org/drawingml/2006/main}ext').set('cy',str(heights[n,idx]))
                span=interval(node,group['axis'])
                if span is None:
                    raise ValueError(f'Page {n}: cannot verify group boundary of {idx}')
                return span
            lo=max(edge(k)[1] for k in group['before'])
            hi=min(edge(k)[0] for k in group['after'])
            if hi-lo<=int(line.line.width or Pt(1)):
                raise ValueError(f'Page {n}: no clearance between groups at divider {line.shape_id}')
            setattr(line,'left' if vertical else 'top',round((lo+hi)/2))


def label_row(p,key,detail,x,y,width,*,label_width=165,gap=12,rect=False):
    """One label at left and a single-line first paragraph. Verify rendered line count."""
    if gap<0 or width-label_width-gap<90 or label_width<=36:
        raise ValueError('Provide a nonoverlapping label and enough room for its explanation')
    label=p.text('pale_label',key,x,y,label_width)  # legacy rect flag cannot square off a short key
    line=p.text('left_single',detail,x+label_width+gap,y-1,width-label_width-gap,parent=label)
    return label,line


def edge_badge(p,frame,n,*,diameter=38):
    """Native round number at the midpoint of the left edge."""
    if frame.part is not p.slide.part or not any(o['role']=='frame' and o['shape_id']==frame.shape_id for o in p.spec['objects']):
        raise ValueError('贴边编号须选本页原生框')
    if not 30<=diameter<=frame.height.pt or frame.left.pt<diameter/2 or not str(n).isdecimal() or diameter<14*len(str(n))+8:
        raise ValueError('检查序号和框外净空')
    badge=p.text('dark_label',str(n),frame.left.pt-diameter/2,
                 frame.top.pt+(frame.height.pt-diameter)/2,diameter,diameter,oval=True)
    p.plan.setdefault('edge_badges',[]).append([frame.shape_id,badge.shape_id])
    return badge


def elbow_note(p,mark,x,y,*,side='bottom'):
    """One editable elbow. End coordinates in points, start at the marked edge centre."""
    from hierarchy import anchor
    from strict_delivery import box_pt
    if side not in ('left','right','top','bottom') or mark.part is not p.slide.part or not any(
            o['shape_id']==mark.shape_id and (o['role']=='frame' or o.get('outline_usage')=='locator')
            for o in p.spec['objects']):
        raise ValueError('从本页定位框或外框的边中点引出')
    box=box_pt(mark._element)
    if not box:raise ValueError('请使用未旋转的定位框或外框')
    a,b=anchor(box,side)
    if not all(math.isfinite(v) for v in (x,y)) or min(abs(x-a),abs(y-b))<4 or dict(
            bottom=y-b,top=b-y,left=a-x,right=x-a)[side]<=0:
        raise ValueError('转折必须向框外引出并留足净距，同轴用直箭头')
    vertical=side in ('top','bottom')
    dx,dy=(y-b,a-x) if vertical else (x-a,y-b)
    mx,my=(a-dy/2,b+dx/2) if vertical else (a+dx/2,b+dy/2)
    ln=p.slide.shapes.add_connector(MSO_CONNECTOR.ELBOW,*map(Pt,(mx-dx/2,my-dy/2,mx+dx/2,my+dy/2)))
    if vertical:ln.rotation=90
    g=ln._element.xpath('./p:spPr/a:prstGeom')[0]
    g.set('prst','bentConnector2')
    ln.line.width=Pt(1.5)
    ln.line.color.rgb=RGBColor.from_string(p.line_color)
    for effect in ln._element.xpath('.//a:effectRef'):effect.set('idx','0')
    tip=OxmlElement('a:tailEnd')
    tip.set('type','triangle')
    ln._element.xpath('./p:spPr/a:ln')[0].append(tip)
    p.plan.setdefault('elbow_notes',[]).append([mark.shape_id,ln.shape_id,side,x,y])
    return p.reg(ln,'leader',line_pt=1.5,arrow_ends={'head':'none','tail':'triangle'})


def numbered(p,n,title,x,y,width,*,square=False):
    """Keep the number and title aligned. Use the returned title left edge for notes."""
    if width<90:
        raise ValueError('Allow space for both number and title')
    width_hint('编号题名',title,width-44-14.4,20,True)
    p.text('dark_label',str(n),x,y-3,38,38,oval=not square)
    return p.text('group',title,x+44,y,width-44)



def note_rows(p,items,x,y,width,step,*,lines=True,square=False,highlights=None):
    """Aligned native number, title and separate explanation. step is a pitch or a list of pitches."""
    if len(items)<2:
        raise ValueError('Use two or more related notes')
    pitch=[step]*(len(items)-1) if isinstance(step,(float,int)) else list(step)
    if len(pitch)!=len(items)-1 or min(pitch)<(90 if lines else 72):
        raise ValueError('编号旁注须给分隔线留净距。单行带线步距至少 90 pt，试 100–110 pt。两行从 130 pt 起排，空间不足改栏宽或压缩重复信息')
    rows=[]
    for i,(title,detail) in enumerate(items):
        if square:
            badge=p.text('dark_label',f'{i+1:02}',x,y,40,32)
            head=p.text('group',title,x+46,y,width-46)
        else:
            head=numbered(p,i+1,title,x,y,width)
            badge=p.slide.shapes[-2]
        desc=p.text('body',detail,head.left.pt,y+36,head.width.pt,highlight=(highlights or {}).get(i+1,()))
        row=(badge,head,desc)
        if rows and lines:
            divider(p,x,x+width,rows[-1],row)
        rows.append(row)
        if i<len(pitch):
            y+=pitch[i]
    return rows


def point_to(p,row,image,u,v,detail):
    """Aim from the outside edge of a numbered note at a normalized position on a picture."""
    badge,title,_=row
    if not (0<=u<=1 and 0<=v<=1 and isinstance(detail,str) and detail.strip()):
        raise ValueError('Give a visible target and describe its scientific meaning')
    bx,by=badge.left+badge.width/2,badge.top+badge.height/2
    tx,ty=image.left+u*image.width,image.top+v*image.height
    if tx>=bx:
        raise ValueError('point_to uses left figure / right explanation. Reserve a clear gutter.')
    dist=math.hypot(tx-bx,ty-by)
    trim=badge.width/2+Pt(3)
    if badge._element.xpath("./p:spPr/a:prstGeom[@prst='rect']"):
        # Locate the ray's intersection with the 3 pt offset of the rectangle.
        # At a corner the offset is an arc, not a larger square.
        dx,dy=abs(tx-bx)/dist,abs(ty-by)/dist
        hw,hh=badge.width/2,badge.height/2
        lo,hi=0,math.hypot(hw,hh)+Pt(3)
        for _ in range(32):
            mid=(lo+hi)/2
            if math.hypot(max(mid*dx-hw,0),max(mid*dy-hh,0))<Pt(3):
                lo=mid
            else:
                hi=mid
        trim=hi
    if dist<trim+Pt(10):
        raise ValueError('Allow clearance next to the number')
    sx,sy=bx+(tx-bx)*trim/dist,by+(ty-by)*trim/dist
    line=p.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*map(round,(sx,sy,tx,ty)))
    line.line.width=Pt(1.5)
    line.line.color.rgb=RGBColor.from_string(p.line_color)
    for e in line._element.xpath('.//a:effectRef'):
        e.set('idx','0')
    tip=OxmlElement('a:tailEnd')
    tip.set('type','triangle')
    line._element.xpath('./p:spPr/a:ln')[0].append(tip)
    p.reg(line,'leader',line_pt=1.5,arrow_ends={'head':'none','tail':'triangle'})
    p.spec.setdefault('targets',[]).append(dict(line=line.shape_id,badge=badge.shape_id,
        title=title.shape_id,picture=image.shape_id,u=u,v=v,detail=detail))
    return line


from functools import lru_cache

@lru_cache(maxsize=64)
def _face(latin,size,bold):
    from PIL import ImageFont
    try:
        return ImageFont.truetype(('arial' if latin else 'msyh')+('bd' if bold else '')+
                                  ('.ttf' if latin else '.ttc'),round(size*4))
    except OSError:
        return None

def width_hint(label,text,available,size=18,bold=False):
    import sys
    width=_text_span(str(text),size,bold)
    if width>available+1:
        print(f'{label}“{str(text)[:28]}”单行预计需 {width:.1f} pt，净宽 {available:.1f} pt。核对换行或增宽。',file=sys.stderr)
    return width

def _text_span(text,size,bold=False):
    """First-pass width in pt. Retain renderer checks for kerning, breaks and fallback fonts."""
    import unicodedata
    def advance(c):
        latin=ord(c)<128
        font=_face(latin,size,bold)
        return (font.getlength(c)/4 if font else
                size*(1 if unicodedata.east_asian_width(c) in 'WF' else .62))
    return sum(advance(c) for c in text)


def _fit_line(text,width,size=18,bold=False):
    if not isinstance(text,str) or not text.strip() or len(text.splitlines())!=1:
        raise ValueError('请提供单行非空文字')
    span=_text_span(text,size,bold)
    if span>width+1:
        raise ValueError(f'“{text}”单行预计需 {span:.0f} pt，净宽 {width:.0f} pt。调宽本列或重组说明，保留单位和条件。')


def figure_readings(p,image,caption,metric,records,notes,*,original=None,panel=None,
                    x=34,y=128,width=892,end=502,picture_width=None):
    """One original plus two comparable readings and one or two (prefix, explanation) notes."""
    from PIL import Image
    if (p.spec.get('structure')!='focus' or len(records)!=2 or unit_kind(records)!='reading'
            or not 1<=len(notes)<=2 or end-y<290 or end>p.content_limits[1] or x<0 or x+width>p.content_limits[0]):
        raise ValueError('用 focus，给一张原图、两个 label/value、1–2 项 (短题,说明)，正文净高至少 290 pt')
    if panel and not original:
        raise ValueError('裁图须给 original')
    ph=end-y-46
    with Image.open(image) as im:
        natural=ph*im.width/im.height
    gutter=24
    pw=min(max(natural,.48*width),width-gutter-350) if picture_width is None else picture_width
    right=x+pw+gutter
    rw=width-pw-gutter
    if pw<300 or rw<280:
        raise ValueError('图或读数区太窄。重分栏宽或拆页')
    _fit_line(caption,pw-16,20,True)
    _fit_line(metric,rw-12,20,True)
    for r in records:
        _fit_line(r['label'],(rw-12)/2-18,20,True)
        _fit_line(r['value'],(rw-12)/2-15,24,True)
    heights=[]
    for prefix,text in notes:
        if not all(isinstance(s,str) and s.strip() and len(s.splitlines())==1 for s in (prefix,text)):
            raise ValueError('说明项按 (加粗前缀,后续文字) 成对传入')
        span=_text_span(prefix,18,True)+_text_span(text,18)
        heights.append(8+33*math.ceil(span/(rw-49)))
    room=end-y-126-sum(heights)
    if room<10*(len(notes)+1):
        raise ValueError(f'旁注预估高度 {heights} pt，余 {room:.0f} pt。减小 picture_width 增加文字区，或另排次要判断')
    gap=room/(len(notes)+1)
    pic=p.picture(image,x,y,pw,ph,original=original or image,panel=panel)
    cap=figure_title(p,caption,[pic],pic.top.pt+pic.height.pt+7,width=pw)
    title=p.text('dark_label',metric,right,y,rw)
    values=compose(p,records,right,y+42+gap,rw,gap=12)
    proof=[pic,cap,title,*values]
    top=y+126+2*gap
    for i,((prefix,text),height) in enumerate(zip(notes,heights)):
        body=p.text('body',prefix+text,right,top,rw,parent=title,bold_prefix=prefix)
        if i: divider(p,right,right+rw,[proof[-1]],[body])
        proof.append(body)
        top+=height+gap
    return proof


def comparison_rows(p,condition,records,*,note=None,x=34,y=128,width=892,end=500,
                    label_width=164,value_width=152,emphasize=None):
    """Common setting above two or three compact comparison rows, no empty panels."""
    kind=unit_kind(records)
    if (p.spec.get('structure')!='rows' or kind not in ('track','term') or not 2<=len(records)<=3
            or x<0 or x+width>p.content_limits[0] or end>p.content_limits[1] or y<0):
        raise ValueError('用 rows，给 2–3 行 condition/detail/value 或 term/detail')
    if kind=='term' and emphasize is not None:
        raise ValueError('emphasize 只给读数行')
    if kind=='track' and all(isinstance(r['value'],str) and not any(c.isdigit() for c in r['value']) for r in records):
        import warnings
        warnings.warn('末列全是文字，核实是否为同一种可比等级。若是结论、建议与范围等不同内容，撤去红字末列，改 term/detail 或分题说明。',UserWarning,stacklevel=2)
    left=42.2
    if p.theme:
        left=p.lead.left.pt+4.5 if p.lead is not None else x+8.2
    available=x+width-left-37
    _fit_line(condition,available)
    if note is not None:_fit_line(note,available)
    extra={}
    if kind=='track':extra=dict(value_width=value_width,emphasize=emphasize)
    for r in records:
        _fit_line(r.get('term',r.get('condition')),label_width-18,20,True)
        _fit_line(r['detail'],width-label_width-14-37-(value_width+14 if extra else 0))
        if extra:_fit_line(r['value'],value_width-15,24,True)
    top=y+46
    stop=end-(55 if note else 0)
    step=(stop-top)/len(records)
    if step<72:
        needed=top+72*len(records)+(55 if note else 0)
        raise ValueError(f'分组区行距只有 {step:.1f} pt。当前 y={y}，需 end 至少 {needed} pt。超过版心时上移、合并共用条件或另排说明。')
    context=p.text('independent_condition',condition,left,y,x+width-left)
    rows=compose(p,records,x,top+(step-36)/2,width,step=step,label_width=label_width,gap=14,**extra)
    if note:
        rows.append(p.text('body',note,left,end-42,x+width-left,marker='Ø'))
    return [context,*rows]




def paired_columns(p,columns,*,x=34,y=130,width=892,gap=22,picture_height=206,end=492):
    """Two aligned title bands, local figures and explanations sharing one active separator.
    Each row is (title, image, original, panel description or None, explanation).
    """
    if len(columns)!=2 or gap<8 or end-y-picture_height<100:
        raise ValueError('Allow room for two columns, the gutter, title and explanations')
    groups=[]
    w=(width-gap)/2
    for j,(name,path,original,scope,text) in enumerate(columns):
        a=x+j*(w+gap)
        label=p.text('dark_label',name,a,y,w)
        pic=p.picture(path,a+4,y+50,w-8,picture_height,original=original,panel=scope)
        note=p.text('body',text,a+2,y+58+picture_height,w-4,parent=label)
        groups.append((label,pic,note))
    divider(p,y,end,*groups,axis='x')
    return groups



def _shared_columns(p,data,x,y,width,*,shared_title,picture_height=206,end=502,gap=24,highlights=None):
    if (p.spec.get('structure')!='shared' or len(data)!=2 or not isinstance(shared_title,str)
            or not shared_title.strip() or gap<8 or width<=gap+24 or picture_height<=0
            or end-y-picture_height<142):
        raise ValueError('shared 用一个总题和两栏图文，留足分题、说明及栏缝')
    if highlights is None: highlights=[(),()]
    if not isinstance(highlights,(list,tuple)) or len(highlights)!=2:
        raise ValueError('highlights 按左右两栏分别给出')
    frame,_=p.panel(shared_title,x,y,width,end-y)
    w=(width-gap-24)/2
    proof=[]
    for j,(title,path,original,scope,text) in enumerate(data):
        a=x+12+j*(w+gap)
        pic=p.picture(path,a,y+50,w,picture_height,original=original,panel=scope)
        p.text('pale_long_label',title,a,y+58+picture_height,w,36,peer_group='shared_titles')
        note=p.text('body',text,a,y+101+picture_height,w,center=True,highlight=highlights[j])
        proof.extend((pic,note))
    p.bottom(frame,proof[1],proof[3])
    return proof


def readings(p,items,x,y,width,*,gap=10,pale=True,framed=False):
    """Aligned label/readout pairs. Only use for genuinely comparable or complementary values."""
    if not items or gap<0:
        raise ValueError('Need at least one pair and nonnegative gap')
    w=(width-gap*(len(items)-1))/len(items)
    if w<=48:
        raise ValueError('Allow space for the labels')
    values=[]
    for i,(key,val) in enumerate(items):
        u=x+(w+gap)*i
        if framed:
            p.frame(u,y,w,90)
        a=y+(6 if framed else 0)
        inset=8 if framed else 0
        p.text('pale_label' if pale else 'group',key,u+inset,a,w-2*inset,center=True)
        b=p.text('result',val,u,a+41,w,center=True)
        p.expect(key,(u,a,w,40),f'label for {b.shape_id}')
        p.expect(val,(u,a+40,w,42),f'reading {b.shape_id}',True)
        values.append(b)
    return values


def stage(p,title,x,y,width,output=None,*,kind='dark_label',gap=9,align_to=None):
    """Single editable title with an optional separately editable centred output."""
    if kind not in ('dark_label','pale_label','pale_long_label') or gap<5.35 or not math.isfinite(gap):
        raise ValueError('Use a standard stage style and at least 5.35 pt clearance')
    if width<=(42 if kind=='dark_label' else 36):
        raise ValueError('Allow room for the full label')
    if kind=='pale_long_label':
        kind='pale_label'  # a stage is a label, not a band of explanatory prose
    if align_to is not None:
        if align_to.part is not p.slide.part:
            raise ValueError('同轴参照必须在本页')
        y=align_to.top.pt+(align_to.height.pt-(42 if kind=='dark_label' else 36))/2
    tag=p.text(kind,title,x,y,width)
    desc=None
    if output:
        desc=p.text('structural_output',output,x,y+tag.height.pt+gap,width,center=True)
        p.plan.setdefault('stage_outputs',[]).append([tag.shape_id,desc.shape_id])
    return tag,desc


def flow_link(p,source,target,*,exit='right',entry='left',via=(),bend_x=None,bend_y=None):
    """Edge centres in pt. One arrowhead. Rebuild after moving a stage."""
    from hierarchy import anchor
    from strict_delivery import box_pt
    sides={'top':0,'left':1,'bottom':2,'right':3}
    if exit not in sides or entry not in sides or source.shape_id==target.shape_id:
        raise ValueError('Use distinct stages and top, left, bottom or right')
    ids={o['shape_id'] for o in p.spec['objects'] if o['role'] in ('pale_label','pale_long_label','dark_label')}
    if any(o.part is not p.slide.part or o.shape_id not in ids for o in (source,target)):
        raise ValueError('Use registered stage labels on this slide')
    pts=[anchor(box_pt(source._element),exit),*via,anchor(box_pt(target._element),entry)]
    if sum((len(pts)>2,bend_x is not None,bend_y is not None))>1:
        raise ValueError('Choose one of via, bend_x and bend_y')
    start,finish=pts[0],pts[-1]
    if len(pts)==2 and bend_x is None and bend_y is None:
        horizontal=exit in ('left','right')
        if horizontal!=(entry in ('left','right')):
            raise ValueError('相邻边转弯请用 via 指定一个原生折角')
        axis=int(horizontal)
        delta=start[axis]-finish[axis]
        if abs(delta)>.001:
            hint='使用 stage(..., align_to=起点) 或 bend_x' if horizontal else '按框宽对齐横向中心或指定 bend_y'
            raise ValueError(f'直箭头不可斜接。目标框连同说明沿{"y" if horizontal else "x"} 移动 {delta:+.3f} pt，{hint}')
    if bend_x is not None and start[1]!=finish[1]:
        pts=[start,(bend_x,start[1]),(bend_x,finish[1]),finish]
    if bend_y is not None and start[0]!=finish[0]:
        pts=[start,(start[0],bend_y),(finish[0],bend_y),finish]
    from hierarchy import intersects
    for tag,desc in p.plan.get('stage_outputs',[]):
        if tag not in (source.shape_id,target.shape_id):continue
        out=next(o for o in p.slide.shapes if o.shape_id==desc)
        x,y,w,h=box_pt(out._element)
        if any(intersects(pair,(x,y,x+w,y+h)) for pair in zip(pts,pts[1:])):
            raise ValueError(f'连接线穿过阶段说明 {out.text}。改走侧边或上沿，绕开说明。')
    if any(not math.isfinite(v) for xy in pts for v in xy) or any(math.dist(a,b)<.5 for a,b in zip(pts,pts[1:])):
        raise ValueError('Use finite bends and distinct points')
    for side,(x,y),(u,v) in [(exit,pts[0],pts[1]),(entry,pts[-1],pts[-2])]:
        if {'top':y-v,'left':x-u,'bottom':v-y,'right':u-x}[side]<=0:
            raise ValueError('连接方向必须朝向节点外侧')
    # DrawingML elbows start horizontally. Rotate the local axes for vertical starts.
    segments=len(pts)-1
    if segments>5:
        raise ValueError('原生肘形连接符最多四个折角，请重排节点或缩短走线')
    x,y=start
    u,v=finish
    vertical=segments>1 and exit in ('top','bottom')
    dx,dy=(v-y,x-u) if vertical else (u-x,v-y)
    adjusts=[]
    if segments>1:
        for i,(a,b) in enumerate(zip(pts,pts[1:])):
            if abs(a[(i+1+int(vertical))%2]-b[(i+1+int(vertical))%2])>.001:
                raise ValueError('折线路径必须横竖交替，请使用 bend_x 或 bend_y 对齐')
        # Thin extent for a U returning to the same axis. Keep the first anchor exact.
        if not dx:dx=0.05
        if not dy:dy=0.05
        for i,(px,py) in enumerate(pts[1:-2]):
            fx,fy=(py-y,x-px) if vertical else (px-x,py-y)
            adjusts.append(round(100000*(fy/dy if i%2 else fx/dx)))
        if any(abs(a)>2147483647 for a in adjusts):
            raise ValueError('折角超出可编辑范围，请移动节点')
    mx,my=(x-dy/2,y+dx/2) if vertical else (x+dx/2,y+dy/2)
    ln=p.slide.shapes.add_connector(MSO_CONNECTOR.ELBOW if segments>1 else MSO_CONNECTOR.STRAIGHT,
        *map(Pt,(mx-dx/2,my-dy/2,mx+dx/2,my+dy/2)))
    if vertical:ln.rotation=90
    if segments>1:
        g=ln._element.xpath('./p:spPr/a:prstGeom')[0]
        g.set('prst','bentConnector'+str(segments))
        av=g.xpath('./a:avLst')[0]
        for child in list(av):av.remove(child)
        for i,value in enumerate(adjusts,1):
            el=OxmlElement('a:gd');el.set('name',f'adj{i}');el.set('fmla',f'val {value}');av.append(el)
    ln.line.width=Pt(2)
    ln.line.color.rgb=RGBColor.from_string(p.line_color)
    for effect in ln._element.xpath('.//a:effectRef'):effect.set('idx','0')
    tip=OxmlElement('a:tailEnd');tip.set('type','triangle')
    ln._element.xpath('./p:spPr/a:ln')[0].append(tip)
    props=ln._element.xpath('./p:nvCxnSpPr/p:cNvCxnSpPr')[0]
    for side,obj,code in [(exit,source,'st'),(entry,target,'end')]:
        el=OxmlElement('a:'+code+'Cxn')
        el.set('id',str(obj.shape_id));el.set('idx',str(sides[side]));props.append(el)
    p.reg(ln,'connector',line_pt=2,arrow_ends={'head':'none','tail':'triangle'},
          attachments=dict(start=source.shape_id,end=target.shape_id))
    ln.name='flow_path_'+str(ln.shape_id)
    lines=[ln]
    p.plan.setdefault('flow_paths',[]).append(dict(source=source.shape_id,target=target.shape_id,
        exit=exit,entry=entry,lines=[o.shape_id for o in lines]))
    return lines


def process(p,stages,x,y,width,*,arrow_width=36,gap=11):
    """One linked row of real transformations. Each stage is (label, short output)."""
    n=len(stages)
    if n<2 or min(gap,arrow_width)<=0:
        raise ValueError('Supply linked stages and positive clearances')
    band=2*gap+arrow_width
    w=(width-(n-1)*band)/n
    if w<100:
        raise ValueError('Insufficient room. Split the route or use a vertical layout.')
    width_hint('流程题签',max((label for label,_ in stages),key=lambda t:_text_span(t,20,True)),w,20,True)
    items=[]
    for i,(label,value) in enumerate(stages):
        u=x+i*(w+band)
        tag,desc=stage(p,label,u,y,w,value,kind='pale_label')
        items.append(desc)
        if i:
            pending['stage_label_ids']=[previous.shape_id,tag.shape_id]
        if i+1<n:
            p.arrow(u+w+gap,tag.top.pt+tag.height.pt/2-31/2,arrow_width,31)
            pending=p.spec['objects'][-1]
        previous=tag
    return items


def interval_plot(p,box,rows,*,metric,interval,lower,upper,step,reference=0,
                  fmt='0.00',font=None,exception=None):
    """Independent categories with asymmetric vertical intervals. No interpolation.
    rows = [(label, estimate, low, high), ...]. Bounds are endpoints, not errors.
    """
    from hierarchy import bad_format
    from pptx.enum.chart import XL_MARKER_STYLE
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement
    def finite(x):
        return type(x) in (int,float) and math.isfinite(x)
    if not all(isinstance(s,str) and s.strip() for s in (metric,interval,fmt)) or bad_format(fmt):
        raise ValueError('交代指标、区间含义和有效的数字格式')
    if font and not exception:raise ValueError('注明图表字体要求')
    if (not all(finite(v) for v in (lower,upper,reference,step)) or
            not lower<reference<upper or not 0<step<=upper-lower):
        raise ValueError('纵轴须包含参照线，步长须为正数且不超过量程')
    if len(rows)<2 or any(len(r)!=4 for r in rows):
        raise ValueError('提供至少两行 (类别，点估计，下界，上界)')
    names=[];values=[];plus=[];minus=[]
    for label,v,lo,hi in rows:
        if (not isinstance(label,str) or not label.strip() or label.strip() in names or
                label!=label.strip() or label.startswith('=')):
            raise ValueError('类别须为不重复的非空文本，不能使用公式')
        if not all(finite(j) for j in (v,lo,hi)) or not lower<=lo<=v<=hi<=upper:
            raise ValueError(f'{label} 缺数据、区间顺序错误或超出量程。缺测勿补零。')
        names.append(label);values.append(v)
        plus.append(float(Decimal(str(hi))-Decimal(str(v))))
        minus.append(float(Decimal(str(v))-Decimal(str(lo))))
    data=CategoryChartData()
    data.categories=names
    for title,seq in [(metric,values),(interval+'上界减估计值',plus),(interval+'估计值减下界',minus)]:
        data.add_series(title,seq,fmt)
    shape=p.slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,*map(Pt,box),data)
    chart=shape.chart
    chart.has_title=False
    chart.has_legend=False
    line=chart._chartSpace.xpath('.//c:lineChart')[0]
    # Keep all three worksheet ranges. Move the last two cached series into
    # native custom error bar references, so Edit Data still reaches their cells.
    ser,up,down=line.findall(qn('c:ser'))
    line.remove(up);line.remove(down)
    target=chart.series[0]
    target.format.line.fill.background()
    target.marker.style=XL_MARKER_STYLE.CIRCLE
    target.marker.size=9
    color=p.colors['blue']
    target.marker.format.fill.solid()
    target.marker.format.fill.fore_color.rgb=RGBColor.from_string(color)
    target.marker.format.line.color.rgb=RGBColor.from_string(color)
    err=OxmlElement('c:errBars')
    for key,v in [('errDir','y'),('errBarType','both'),('errValType','cust'),('noEndCap','0')]:
        e=OxmlElement('c:'+key);e.set('val',v);err.append(e)
    for key,source in [('plus',up),('minus',down)]:
        node=OxmlElement('c:'+key)
        node.append(source.find(qn('c:val')).find(qn('c:numRef')))
        err.append(node)
    sp=OxmlElement('c:spPr');ln=OxmlElement('a:ln');ln.set('w',str(int(Pt(2))))
    fill=OxmlElement('a:solidFill');rgb=OxmlElement('a:srgbClr');rgb.set('val',color)
    fill.append(rgb);ln.append(fill);sp.append(ln);err.append(sp)
    ser.insert(ser.index(ser.find(qn('c:cat'))),err)
    val=chart.value_axis
    val.minimum_scale=lower;val.maximum_scale=upper;val.major_unit=step
    val.has_major_gridlines=True
    grid=val.major_gridlines.format.line
    grid.color.rgb=RGBColor.from_string(p.colors['divider']);grid.width=Pt(.6)
    cat=chart.category_axis
    cat.tick_label_position=XL_TICK_LABEL_POSITION.LOW
    val.tick_labels.number_format=_tick_format(step,lower,fmt)
    cat.tick_labels.number_format='General'
    # Each axis specifies where it crosses the OTHER scale. Place the
    # horizontal category axis at the measured value and the y-axis at left.
    for kind,tag,value in [('catAx','crossesAt',str(reference)),('valAx','crosses','min')]:
        axis=chart._chartSpace.xpath('.//c:'+kind)[0]
        for node in list(axis):
            if node.tag in (qn('c:crosses'),qn('c:crossesAt')):axis.remove(node)
        pos=OxmlElement('c:'+tag);pos.set('val',value)
        axis.insert(axis.index(axis.find(qn('c:crossAx')))+1,pos)
    for ax in (cat,val):
        ax.major_tick_mark=ax.minor_tick_mark=XL_TICK_MARK.NONE
        ax.format.line.color.rgb=RGBColor.from_string(p.colors['ink'] if ax is cat else p.colors['divider'])
        ax.format.line.width=Pt(1)
    for f in (chart.font,cat.tick_labels.font,val.tick_labels.font):
        f.name=font or PROFILE['font']['latin'];f.size=Pt(14)
        f.color.rgb=RGBColor.from_string(p.colors['ink'])
    for el in chart._chartSpace.xpath('.//c:axId|.//c:crossAx'):
        el.set('val',str(abs(int(el.get('val')))))
    for prop in chart._chartSpace.xpath('.//a:defRPr|.//a:rPr'):
        for key in ('ea','cs'):
            tag=OxmlElement('a:'+key);tag.set('typeface',font or PROFILE['font'][key]);prop.append(tag)
    p.plan.setdefault('interval_plots',[]).append(dict(id=shape.shape_id,rows=[list(r) for r in rows],
        metric=metric,interval=interval,reference=reference,lower=lower,upper=upper,step=step))
    fields=dict(chart_font=font,exception=exception) if font else {}
    return p.reg(shape,'chart',chart_cache=[plus,minus,values],**fields)





def _tick_format(step,lower,fmt):
    """Only scale plain percent formats. Quoted or escaped signs are literals."""
    import re
    percent=bool(re.fullmatch(r'0(?:\.[0#]+)?%',fmt))
    places=max(0,*(-Decimal(str(x)).normalize().as_tuple().exponent for x in (step,lower)))
    if percent:
        places=max(0,places-2)
    return '0'+('.'+'0'*places if places else '')+('%' if percent else '')


def bars(p,box,categories,series,*,upper,step,lower=0,fmt='0.0',horizontal=False,
         colors=None,font=None,exception=None,point_colors=None):
    """Clustered bars with an explicit range containing zero. series=[(name,[numbers...]),...]. Keep unit/title by the plot.
    colors 按系列，point_colors 按单系列原始类别顺序。可用页面主题色键、#RRGGBB 或 RRGGBB。"""
    from hierarchy import bad_format
    if bad_format(fmt):
        raise ValueError('小数占位用 0 或 #，如 +0.0;-0.0;0.0。1 会变成固定字符')
    import re
    if re.search(r'[0#?]\.#+(?![0#?])',re.sub(r'"[^"]*"|\\.|\[[^]]*\]','',fmt)):
        import sys
        print('整数可能带末尾小数点。核对实际图表标签，按原始精度选 0、0.0 或 0.00。百分数请区分已乘 100 的值与比例。',file=sys.stderr)
    if not categories or not series or len(set(categories))!=len(categories):
        raise ValueError('Name distinct categories and at least one series')
    names=[a for a,_ in series]
    for label,items in [('类别',categories),('系列',names)]:
        if (any(not isinstance(k,str) or not k.strip() or k.lstrip().startswith('=') for k in items)
                or len({k.strip() for k in items})!=len(items)):
            raise ValueError(f'{label}名称需非空且唯一，不能以公式代替标签')
    def finite(v):
        return isinstance(v,(int,float,Decimal)) and not isinstance(v,bool) and math.isfinite(v)
    if not (all(map(finite,(lower,upper,step))) and lower<=0<upper and 0<step<=upper-lower):
        raise ValueError('Require lower <= 0 < upper and a positive step within span')
    if font and not exception:
        raise ValueError('Specify the project rule when overriding fonts')
    primary=p.colors['blue']
    def lighter(amount):
        return bytes(round(v+(255-v)*amount) for v in bytes.fromhex(primary)).hex().upper()
    palette=colors or (['9CB6CB',primary,'437B9F',p.colors['red']] if primary==C['blue'] else
                       [lighter(.58),primary,lighter(.24),p.colors['red']])
    if isinstance(palette,(str,bytes)) or isinstance(point_colors,(str,bytes)):
        raise ValueError('colors 和 point_colors 请传颜色序列，单个颜色也要放在列表中')
    if len(series)>len(palette):
        source='提供的' if colors else '默认'
        raise ValueError(f'{source} colors 仅支持 {len(palette)} 个系列，本图有 {len(series)} 个系列，请按系列补足颜色')
    if point_colors and (len(series)!=1 or len(point_colors)!=len(categories)):
        raise ValueError(f'point_colors 仅用于单系列，须按原始类别顺序提供 {len(categories)} 个颜色，本图有 {len(series)} 个系列，收到 {len(point_colors)} 个颜色')
    palette=[_component_rgb(p,v,f'colors[{i}]') for i,v in enumerate(palette) if i<len(series)]
    if point_colors:
        point_colors=[_component_rgb(p,v,f'point_colors[{i}]') for i,v in enumerate(point_colors)]
    rev=lambda seq:list(reversed(seq)) if horizontal else list(seq)
    data=CategoryChartData()
    data.categories=rev(categories)
    cache=[]
    label_pt=14
    if not horizontal:
        width_hint('柱图类目',max((ln for c in categories for ln in c.split("\n")),key=lambda t:_text_span(t,label_pt)),(box[2]-36)/len(categories),label_pt)
    if len(series)>1:
        import sys
        if sum(24+_text_span(str(name),label_pt) for name,_ in series)>box[2]:
            print('柱图图例预计换行，请留出顶部空间并核对最高数据标签',file=sys.stderr)
    for name,values in series:
        if not isinstance(name,str) or not name.strip() or len(values)!=len(categories) or any(not finite(v) or not lower<=v<=upper for v in values):
            raise ValueError('Check series name, length, finite data and axis range')
        cache.append(rev([float(v) if isinstance(v,Decimal) else v for v in values]))
        data.add_series(name,cache[-1],fmt)
    kind=XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
    shape=p.slide.shapes.add_chart(kind,*map(Pt,box),data)
    ch=shape.chart
    ch.has_title=False
    ch.has_legend=len(series)>1
    if ch.has_legend:
        ch.legend.position=XL_LEGEND_POSITION.TOP
        ch.legend.include_in_layout=False
    val=ch.value_axis
    val.minimum_scale=lower
    val.maximum_scale=upper
    val.major_unit=step
    val.has_major_gridlines=lower<0
    if lower<0:
        ch.category_axis.tick_label_position=XL_TICK_LABEL_POSITION.LOW
        grid=val.major_gridlines.format.line
        grid.color.rgb=RGBColor.from_string('DEE7ED')
        grid.width=Pt(.75)
    val.tick_labels.number_format=_tick_format(step,lower,fmt)
    ch.category_axis.tick_labels.number_format='General'
    for ax in [ch.category_axis,val]:
        ax.major_tick_mark=ax.minor_tick_mark=XL_TICK_MARK.NONE
        ax.format.line.color.rgb=RGBColor.from_string('889AAC')
    plot=ch.plots[0]
    plot.gap_width=75
    plot.has_data_labels=True
    labels=plot.data_labels
    labels.position=XL_LABEL_POSITION.OUTSIDE_END
    labels.show_value=True
    labels.number_format=fmt
    for obj in [ch.font,val.tick_labels.font,ch.category_axis.tick_labels.font,labels.font]+([ch.legend.font] if ch.has_legend else []):
        obj.name=font or PROFILE['font']['latin']
        obj.size=Pt(14)
        obj.color.rgb=RGBColor.from_string(p.colors['ink'])
    for ser,rgb in zip(ch.series,palette):
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb=RGBColor.from_string(rgb)
    if point_colors:
        for pt,rgb in zip(ch.series[0].points,rev(point_colors)):
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb=RGBColor.from_string(rgb)
    for el in ch._chartSpace.xpath('.//c:axId|.//c:crossAx'):
        el.set('val',str(abs(int(el.get('val')))))
    for prop in ch._chartSpace.xpath('.//a:defRPr|.//a:rPr'):
        for tag in ('ea','cs'):
            node=OxmlElement('a:'+tag)
            node.set('typeface',font or PROFILE['font'][tag])
            prop.append(node)
    fields=dict(chart_font=font,exception=exception) if font else {}
    return p.reg(shape,'chart',chart_cache=cache,**fields)


# Index by the relationship in the input, not by slide genre.
def tracks(p,data,x,y,width,*,step=89,label_width=164,value_width=168,gap=14,emphasize=None):
    """One condition, its explanation and one comparable endpoint per row."""
    if len(data)<2 or step<65 or min(label_width,value_width)<65 or gap<6 or width-label_width-value_width-2*gap<110:
        raise ValueError('逐行对照需要至少两行，给条件、说明和同一指标留净距')
    proof=[]
    if emphasize is not None and (type(emphasize)!=int or not 1<=emphasize<=len(data)):
        raise ValueError('emphasize 用从 1 起算的重点行号')
    for i,(condition,detail,value) in enumerate(data):
        top=y+i*step
        width_hint('对照条件',condition,label_width,20,True)
        width_hint('对照读数',value,value_width-14.4,24,True)
        tag,note=label_row(p,condition,detail,x,top,width-value_width-gap,label_width=label_width,gap=gap)
        main=emphasize in (None,i+1)
        result=p.text('result' if main else 'local_result',value,x+width-value_width,
                      top-2 if main else top,value_width,center=True)
        row=(tag,note,result)
        if i: divider(p,x,x+width,prior,row)
        prior=row
        proof.extend((note,result))
    return proof


def measurement_rows(p,data,x,y,width,*,step=193,label_width=170,value_width=202,gap=15):
    """C6. Each tuple is method, condition, picture, original, panel, metric and value."""
    if not 2<=len(data)<=3 or step<124 or gap<8 or min(label_width,value_width)<100:
        raise ValueError('方法、条件、曲线和读数须能逐行对齐')
    w=width-label_width-value_width-2*gap
    if w<180:raise ValueError('曲线区太窄，缩短题签或拆页')
    paired=isinstance(data[0][-2],(tuple,list))
    if paired:
        base=data[0][-2]
        if (len(base)!=2 or len(set(base))!=2 or value_width<260 or any(
                not isinstance(row[-2],(tuple,list)) or list(row[-2])!=list(base)
                or not isinstance(row[-1],(tuple,list)) or len(row[-1])!=2 for row in data)):
            raise ValueError('两项读数按同一顺序传量名对、数值对，右侧至少留 260 pt')
        for row in data:
            for k,val in zip(*row[-2:]):
                _fit_line(k,(value_width-16)/2-18,20,True)
                _fit_line(val,(value_width-16)/2-15,24,True)
    elif any(isinstance(v,(tuple,list)) for row in data for v in row[-2:]):
        raise ValueError('不要混用单指标与双指标')
    proof=[]
    for i,(name,condition,path,original,panel,metric,value) in enumerate(data):
        top=y+i*step
        cy=top+(step-24)/2
        right=x+width-value_width
        row=[p.text('dark_label',name,x,cy-39.5,label_width),
             p.text('pale_long_label',condition,x,cy+3.5,label_width),
             p.picture(path,x+label_width+gap,top,w,step-24,original=original,panel=panel)]
        if paired:
            row.extend(compose(p,[dict(label=k,value=v) for k,v in zip(metric,value)],right,cy-39,value_width,gap=16))
        else:
            row.extend([p.text('body',metric,right,cy-46,value_width,center=True),
                        p.text('result',value,right,cy+5,value_width,center=True)])
        if i:divider(p,x,x+width,prev,row)
        prev=row
        proof.extend(row[2:])
    return proof


def strips(p,data,x,y,width,*,step=126,image_width=245,gap=22):
    """Independent thumbnails, each with a local heading and explanation."""
    if not 2<=len(data)<=3 or step<108 or image_width<80 or gap<8 or width-image_width-gap<155:
        raise ValueError('逐图短解限两三组。窄图、长解或坐标密集时换分栏或拆页')
    proof=[]
    for i,(name,path,original,scope,detail) in enumerate(data):
        top=y+i*step
        pic=p.picture(path,x,top,image_width,step-22,original=original,panel=scope)
        left=x+image_width+gap
        w=width-image_width-gap
        text_height=110 if isinstance(detail,(tuple,list)) else 77
        offset=max(0,(step-22-text_height)/2)
        title=p.text('group',name,left,top+offset,w)
        note=p.text('body',detail,left,top+offset+37,w)
        row=(pic,title,note)
        if i: divider(p,x,x+width,prior,row)
        prior=row
        proof.extend((pic,note))
    return proof


UNIT_TYPES={
    'track':('condition','detail','value'),
    'explain':('title','detail'),
    'reading':('label','value'),
    'term':('term','detail'),
    'transfer':('stage','output'),
    'pair':('title','image','original','panel','detail'),
    'strip':('title','image','original','panel','detail'),
    'shared':('title','image','original','panel','detail'),
}


def unit_kind(items):
    if not isinstance(items,(list,tuple)) or not items or not all(isinstance(i,dict) for i in items):
        raise ValueError('给同一组非空对象列表，见原生部件库')
    for kind,keys in UNIT_TYPES.items():
        if all(set(i)==set(keys) for i in items):
            return 'strip' if kind=='pair' and len(items)==3 else kind
    raise ValueError('组内按同一关系组织。不同任务分组调用，字段见 UNIT_TYPES')


def compose(p,items,x,y,width,*,step=None,**options):
    """Choose an editable unit from its data. Return the evidence shapes for claim()."""
    kind=unit_kind(items)
    if options.pop('stack',False):
        if kind not in ('pair','strip'):
            raise ValueError('stack 只用于独立图文')
        kind='strip'
    if 'shared_title' in options:
        if kind!='pair' or len(items)!=2:
            raise ValueError('shared_title 仅用于两幅图共同回答一个问题，不能与 stack 合用')
        kind='shared'
    elif p.spec.get('structure')=='shared':
        raise ValueError('共题双栏须给出 shared_title')
    data=[tuple(i[k] for k in UNIT_TYPES[kind]) for i in items]
    if any(i[k] is None or not str(i[k]).strip() for i in items for k in UNIT_TYPES[kind] if k!='panel'):
        raise ValueError('部件内容不可缺，数值请用带精度和单位的显示字符串')
    if kind in ('reading','track') and any(not isinstance(row[-1],str) for row in data):
        raise ValueError('数值请用带精度和单位的显示字符串')
    if kind not in ('track','strip','term','explain') and step is not None:
        raise ValueError('step 只给逐行说明')
    start=len(p.spec['objects'])
    if kind in ('track','strip'):
        if step is not None: options['step']=step
        proof=(tracks if kind=='track' else strips)(p,data,x,y,width,**options)
    elif kind=='shared':
        proof=_shared_columns(p,data,x,y,width,**options)
    elif kind=='explain':
        if len(data)==1:
            if options or step is not None:
                raise ValueError('单项不设序号和步距')
            p.text('group',data[0][0],x,y,width)
            proof=[p.text('body',data[0][1],x,y+36,width)]
        else:
            stride=step if step is not None else [136 if isinstance(text,(tuple,list)) else 110 for _,text in data[:-1]]
            proof=[row[-1] for row in note_rows(p,data,x,y,width,stride,**options)]
    elif kind=='reading':
        proof=readings(p,data,x,y,width,**options)
    elif kind=='transfer':
        proof=process(p,data,x,y,width,**options)
    elif kind=='term':
        stride=68 if step is None else step
        if stride<42:
            raise ValueError('短签说明行距过小')
        proof=[label_row(p,k,v,x,y+j*stride,width,**options)[1] for j,(k,v) in enumerate(data)]
    else:
        proof=[o for row in paired_columns(p,data,x=x,y=y,width=width,**options) for o in row[1:]]
    owned=[o['shape_id'] for o in p.spec['objects'][start:]]
    p.plan.setdefault('units',[]).append(dict(kind=kind,count=len(data),ids=owned))
    p.spec['unit_digest']=unit_digest(p.plan['units'])
    return proof


def bound_kind(records):
    kind=unit_kind(records)
    if kind in ('strip','pair') or any(not isinstance(v,str) or not v.strip() for r in records for v in r.values()):
        raise ValueError('records 只用于可逐项核对的单行文案。图片用原图绑定')
    return kind


def contains_records(records,units,objects):
    # Exact equality per role within one registered group, including the row order.
    from review_story import label_key
    kind=bound_kind(records)
    roles={'track':(('pale_label',),('left_single',),('result','local_result')),
           'reading':(('pale_label','group'),('result',)),
           'explain':(('group',),('body',)),
           'term':(('pale_label',),('left_single',)),
           'transfer':(('pale_label',),('structural_output',))}[kind]
    lookup={o['id']:o for o in objects}
    for u in units:
        if u['kind']!=kind or u['count']!=len(records): continue
        if all([label_key(lookup[i]['text']) for i in u['ids'] if lookup[i]['role'] in allowed]
               ==[label_key(r[key]) for r in records]
               for key,allowed in zip(UNIT_TYPES[kind],roles)):
            return True
    return False


def unit_digest(units):
    import json,hashlib
    return hashlib.sha256(json.dumps(units,sort_keys=True,separators=(',',':')).encode()).hexdigest()


def check_units(units,objects):
    """Read real role and geometry for each registered group, not page-wide counts."""
    if not isinstance(units,list):
        raise ValueError('units 必须为部件列表')
    rows={o['id']:o for o in objects}
    used=set()
    totals={}
    for u in units:
        if not isinstance(u,dict) or not isinstance(u.get('kind'),str) or u['kind'] not in UNIT_TYPES:
            raise ValueError('未知部件类型')
        kind=u['kind']
        n=u.get('count')
        ids=u.get('ids')
        if (type(n)!=int or n<1 or not isinstance(ids,list) or not ids
            or any(type(k)!=int or k not in rows or k in used for k in ids) or len(set(ids))!=len(ids)):
            raise ValueError(f'{kind} 绑定对象不存在或重复')
        used.update(ids)
        def role(key):
            return [rows[k] for k in ids if rows[k]['role']==key]
        def need(key,count):
            found=role(key)
            if len(found)!=count:
                raise ValueError(f'{kind} 缺组内 {key}，预期 {count}，实有 {len(found)}')
            return found
        def box(o):
            if not o.get('box'):
                raise ValueError(f'{kind} 缺对象几何')
            return o['box']
        if kind in ('track','strip'):
            if n<2: raise ValueError('分行至少两项')
            need('divider',n-1)
            keys=('pale_label','left_single','result') if kind=='track' else ('picture','group','body')
            prev=-math.inf
            axis=None
            def members(role_name):
                if role_name!='result':
                    return need(role_name,n)
                found=[rows[k] for k in ids if rows[k]['role'] in ('result','local_result')]
                if len(found)!=n: raise ValueError('每行必须对应一个结果')
                return found
            for row in zip(*(members(k) for k in keys)):
                (x,y,w,h),(a,b,c,d),(u,v,r,s)=map(box,row)
                if min(y,b,v)<prev-1: raise ValueError('跨行错配或重叠')
                prev=max(y+h,b+d,v+s)
                if kind=='track':
                    if a<x+w or u<a+c or max(abs(t-y-h/2) for t in (b+d/2,v+s/2))>10:
                        raise ValueError('条件、说明与结果须同行且不重叠')
                    here=x,a,u+r/2
                else:
                    if a<x+w or abs(a-u)>1 or v<=b or not (b-10<=y+h/2<=v+s+10):
                        raise ValueError('逐行图题和解释须紧邻对应图片')
                    here=x+w/2,a
                if axis and any(abs(i-j)>1 for i,j in zip(axis,here)):
                    raise ValueError('行间同类对象须对齐')
                axis=here
        elif kind=='shared':
            from hierarchy import shared_columns_error
            owned=[rows[i] for i in ids]
            if n!=2 or [o['role'] for o in owned]!=['frame','dark_label']+['picture','pale_long_label','body']*2:
                raise ValueError('共题双栏缺少原始图题文配对')
            problem=shared_columns_error(owned)
            if problem: raise ValueError(problem)
            if any(box(owned[i])[0]>=box(owned[i+3])[0] for i in (2,3,4)):
                raise ValueError('共题双栏的图、分题、说明已交换，核对提纲顺序')
        elif kind=='reading':
            tags=role('pale_label')+role('group')
            if len(tags)!=n:
                raise ValueError('读数缺对应量名')
            for a,b in zip(tags,need('result',n)):
                x,y,w,h=box(a)
                l,t,v,_=box(b)
                if abs(x+w/2-l-v/2)>1 or t<y+h-1:
                    raise ValueError('量名和读数须上下同轴，不得串列')
        elif kind=='explain':
            titles=need('group',n)
            badges=need('dark_label',n if n>1 else 0)
            for i,(title,note) in enumerate(zip(titles,need('body',n))):
                x,y,w,h=box(title)
                l,t,v,_=box(note)
                if abs(x-l)>1 or t<=y or (i+1<n and t>=box(titles[i+1])[1]):
                    raise ValueError('小标题与说明左缘对齐并逐项配对')
                if badges:
                    u,b,z,d=box(badges[i])
                    if u+z>x+1 or abs(b+d/2-y-h/2)>10:
                        raise ValueError('序号须贴对应小标题')
        elif kind=='term':
            for tag,text in zip(need('pale_label',n),need('left_single',n)):
                x,y,w,h=box(tag)
                a,b,c,d=box(text)
                if a<x+w or abs(b+d/2-y-h/2)>10:
                    raise ValueError('短签和说明须同一行')
        elif kind=='transfer':
            if n<2:raise ValueError('传递需多步')
            need('flow_arrow',n-1)
            need('pale_label',n)
            need('structural_output',n)
        else:
            if n!=2:raise ValueError('双栏对应两组图文')
            for title,image,note in zip(need('dark_label',2),need('picture',2),need('body',2)):
                x,y,w,h=box(title)
                for obj in (image,note):
                    a,b,c,d=box(obj)
                    if not x<=a+c/2<=x+w or b<y+h-1:
                        raise ValueError('两栏的标题、图片和说明必须各自同栏')
            need('divider',1)
        totals[kind]=totals.get(kind,0)+n
    return totals

def library(folder):
    """Build a portable, editable teaching specimen without private assets."""
    from rich_deck import Deck
    import json
    folder.mkdir(parents=True,exist_ok=False)
    root=folder/'units'
    src='教学模拟数据，示例仅说明版式与计算口径'
    ev=[]
    def add(point,ask,facts,link,units,**extra):
        ev.append(dict(point=point,ask=ask,facts=facts,keep=facts,link=link,source=src,units=units,**extra))
    add('噪声增强后，乙比甲少误判的次数从 1 次增至 14 次','在哪种环境下更值得换用乙？',['乙比甲少误判 1 次','乙比甲少误判 14 次'],'比较耗时和误判代价',dict(explain=3),
        points=[['甲','低噪声',8],['乙','低噪声',7],['甲','强噪声',26],['乙','强噪声',12]])
    add('强噪声下换用乙，整批耗时从 5 秒增加到 8 秒','两种方案各有什么代价？',['少误判 14 次','多耗时 3 秒'],'如何决定采用哪一种',dict(reading=2),
        cells=[['甲','误判次数','26'],['乙','误判次数','12'],['甲','整批耗时','5 秒'],['乙','整批耗时','8 秒']])
    add('强噪声下，时限从 6 秒放宽到 8 秒才可改选乙','限制处理时间后优先试哪种方案？',['只有甲满足时限','可改选乙'],'按现场要求复测',dict(transfer=3,term=3))
    root.with_suffix('.story.json').write_text(json.dumps(dict(question='报警识别方案怎样选？',answer='时限六秒时选甲，允许八秒时乙可减少误判。',evidence=ev),ensure_ascii=False,indent=2),encoding='utf8')
    d=Deck(portable=True)
    speech=[
        '这是教学模拟。我们在同一批录音上分别加入两档噪声，比较两套报警识别方案。读左边的两组柱。低噪声下两者只差一次，强噪声下从二十六次降至十二次。每批五百条，差十四次就相当于误判率相差二点八个百分点。换用乙也有代价，接下来看处理时间。',
        '还是强噪声下的这批录音。甲五秒完成，乙八秒完成。改成乙，误判可以少十四次，整批要多等三秒。这里说的是处理整批录音需要的时间，不能当作每次报警的等待时间。哪种方案更合适，要看这一批最晚何时需要处理完。',
        '先约定不能超过时限，再从能按时完成的方案中选误判次数少的。时限六秒只能用甲。允许八秒时，乙刚好来得及，在本批次里误判更少。如果要求比五秒更短，两者都不能用。只有一批录音，还要在新录音和实际设备上复测。']
    def page(i,title,scene,look):
        e=ev[i]
        return d.body(title,e['point'],'finding',src,notes=speech[i],focus=e['keep'],read=look,structure=scene)
    p=page(0,'研究结果：环境噪声与误判','notes','左图按环境对读两根柱，右侧从样本量到强噪声下的误判次数')
    chart=bars(p,(34,183,420,296),['低噪声','强噪声'],[('甲',[8,26]),('乙',[7,12])],upper=30,step=10,fmt='0')
    figure_title(p,'每批误判次数',[chart],y=131)
    notes=compose(p,[dict(title='比较条件',detail='给同一批 500 条录音分别加入两档噪声'),
                     dict(title='低噪声下的误判率',detail=('乙比甲少误判 1 次','误判率低 0.2 个百分点')),
                     dict(title='强噪声下的误判率',detail=('乙比甲少误判 14 次','误判率低 2.8 个百分点'))],489,130,437,step=126)
    p.claim(chart,*notes)
    p=page(1,'研究结果：识别精度与处理时间','focus','先查强噪声下的两行原值，再按乙相对甲的方向读两个差值')
    p.text('independent_condition','强噪声环境，两种方案分别处理同一批 500 条录音',42.2,120,883)
    tab=p.table([['方案','误判次数','整批耗时'],['甲','26','5 秒'],['乙','12','8 秒']],34,174,[260,316,316],172)
    vals=compose(p,[dict(label='乙相对甲的误判变化',value='少误判 14 次'),dict(label='乙相对甲的时间变化',value='多耗时 3 秒')],34,389,892,gap=28,framed=True,pale=False)
    p.claim(tab,*vals)
    p=page(2,'结论与讨论：处理时限与方案选择','flow','上排核对先筛时限再比较误判的顺序，下排对读两种选择和均不可用的情形。')
    steps=compose(p,[dict(stage='固定测试集',output='强噪声录音 500 条'),dict(stage='检查整批耗时',output='保留满足时限的方案'),dict(stage='比较误判',output='选误判次数少的方案')],34,134,892)
    terms=compose(p,[dict(term='不足 5 秒',detail='两者都来不及，需另测更快的方案'),
                     dict(term='限时 6 秒',detail='甲用 5 秒，乙用 8 秒，只有甲满足时限'),
                     dict(term='限时 8 秒',detail='两者都能按时完成，可改选乙，这一批少误判 14 次')],34,272,892,step=84)
    p.claim(*steps,*terms)
    d.save(root.with_suffix('.pptx'))

def comparison_matrix(p,box,rows,columns,cells,*,stub=140):
    """Keyed small multiples. Each column supplies one scale and ordered categories."""
    x,y,w,h=box
    if len(rows)<2 or len(set(rows))!=len(rows) or len(columns)<2:
        raise ValueError('需要不同的行条件与至少两列指标')
    keys={(r,c) for r in rows for c in columns}
    if set(cells)!=keys:
        raise ValueError(f'核对行列，缺失 {keys-set(cells)}，多出 {set(cells)-keys}')
    cw=(w-stub)/len(columns); rh=(h-46)/len(rows)
    if cw<180 or rh<100:raise ValueError('图区不足，请分组拆页')
    out=[]
    for j,(c,spec) in enumerate(columns.items()):
        cats=spec['categories']
        if len(set(cats))!=len(cats) or any(set(cells[r,c])!=set(cats) for r in rows):
            raise ValueError(f'{c} 各行须包含同一组类别，缺测不能填零')
        opts={k:v for k,v in spec.items() if k!='categories'}
        left=x+stub+j*cw
        out.append(p.text('pale_label',c,left+6,y,cw-12))
        for i,r in enumerate(rows):
            top=y+46+i*rh
            if not j:out.append(p.text('dark_label',r,x,top+rh/2-21,stub-8))
            out.append(bars(p,(left+6,top,cw-12,rh-6),cats,
                            [(f'{r} {c}',[cells[r,c][k] for k in cats])],**opts))
    return out


def mechanism_pair(p,box,start,end,paths,*,hypothesis=True):
    """Two parallel mediators with visible evidence and a shared endpoint."""
    x,y,w,h=box
    if len(paths)!=2 or len({a for a,b in paths})!=2 or any(not b.strip() for a,b in paths):
        raise ValueError('每条路径给出独立节点和判别依据')
    if w<620 or h<210:raise ValueError('分支区过小')
    if not isinstance(hypothesis,bool):raise ValueError('明确推测或已验证')
    side=w*.21; mid=x+w/2; cy=y+h*.25+18
    a=stage(p,start,x,cy-21,side)[0]
    z=stage(p,end,x+w-side,cy-21,side)[0]
    out=[a,z]
    for i,(name,test) in enumerate(paths):
        yy=y+i*h/2
        node,desc=stage(p,('假说：' if hypothesis else '')+name,mid-w*.19,yy,w*.38,test,kind='pale_label')
        out.extend([node,desc])
        out.extend(flow_link(p,a,node,bend_x=x+w*.26))
        out.extend(flow_link(p,node,z,bend_x=x+w*.74))
    return out



def matrix_evidence(rows,columns,cells,source):
    """One evidence item per chart for native binding and scale checks."""
    return [dict(source=source,point=f'{r}的{c}为'+ '、'.join(f'{k} {cells[r,c][k]}' for k in spec['categories']),
                 keep=[r,c],need=['chart'],scale_group=c,link=f'沿{c}列核对其他条件，再按{r}横读。',
                 points=[[f'{r} {c}',k,cells[r,c][k]] for k in spec['categories']])
            for r in rows for c,spec in columns.items()]


def bind_figures(*paths,axis=None,readouts=None):
    """Bind rendered panels in the outline. Original/scope still belongs to Page.picture."""
    from pathlib import Path
    from hashlib import sha256
    from PIL import Image
    panels=[]
    for path in paths:
        with Image.open(path) as im:
            panels.append(dict(pixels=list(im.size),sha256=sha256(Path(path).read_bytes()).hexdigest()))
    if not panels:raise ValueError('需要实际入稿的图片')
    if len({v['sha256'] for v in panels})!=len(panels):
        raise ValueError('同一图在一个判断中只绑定一次；重复展示不会增加独立证据')
    info=dict(figures=panels)
    if axis is not None:info['figure_axis']=axis
    if readouts is not None:info['figure_rows']=readouts
    from review_story import validate_arrangement
    validate_arrangement(info)
    return info


def figure_space(pixels,box,*,side=338,below=132,gutter=18,caption=38):
    """Return two budgets in pt without distorting the original. No font shrink."""
    x,y,w,h=box
    a,b=pixels
    if not all(math.isfinite(z) and z>0 for z in (w,h,a,b,side,below,gutter)) or not 0<=caption<h:
        raise ValueError('核实图幅、版心和图题预留')
    areas=[]
    for name,fw,fh,rest in [('并排',w-side-gutter,h-caption,(x+w-side,y,side,h)),
                           ('上下',w,h-below-gutter-caption,(x,y+h-below,w,below))]:
        if min(fw,fh)<=0:continue
        scale=min(fw/a,fh/b)
        dw,dh=scale*a,scale*b
        top=y+(fh-dh)/2
        areas.append(dict(layout=name,image=(x+(fw-dw)/2,top,dw,dh),caption_y=top+dh+4,other=rest))
    if not areas:raise ValueError('无剩余图区，缩短说明或拆分问题')
    return sorted(areas,key=lambda r:r['image'][2]*r['image'][3],reverse=True)


def partition(p,x,y,width,total_label,total,groups,*,unit='',gap=20):
    """Native horizontal brace for disjoint parts of a known count. Returns claim objects."""
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement
    if (not 2<=len(groups)<=5 or not isinstance(total_label,str) or not total_label.strip()
            or not isinstance(unit,str) or type(total)!=int or total<=0
            or not all(isinstance(k,str) and k.strip() and type(v)==int and v>=0 for k,v in groups)
            or len({k.strip() for k,v in groups})!=len(groups) or sum(v for k,v in groups)!=total):
        raise ValueError('分组要互斥且覆盖总体，给出不重复的组名、非负整数及正确合计')
    col=(width-gap*(len(groups)-1))/len(groups)
    if gap<8 or col<110:raise ValueError('分支太密，改用表格')
    name=f'{total_label}（{total}{unit}）'
    _fit_line(name,width-22,20,True)
    for k,v in groups:
        _fit_line(k,col-24,20,True)
        _fit_line(str(v)+unit,col-16,24,True)
    top=p.text('dark_label',name,x,y,width)
    # Editable DrawingML curve. No rotation, so geometry and edit handles stay inside the gap.
    left=x+col/2
    w=width-col
    a=p.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Pt(left),Pt(y+50),Pt(w),Pt(22))
    paint(a,None,p.line_color)
    a.line.width=Pt(1.8)
    sp=a._element.spPr
    root=OxmlElement('a:custGeom')
    sp.replace(sp.find(qn('a:prstGeom')),root)
    def child(parent,tag,**attrs):
        el=OxmlElement('a:'+tag)
        for k,v in attrs.items():el.set(k,str(v))
        parent.append(el)
        return el
    for tag in ('avLst','gdLst','ahLst','cxnLst'):child(root,tag)
    child(root,'rect',l='l',t='t',r='r',b='b')
    W=round(w*100);m=W//2;d=1300
    path=child(child(root,'pathLst'),'path',w=W,h=2200,fill='none',stroke=1)
    def cmd(kind,*pts):
        el=child(path,kind)
        for u,v in pts:child(el,'pt',x=u,y=v)
    cmd('moveTo',(0,2200))
    cmd('quadBezTo',(0,1100),(d,1100))
    cmd('lnTo',(m-d,1100))
    cmd('quadBezTo',(m,1100),(m,0))
    cmd('quadBezTo',(m,1100),(m+d,1100))
    cmd('lnTo',(W-d,1100))
    cmd('quadBezTo',(W,1100),(W,2200))
    p.reg(a,'shape',outline_usage='decoration',exception='原生分组括号，表示总体与互斥子组的归属，没有时序或因果')
    values=compose(p,[dict(label=k,value=str(v)+unit) for k,v in groups],x,y+81,width,gap=gap)
    return [top,a,*values]

def paired_bars(p, box, categories, panels, *, axis, fmt="0.0", horizontal=False, gap=24):
    """Compare two conditions with the same measurement and ordered series.
    panels = [(caption, {series: {category: value}}), ...]. axis=(min,max,step).
    Use open: followed by the shared basis. Captions must include units.
    """
    x,y,w,h=box
    left,right=(w-gap)/2,(w+gap)/2
    if (len(panels)!=2 or not categories or len(set(categories))!=len(categories) or
        min(x,y)<0 or x+w>p.content_limits[0] or y+h>p.content_limits[1] or
        left<280 or h<207 or gap<12):
        raise ValueError('并排同尺度双图须有两组、唯一类别、足够图幅与净距')
    names=list(panels[0][1])
    if not names or len(names)>4 or panels[0][0]==panels[1][0]:
        raise ValueError('写明不同条件和一至四个对应系列')
    low,high,step=axis
    for title,series in panels:
        _fit_line(title,left-15,18,True)
        if set(series)!=set(names):
            raise ValueError(f'{title} 系列不对应，缺测请单列说明')
        for name,values in series.items():
            if set(values)!=set(categories):
                raise ValueError(f'{title} / {name} 请核对类别 {set(values)^set(categories)}，勿用零代缺失')
            for k,v in values.items():
                if type(v) not in (int,float) or not math.isfinite(v) or not low<=v<=high:
                    raise ValueError(f'{title} / {name} / {k} 读数 {v!r} 非有效实数或不在共用轴内')
    charts=[]
    for j,(title,series) in enumerate(panels):
        c=bars(p,(x+j*right,y+40,left,h-40),categories,
               [(name,[series[name][k] for k in categories]) for name in names],
               lower=low,upper=high,step=step,fmt=fmt,horizontal=horizontal)
        figure_title(p,title,[c],y)
        charts.append(c)
    return charts


def evidence_columns(p,box,items,*,gap=20,lines=2,glyph_px=None):
    """Two or three independent tests. Each item is (heading,path,original,panel,interpretation).
    Use parallel. Reserve the same height for each interpretation, not a fixed image ratio.
    """
    from PIL import Image
    x,y,w,h=box
    n=len(items)
    if (n not in (2,3) or p.spec.get('structure')!='parallel' or lines not in (1,2,3)
        or x<0 or y<0 or x+w>p.content_limits[0] or y+h>p.content_limits[1] or gap<14):
        raise ValueError('用 parallel，在正文区内排两或三组独立图证，预留一至三行解读')
    col=(w-gap*(n-1))/n
    pic_h=h-79-36*lines
    if col<235 or pic_h<118:raise ValueError('先增大图位或改用上下排，勿缩正文')
    if glyph_px is not None and (len(glyph_px)!=n or any(type(k) not in (int,float) or not math.isfinite(k) or k<=0 for k in glyph_px)):
        raise ValueError('逐图传入原图中必要字形的实测像素高度')
    import sys
    if n==3 and glyph_px is None:
        print('三栏优先用结构、形貌等可辨对象。需读坐标时先量原图必要字高并传 glyph_px，放映不清就扩大主图或外置关键读数。',file=sys.stderr)
    for idx,(heading,path,original,panel,note) in enumerate(items):
        _fit_line(heading,col-18,20,True)
        if panel and not original:raise ValueError(f'{heading} 子图须给原件')
        with Image.open(path) as im:
            iw,ih=im.size
        scale=min((col-18)/iw,pic_h/ih)
        if glyph_px is not None:
            height=scale*glyph_px[idx]
            print(f'{heading} 必要字形可见高度约 {height:.1f} pt（墨迹，非字号）。'+('优先放大或在图外补足名称和读数。' if height<10 else '请核实放映画面。'),file=sys.stderr)
        if scale*iw < col*.51:
            raise ValueError(f'{heading} 图幅过窄，考虑纵向组图或扩大可用高度')
        if not isinstance(note,str) or not note.strip() or _text_span(note,18)>(col-54)*lines:
            raise ValueError(f'{heading} 图下解释超出 {lines} 行预算，先去掉可直接读出的复述')
    groups=[]
    for j,(heading,path,original,panel,note) in enumerate(items):
        a=x+j*(col+gap)
        frame,label=p.panel(heading,a,y,col,h)
        pic=p.picture(path,a+9,y+52,col-18,pic_h,original=original,panel=panel)
        desc=p.text('body',note,a+7,y+60+pic_h,col-14,parent=label)
        p.bottom(frame,desc)
        groups.append((pic,desc))
    return groups


def threshold_label(metric,limit,rule,fmt):
    """Preserve significant places and never round a limit to the wrong side."""
    import re
    if not isinstance(fmt,str) or not re.fullmatch(r'0(?:\.0{1,12})?',fmt):
        raise ValueError('判据图格式用 0 或 0.00 等定点格式，最多十二位小数')
    number=Decimal(str(limit))
    if not number.is_finite():raise ValueError('判据必须为有限值')
    places=max(len(fmt.partition('.')[2]),-number.normalize().as_tuple().exponent)
    if places>12:raise ValueError('判据小数超过十二位，调整单位再作图')
    unit=re.search(r'[（(]([^()（）]{1,16})[）)]$',metric)
    suffix=(' '+unit[1].strip()) if unit and not re.search('[一-鿿]',unit[1]) else ''
    return {'<=':'上限 ','>=':'下限 '}[rule]+format(number,f'.{places}f')+suffix


def threshold_plot(p,box,rows,*,metric,limit,rule,axis,fmt='0.0'):
    """Editable independent observations against a constant limit. rows=[(category, value), ...].
    rule is <= or >=. axis=(min,max,step). Use the same raw unit in values, limit and axis.
    """
    from pptx.enum.chart import XL_MARKER_STYLE
    from pptx.enum.dml import MSO_LINE_DASH_STYLE
    from hierarchy import bad_format
    if not isinstance(metric,str) or not metric.strip() or metric.lstrip().startswith('=') or rule not in ('<=','>='):
        raise ValueError('给出量名与单位，rule 为 <= 或 >=。严格不等式请另作图。')
    import re
    if not isinstance(fmt,str) or not re.fullmatch(r'0(?:\.0+)?',fmt) or bad_format(fmt):
        raise ValueError('数字格式用 0 或 0.00，百分数按百分数值传入并在量名写 %')
    lo,hi,tick=axis
    finite=lambda v:type(v) in (int,float) and math.isfinite(v)
    if not all(map(finite,[lo,hi,tick,limit])) or not lo<limit<hi or not 0<tick<=hi-lo:
        raise ValueError('给参照线两侧留出显示范围，步长需为正')
    x,y,w,h=box
    if len(rows)<2 or w<230 or h<155 or min(x,y)<0 or x+w>p.content_limits[0] or y+h>p.content_limits[1]:
        raise ValueError('至少两个类别，核对图位和可用版心')
    names=[];values=[]
    for k,v in rows:
        if not isinstance(k,str) or not k.strip() or k!=k.strip() or k.startswith('=') or k in names:
            raise ValueError('每个类别需要唯一的非空名称，不得使用公式')
        if not finite(v) or not lo<=v<=hi:
            raise ValueError(f'{k} 超出范围或读数缺失。不得以 0 替代缺测。')
        _fit_line(k,(w-50)/len(rows)-4,14)
        names.append(k);values.append(v)
    name=threshold_label(metric,limit,rule,fmt)
    if metric==name or metric!=metric.strip():raise ValueError('量名和判据不可重名，去掉首尾空格')
    data=CategoryChartData();data.categories=names
    data.add_series(metric,values,fmt)
    data.add_series(name,[limit]*len(names),fmt)
    shape=p.slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,*map(Pt,box),data)
    ch=shape.chart
    ch.has_title=False;ch.has_legend=True
    ch.legend.position=XL_LEGEND_POSITION.TOP;ch.legend.include_in_layout=False
    obs,ref=ch.series
    obs.format.line.fill.background()
    obs.marker.style=XL_MARKER_STYLE.CIRCLE;obs.marker.size=10
    obs.marker.format.fill.solid()
    obs.marker.format.fill.fore_color.rgb=RGBColor.from_string(p.colors['blue'])
    obs.marker.format.line.color.rgb=RGBColor.from_string(p.colors['blue'])
    ref.marker.style=XL_MARKER_STYLE.NONE
    ref.format.line.width=Pt(2)
    ref.format.line.dash_style=MSO_LINE_DASH_STYLE.DASH
    ref.format.line.color.rgb=RGBColor.from_string(p.colors['red'])
    for ser in (ref,obs):ser.smooth=False
    val=ch.value_axis;cat=ch.category_axis
    val.minimum_scale=lo;val.maximum_scale=hi;val.major_unit=tick
    val.has_major_gridlines=True
    val.major_gridlines.format.line.color.rgb=RGBColor.from_string(p.colors['divider'])
    val.major_gridlines.format.line.width=Pt(.6)
    cat.tick_label_position=XL_TICK_LABEL_POSITION.LOW
    cat.tick_labels.number_format='General'
    places=max(0,*(-Decimal(str(v)).normalize().as_tuple().exponent for v in (lo,tick)))
    val.tick_labels.number_format='0'+('.'+'0'*places if places else '')
    for ax in (cat,val):
        ax.major_tick_mark=ax.minor_tick_mark=XL_TICK_MARK.NONE
        ax.format.line.color.rgb=RGBColor.from_string(p.colors['divider'])
    for font in (ch.font,ch.legend.font,cat.tick_labels.font,val.tick_labels.font):
        font.name=PROFILE['font']['latin'];font.size=Pt(14)
        font.color.rgb=RGBColor.from_string(p.colors['ink'])
    for node in ch._chartSpace.xpath('.//c:axId|.//c:crossAx'):
        node.set('val',str(abs(int(node.get('val')))))
    for prop in ch._chartSpace.xpath('.//a:defRPr|.//a:rPr'):
        for tag in ('ea','cs'):
            node=OxmlElement('a:'+tag);node.set('typeface',PROFILE['font'][tag]);prop.append(node)
    p.plan.setdefault('threshold_plots',[]).append(dict(id=shape.shape_id,metric=metric,reference=name,
        labels=names,values=values,limit=limit,rule=rule,axis=list(axis),reference_format=fmt))
    return p.reg(shape,'chart',chart_cache=[values,[limit]*len(values)])

