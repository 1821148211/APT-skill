"""Editable scientific slides. Keep the protected master and the native component API."""
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
from rich_deck import NativeDeck, Page
from evidence_parts import grid, bars, readings, note_rows, process, flow_link, interval_plot, paired_bars, category_grid, point_to, figure_title, axis_positions
from diagrams import Sketch, annotated
from native_story import figure, render
from template_guard import donor_path, protect_new, slide_outputs
from delivery_preflight import presentation_slide_parts
from run import write_outputs


class Talk(NativeDeck):

    def __init__(self, title=None, *, portable=None, library=None, outline=None, **options):
        from deck_review import validate_outline
        self.outline=validate_outline(outline or [])
        self._planned=0
        self.library=library
        if library is not None:
            if portable:raise ValueError("版式库与匿名稿不能同时指定")
            portable=False
        if portable is None:
            roles = ['body']
            if title:
                roles.append('closing')
            if options.get('paper'):
                roles.append('paper_opening')
            portable = not all(donor_path(k).is_file() for k in roles)
        if not portable and title:
            for field in ('presenter', 'date'):
                options.setdefault(field, '')
        super().__init__(title, portable=portable, **options)

    def page(self, header, lead, source='', notes=''):
        """Return a native Page. The heading may be omitted if it would be redundant."""
        if not isinstance(header, str) or not header.strip():
            raise ValueError('请给出页眉')
        self._check_prior()
        if self.outline:
            if self._planned>=len(self.outline) or self.outline[self._planned]['title']!=header:
                raise ValueError(f'正文页 {header} 与制作前页纲顺序不符')
        p=self.body(header, lead, None, source, notes)
        if self.outline:p.plan['intent']=self.outline[self._planned]
        self._planned+=1
        return p

    def _check_prior(self):
        if not self._planned or not self.outline:return
        from deck_review import inventory,verify_content
        rows=inventory(self.p)
        plans={str(k):v['intent'] for k,v in self.plan.items() if v.get('intent')}
        rows={n:v for n,v in rows.items() if n in plans}
        errors=verify_content(rows,plans,len(self.outline))
        if errors:raise ValueError('生成暂停。'+' '.join(errors))

    def compose(self, header, lead, source, content, *, points=None, notes='', base='.'):
        """Add a recipe page without requiring a workflow or duplicate source fields."""
        from story_plan import resolve
        e = dict(content=content, points=points or [])
        kind, structure = resolve(e)
        if kind=='measurements':
            from PIL import Image
            from story_plan import measurement_layout, pictures, art
            ratios=[]
            for name in pictures(kind,content):
                with Image.open(art(Path(base),name)[0]) as im:
                    ratios.append(im.width/im.height)
            structure=measurement_layout(kind,content[kind],structure,ratios)
        p=self.page(header,lead,source,notes)
        return render(p,e,Path(base),kind,structure)

    def save(self, path):
        path = Path(path)
        if path.suffix.lower() != '.pptx' or not self.plan or self.closed:
            raise ValueError('请用含正文的新演示稿另存为 .pptx')
        if path.exists() or path.is_symlink():
            raise ValueError(f'保留已有文件 {path}')
        if self.outline and self._planned!=len(self.outline):raise ValueError('页纲尚有未制作的正文页')
        self._check_prior()
        self._finish()
        buf = BytesIO()
        self.p.save(buf)
        with ZipFile(buf) as z:
            parts = presentation_slide_parts(z)
            if len(parts) != len(self.pages):
                raise ValueError('请用 page 或 compose 新建各页')
            issues = list(protect_new(z, parts, self.contract))
            if issues:
                raise ValueError(f'固定模板有变化 {issues}')
        path.parent.mkdir(parents=True, exist_ok=True)
        data=buf.getvalue()
        if self.library is not None:data=library_copy(data,self.library)
        write_outputs(slide_outputs(path, data, self.plan))
        self.closed = True
        return path


class TemplatePage(Page):

    @classmethod
    def attach(cls, slide, primary, source, **kwargs):
        """Use the same components in the actual writable area of a supplied slide."""
        return cls.on_template(slide, primary=primary, source=source,
                               read='', focus=[], structure=None, **kwargs)


LABEL_ROLES = dict(section="dark_label", stage="dark_capsule",
                   subtopic="pale_long_label", condition="pale_label",
                   finding="local_result", caption="figure_title")

def labels(p, boxes, titles, *, role, parent=None, style=None):
    """Place aligned sibling labels in (x,y,width) slots. Return native nodes for flow_link."""
    from evidence_parts import _text_span
    boxes,titles=list(boxes),list(titles)
    if not boxes or len(boxes)!=len(titles) or role not in LABEL_ROLES:
        raise ValueError("请按角色给出成对的题名和位置")
    kind=style or LABEL_ROLES[role]
    if not style and parent is not None:
        outer=LABEL_ROLES.get(parent,parent)
        if outer in ('dark_label','dark_capsule') and role in ('section','stage'):
            role,kind='subtopic',LABEL_ROLES['subtopic']
        elif outer==kind and kind in ('pale_long_label','pale_label'):
            kind='group'
    if kind not in {*LABEL_ROLES.values(),"group","subheading"}:
        raise ValueError("未知标题样式")
    widths=[_text_span(t,20,True) for t in titles]
    capsule=kind in ("pale_label","dark_capsule")
    cap=max(72,max(widths)+36)
    jobs=[]
    for (x,y,w),t,v in zip(boxes,titles,widths):
        tw=min(w,cap) if capsule else w
        if not t.strip() or '\n' in t or v+(36 if capsule else 42 if kind=="subheading" else 15)>tw:
            need=v+(36 if capsule else 42 if kind=="subheading" else 15)
            raise ValueError(f"同级题名需要更宽区域或改短：{t}，当前 {tw:.1f} pt，按字宽和内边距至少 {need:.1f} pt。调宽时核对相邻说明，不缩字号。")
        if kind=="dark_capsule":
            from native_style import check_stage_title
            check_stage_title(t)
        jobs.append((t,x+(w-tw)/2,y,tw))
    if getattr(p,'check_purpose',False) and style and style!=LABEL_ROLES[role]:
        raise ValueError('整稿不允许用 style 覆盖职责，嵌套组用 parent')
    nodes=[p.text(kind,t,x,y,w,42 if kind=="dark_label" else 36,center=kind!="subheading")
           for t,x,y,w in jobs]
    for node in nodes:
        p.plan.setdefault('purposes',{})[str(node.shape_id)]=[role,kind]
    return nodes

def peers(p, boxes, titles, *, role="section", parent=None, frame=False, style=None):
    """Draw sibling titles together. Return the usable rectangle under each."""
    boxes=list(boxes)
    inset=8 if frame else 0
    if any(h<=50+inset or w<=2*inset for x,y,w,h in boxes):
        raise ValueError("题下需留出内容空间")
    nodes=labels(p,[(x,y,w) for x,y,w,h in boxes],titles,role=role,parent=parent,style=style)
    areas=[]
    for (x,y,w,h),node in zip(boxes,nodes):
        offset=node.height.pt+8
        if frame:
            f=p.frame(x,y,w,h)
            node._element.addprevious(f._element)
            p.plan.setdefault('section_frames',[]).append([f.shape_id,node.shape_id])
        areas.append((x+inset,y+offset,w-2*inset,h-offset-inset))
    return areas


def library_copy(data, original):
    """Move validated native pages onto the pinned local slide library."""
    from hashlib import sha256
    from copy import deepcopy
    from pptx import Presentation
    from rich_deck import fill_field, _speaker_notes
    from template_guard import template_differences
    raw=Path(original).read_bytes()
    if sha256(raw).hexdigest()!="f28b12236a1231ba2e7ed747d3a961088330857722747371cb6e7edea8ec54b9":
        raise ValueError("此入口仅供已核对的本地版式库。其他模板用 TemplatePage.attach")
    dst=Presentation(BytesIO(raw))
    src=Presentation(BytesIO(data))
    base=dst.slides[3]
    layout=base.slide_layout
    cover=dst.slide_masters[3].slide_layouts[5]
    ids=dst.slides._sldIdLst
    for item in list(ids):
        dst.part.drop_rel(item.rId)
        ids.remove(item)
    page_map={}
    for n,s in enumerate(src.slides,1):
        name=Path(str(s.slide_layout.part.partname)).name
        if name not in ('slideLayout7.xml','slideLayout8.xml'):raise ValueError('配套版式映射不明')
        body=name=='slideLayout8.xml'
        t=dst.slides.add_slide(layout if body else cover)
        t._element[:]=[deepcopy(a) for a in s._element]
        t._element.attrib.update(s._element.attrib)
        t.__dict__.pop('shapes',None)
        t.__dict__.pop('placeholders',None)
        if body:
            page_map[n]=4
            old=t.shapes[0]
            if old.name=='研究阶段页眉':
                header=deepcopy(base.shapes[0]._element)
                header.xpath('./p:nvSpPr/p:cNvPr')[0].set('id',str(old.shape_id))
                value=old.text
                old._element.getparent().replace(old._element,header)
                fill_field(t.shapes[0],value,header=True)
        refs={}
        for r in s.part.rels.values():
            k=r.reltype.rsplit('/',1)[-1]
            if k=='slideLayout':continue
            if k=='notesSlide':
                _speaker_notes(t,s.notes_slide.notes_text_frame.text)
            elif k=='image':
                _,refs[r.rId]=t.part.get_or_add_image_part(BytesIO(r.target_part.blob))
            elif k=='chart' or r.is_external:
                refs[r.rId]=t.part.relate_to(r.target_ref if r.is_external else r.target_part,r.reltype,r.is_external)
            else:raise ValueError(f"版式库迁移尚未支持 {k}，保留原资源，改用配套模板")
        for el in t._element.iter():
            for key,v in el.attrib.items():
                if key.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'):
                    el.set(key,refs[v])
    out=BytesIO()
    dst.save(out)
    with ZipFile(out) as z:
        if len(set(z.namelist()))!=len(z.namelist()):raise ValueError('版式库资源重名')
    issues=list(template_differences(BytesIO(raw),BytesIO(out.getvalue()),page_map))
    if issues:raise ValueError(issues)
    return out.getvalue()
def axis_guides(p, picture, positions, *, axis='x', span=(0,1), color='197354', weight=1.25):
    """Draw editable reference lines at author-verified fractions of a displayed panel."""
    from math import isfinite
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_CONNECTOR,MSO_SHAPE_TYPE
    from pptx.enum.dml import MSO_LINE_DASH_STYLE
    pos=list(positions)
    if (picture.part is not p.slide.part or picture.shape_type!=MSO_SHAPE_TYPE.PICTURE
            or picture.rotation or any((picture.crop_top,picture.crop_bottom,picture.crop_left,picture.crop_right))
            or picture._element.xpath('.//a:xfrm[@flipH="1" or @flipV="1" or @flipH="true" or @flipV="true"]')):
        raise ValueError('读数线需要本页未旋转、翻转或再次裁剪的原图或放大图')
    a,b=span
    if (axis not in ('x','y') or not pos or not 0<=a<b<=1 or not isfinite(weight) or weight<=0
            or not all(0<=v<=1 for v in pos) or len(set(pos))!=len(pos)):
        raise ValueError('按图片可见区域给出 0 到 1 的读数位置及正向线段范围')
    ink=RGBColor.from_string(color.lstrip('#'))
    def point(x,y):
        return round(picture.left+x*picture.width),round(picture.top+y*picture.height)
    lines=[]
    for v in pos:
        start,end=(point(v,a),point(v,b)) if axis=='x' else (point(a,v),point(b,v))
        line=p.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*start,*end)
        line.name=f'axis_guide_{axis}_{picture.shape_id}_{line.shape_id}'
        line.line.color.rgb=ink
        line.line.width=Pt(weight)
        line.line.dash_style=MSO_LINE_DASH_STYLE.DASH
        lines.append(line)
    return lines


def locate_region(p, picture, bounds, *, crop=None, color=None, weight=1.5):
    """Map a box in the original source coordinates into an uncropped Page.picture."""
    from math import isfinite
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
    if picture.part is not p.slide.part or picture.shape_type!=MSO_SHAPE_TYPE.PICTURE or picture.rotation or any((picture.crop_top,picture.crop_bottom,picture.crop_left,picture.crop_right)) or picture._element.xpath('.//a:xfrm[@flipH="1" or @flipV="1"]'):
        raise ValueError("请使用本页未旋转、未翻转、未二次裁剪的原生图片")
    x,y,r,b=bounds
    x0,y0,x1,y1=(0,0,1,1) if crop is None else crop
    if not all(map(isfinite,(x,y,r,b,x0,y0,x1,y1,weight))) or not (x0<=x<r<=x1 and y0<=y<b<=y1 and weight>0):
        raise ValueError("定位区超出可见裁图，请在同一坐标系核实原图和裁区")
    ink=RGBColor.from_string((color or p.colors["red"]).lstrip("#"))
    sx,sy=picture.width/(x1-x0),picture.height/(y1-y0)
    a=p.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,round(picture.left+(x-x0)*sx),
        round(picture.top+(y-y0)*sy),round((r-x)*sx),round((b-y)*sy))
    a.fill.background()
    a.line.color.rgb=ink
    a.line.width=Pt(weight)
    a.name=f"region_{picture.shape_id}_{a.shape_id}"
    p.plan.setdefault('region_links',[]).append([picture.shape_id,a.shape_id,
        [(x-x0)/(x1-x0),(y-y0)/(y1-y0),(r-x0)/(x1-x0),(b-y0)/(y1-y0)]])
    return a

def stages(p, box, tasks, *, numbered=True, gap=38):
    """Ordered short stages above explanations. For concurrent groups use peers."""
    x,y,w,h=box
    tasks=list(tasks)
    if len(tasks)<2 or h<82 or gap<24:
        raise ValueError("请给至少两个有先后顺序的阶段及足够的说明和箭头空间")
    cell=grid(box,columns=[1]*len(tasks),rows=[1],gap_x=gap)
    slots=[cell(0,i)[:3] for i in range(len(tasks))]
    titles=[(f'{i+1:02} ' if numbered else '')+t for i,(t,_) in enumerate(tasks)]
    nodes=labels(p,slots,titles,role="stage")
    for i,(a,b) in enumerate(zip(nodes,nodes[1:])):
        end=a.left.pt+a.width.pt
        center=(end+b.left.pt)/2
        p.arrow(center-15,y+7,30,22)
    notes=[p.text('body',detail,u,y+42,width,center=True)
           for (u,_,width),(_,detail) in zip(slots,tasks)]
    return list(zip(nodes,notes))

def open_heading(p,box,title):
    """An open heading and native divider, returning the remaining area."""
    from evidence_parts import _text_span
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    x,y,w,h=box
    tw=_text_span(title,20,True)+48
    if tw>w or h<=47:raise ValueError("开放标题或题下空间不足")
    p.text('subheading',title,x,y,tw)
    if w-tw>=44:
        a=p.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Pt(x+tw+12),Pt(y+17),Pt(x+w),Pt(y+17))
        a.line.color.rgb=RGBColor.from_string(p.colors['divider'])
        a.line.width=Pt(1)
    return x,y+47,w,h-47


def flow(p,box,columns,*,gap=44):
    """Adjacent columns: split from one, merge into one or pair by row."""
    from evidence_parts import _text_span
    x,y,w,h=box
    cols=[(role,list(names)) for role,names in columns]
    if len(cols)<2 or gap<24 or any(not items or role not in ('stage','condition','subtopic') for role,items in cols):
        raise ValueError('传入相邻的短阶段、对象或模块列，留出箭头空间')
    counts=[len(items) for _,items in cols]
    if any(a!=b and min(a,b)!=1 for a,b in zip(counts,counts[1:])):
        raise ValueError('多对多关系请逐条用 flow_link 指定，不猜测连接')
    minimum=[max(72,max(_text_span(t,20,True) for t in names)+(36 if role!='subtopic' else 24)) for role,names in cols]
    slack=w-sum(minimum)-gap*(len(cols)-1)
    if slack<0 or h<36+(max(counts)-1)*52:raise ValueError('流程图空间不足，扩区或精简节点名称')
    pitch=min(78,(h-36)/max(1,max(counts)-1))
    widths=[m+slack/len(cols) for m in minimum]
    nodes=[]
    for (role,names),width in zip(cols,widths):
        slots=[(x,y+h/2-18+(i-(len(names)-1)/2)*pitch,width) for i in range(len(names))]
        nodes.append(labels(p,slots,names,role=role))
        x+=width+gap
    for left,right in zip(nodes,nodes[1:]):
        for j in range(max(len(left),len(right))):
            a,b=left[j%len(left)],right[j%len(right)]
            if abs(a.top-b.top)<2:flow_link(p,a,b)
            else:flow_link(p,a,b,bend_x=(a.left.pt+a.width.pt+b.left.pt)/2)
    return nodes


def _fit_columns(room,weights,mins):
    """Allocate remaining space by aspect ratio after fitting each label."""
    if room<sum(mins) or min(weights)<=0:raise ValueError('图面和题名放不下，请调整分组或栏宽')
    # Maximize common plot height subject to intrinsic title and reading widths.
    widths=[0]*len(weights)
    free=set(range(len(weights)))
    while free:
        scale=room/sum(weights[j] for j in free)
        tight={j for j in free if weights[j]*scale<mins[j]}
        if not tight:
            for j in free:widths[j]=weights[j]*scale
            break
        for j in tight:widths[j]=mins[j];room-=mins[j]
        free-=tight
    return widths


def _aspect(art):
    from research_layout import _unpack
    _,(w,h)=_unpack(art)
    return w/h


def evidence_band(p,box,items,*,role='subtopic',gap=18,frame=False,shared=None):
    """Independent findings stay beside their sources. One shared finding uses one common destination."""
    from evidence_parts import _text_span
    from research_layout import _insert
    x,y,w,h=box
    items=list(items)
    if not items:raise ValueError('请提供需要并读的证据')
    if shared is not None:
        if len(items)<2 or not shared.strip() or _text_span(shared,24,True)>w-16:
            raise ValueError('共同结果需对应多路证据，且能在版心内完整读出')
        if any(i.get('finding') for i in items):raise ValueError('各自有读数时直接配图，不要重复写共用结果')
        h-=94
    mins=[];weights=[]
    for item in items:
        title=item['title']
        if shared is None and not item.get('finding','').strip():raise ValueError('每组写出实际读数或发现')
        if ('art' in item)==callable(item.get('draw')):raise ValueError('每项提供 art 原图或 draw 绘制函数之一')
        minimum=max(_text_span(title,20,True)+42,_text_span(item.get('finding',''),20,True)+16+16*frame)
        mins.append(minimum)
        weights.append(item['weight'] if 'weight' in item else _aspect(item['art']) if 'art' in item else 1)
    if h<160:raise ValueError('请给证据和读数留足高度')
    widths=_fit_columns(w-gap*(len(items)-1),weights,mins)
    boxes=[];left=x
    for width in widths:
        boxes.append((left,y,width,h));left+=width+gap
    areas=peers(p,boxes,[i['title'] for i in items],role=role,frame=frame)
    result=[]
    for item,(u,v,width,height) in zip(items,areas):
        slot=(u,v,width,height-(46 if shared is None else 0))
        obj=_insert(p,item['art'],slot) if 'art' in item else item['draw'](p,slot)
        if shared is None:
            note=p.text('local_result',item['finding'],u,v+height-38,width,center=True)
            if getattr(obj,'shape_id',None):p.plan.setdefault('evidence_pairs',[]).append([obj.shape_id,note.shape_id])
        else:
            p.arrow(u+width/2-15,y+h+7,30,31,down=True)
            note=None
        result.append((obj,note))
    if shared is not None:p.text('result',shared,x,y+h+46,w,center=True)
    return result


def linked_sections(p,box,parts,*,axis='y',gap=14):
    """每区传 (题名, 权重, 绘制函数[, role])。默认同级主区，子题用 subtopic，开放标题用 open。"""
    parts=list(parts)
    if axis not in ('x','y') or not parts:raise ValueError("按 x 或 y 分区")
    weights=[a[1] for a in parts]
    cell=grid(box,columns=weights if axis=='x' else [1],rows=weights if axis=='y' else [1],gap_x=gap,gap_y=gap)
    out=[]
    for i,part in enumerate(parts):
        title,_,draw,role=(*part,'section') if len(part)==3 else part
        region=cell(0,i) if axis=='x' else cell(i,0)
        if title:
            if role=='open':region=open_heading(p,region,title)
            else:region,=peers(p,[region],[title],role=role)
        out.append(draw(p,region))
    return out

def matched_evidence(p,box,images,metrics,*,reference=None,stub='指标',highlight=(),row_height=38):
    """多幅独立图与同名指标列。images={对象名:路径或 Panel}，metrics={量名及单位:{对象名:显示值}}。
    reference 可省，放在量名列上方，不参与统计。图像和总体读数的适用范围须另标。
    """
    from research_layout import _insert
    from evidence_parts import _text_span
    x,y,w,h=box
    names=list(images)
    if not names or not metrics or any(set(values)!=set(names) for values in metrics.values()):
        raise ValueError('逐项对齐对象名。漏项请明示缺测，不补零或按顺序猜配')
    titles=[reference[0] if reference else stub]+names
    if len(set(titles))!=len(titles):raise ValueError('参考图和比较对象须能区分')
    rows=[[str(key)]+[str(values[n]) for n in names] for key,values in metrics.items()]
    if any(not v.strip() or v=='None' for row in rows for v in row):
        raise ValueError('缺测请使用明确的文字')
    marks=[(list(metrics).index(k)+1,names.index(n)+2) for k,n in highlight]
    col=w/len(titles)
    th=len(rows)*row_height
    ph=h-54-th
    if ph<85 or row_height<32 or any(_text_span(v,18,True)>col-12 for row in rows for v in row):
        raise ValueError('给图和读数留足空间，精简列或拆页')
    if not reference:
        p.text('group',stub,x,y+(h-th-38)/2,col,center=True)
    slots=[(x+i*col+3,y,col-6) for i in range(len(titles))]
    heads=labels(p,slots if reference else slots[1:],titles if reference else names,role='subtopic')
    pics=[]
    for i,art in enumerate(([reference[1]] if reference else [])+list(images.values()),0 if reference else 1):
        pics.append(_insert(p,art,(x+i*col+4,y+43,col-8,ph)))
    table=p.table(rows,x,y+h-th,[col]*len(titles),th,header=False,emphasize=marks)
    for j,(title,pic) in enumerate(zip(heads,pics),0 if reference else 1):
        p.plan.setdefault('matched_columns',[]).append([title.shape_id,pic.shape_id,table.shape_id,j,title.text])
    return pics,table

def correspondence(p,box,headings,rows,*,weights=None,roles=None,gap=18,highlights=None):
    """同一对象沿行对读。headings 为分题，rows 每行依次传短词、正文或 draw(p,box)。
    roles 每列选 stage、condition、body、group 或 art。横向表示对应，不预设因果。
    例 correspondence(p,box,['约束','处理','可检验内容'],rows,roles=['condition','body','body'])"""
    import math
    from evidence_parts import _text_span
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    rows=list(rows)
    m=len(headings)
    roles=roles or ['body']*m
    weights=weights or [1]*m
    if m<2 or not rows or len(roles)!=m or len(weights)!=m or any(len(r)!=m for r in rows):
        raise ValueError('分题与每行必须逐列对应')
    x,y,w,h=box
    cell=grid((x,y+46,w,h-46),columns=weights,rows=[1]*len(rows),gap_x=gap)
    slots=[(cell(0,j)[0],y,cell(0,j)[2]) for j in range(m)]
    needs=[60 if "art" in roles else 50 for _ in rows]
    jobs=[]
    highlights=highlights or {}
    for i,row in enumerate(rows):
        for j,(role,value) in enumerate(zip(roles,row)):
            a,b,c,d=cell(i,j)
            if role=='art' and callable(value):continue
            if role not in ('body','group','stage','condition') or not isinstance(value,str) or not value.strip():
                raise ValueError('每列内容需与角色一致，图片或图示传入绘制函数')
            if role in ('stage','condition'):continue
            size=18 if role=='body' else 20
            lines=sum(max(1,math.ceil(_text_span(t,size,role=='group')/(c-15))) for t in value.splitlines())
            height=7.2+lines*(32.6 if role=='body' else 25)
            needs[i]=max(needs[i],height+7)
            if c<40:raise ValueError(f'第{i+1}行第{j+1}列空间不足，请缩短或扩区')
            emphasis=highlights.get((i,j),())
            if emphasis and (not isinstance(emphasis,str) or value.count(emphasis)!=1):
                raise ValueError("强调文字须在指定单元中唯一")
            jobs.append((i,j,role,value,height,emphasis))
    if set(highlights)-{(i,j) for i in range(len(rows)) for j,k in enumerate(roles) if k in ('body','group')}:
        raise ValueError("强调位置用从零起算的正文行列")
    room=h-46
    if sum(needs)>room:
        raise ValueError(f'各行至少需 {list(map(math.ceil,needs))} pt，超出 {math.ceil(sum(needs)-room)} pt。先拓宽长文列或拆分独立问题')
    heights=needs.copy()
    for k,i in enumerate(sorted(range(len(rows)),key=needs.__getitem__,reverse=True)):
        heights[i]=max(needs[i],room/(len(rows)-k))
        room-=heights[i]
    cell=grid((x,y+46,w,h-46),columns=weights,rows=heights,gap_x=gap)
    labels(p,slots,headings,role='section')
    objects=[]
    for j,role in enumerate(roles):
        if role in ('condition','stage'):
            loc=[(a,b+(d-36)/2,c) for a,b,c,d in [cell(i,j) for i in range(len(rows))]]
            objects.extend(labels(p,loc,[r[j] for r in rows],role=role))
        if role=='art':
            for i,row in enumerate(rows):
                a,b,c,d=cell(i,j)
                if getattr(row[j],'canvas',None) and all(getattr(r[j],'canvas',None)==row[j].canvas for r in rows):
                    b+=(d-min(heights))/2
                    d=min(heights)
                objects.append(row[j](p,(a,b+5,c,d-10)))
    for i,j,role,value,height,emphasis in jobs:
        a,b,c,d=cell(i,j)
        obj=p.text(role,value,a,b+(d-height)/2,c,center=True,highlight=emphasis)
        objects.append(obj)
        p.plan.setdefault('row_bounds',[]).append([obj.shape_id,b,b+d])
    for i in range(1,len(rows)):
        top=cell(i,0)[1]
        line=p.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Pt(x),Pt(top),Pt(x+w),Pt(top))
        line.line.width=Pt(1)
        line.line.color.rgb=RGBColor.from_string(p.colors['divider'])
    return objects


def explain(p, box, items, *, gap=12, align=None, compact=False):
    """Top-align directly under the owning title, otherwise center. Explicit alignment wins."""
    from math import ceil, isfinite
    from evidence_parts import _text_span
    from pptx.util import Pt
    x,y,w,h=box
    if align is None:
        # A full-width local title may enclose the same column with the panel inset.
        anchor=next((a for a in reversed(list(p.slide.shapes)) if a.has_text_frame and a.text.strip()),None)
        attached=False
        if (anchor is not None and not anchor.rotation and
                all(t is not None for t in (anchor.left,anchor.top,anchor.width,anchor.height))):
            role=p.plan.get('purposes',{}).get(str(anchor.shape_id),[None])[0]
            inset=x-anchor.left.pt
            attached=((anchor.name.startswith('group_') or role in ('section','subtopic')) and
                      (abs(inset)<1 or abs(inset-8)<1) and abs(anchor.width.pt-w-2*inset)<1 and
                      -.5<=y-anchor.top.pt-anchor.height.pt<=20)
        align='top' if attached else 'center'
    if (not all(isfinite(v) for v in (*box,gap)) or min(x,y,gap)<0 or w<=15 or h<=0
            or align not in ('top','center') or isinstance(items,(str,dict))):
        raise ValueError('按正文区给一列完整说明、非负间距及 top 或 center 对齐')
    opts=[dict(text=a) if isinstance(a,str) else dict(a) for a in items]
    if not opts or any(set(a)-{'text','bold_prefix','highlight','marker'} or
                       not isinstance(a.get('text'),str) or not a['text'].strip() for a in opts):
        raise ValueError('每项传正文句，或含 text 与可选 bold_prefix、highlight、marker 的字典')
    # Opt in to a single logical paragraph. Do not silently collapse an
    # authored list: drawings can depend on its individual shape IDs.
    joinable=len(opts)>1 and all(not (a.get('marker') or a.get('bold_prefix')) for a in opts)
    if compact:
        if not joinable:raise ValueError('合段仅用于同一解释中的多句正文，保留独立列表及加粗前缀。')
        joined='\v'.join(a['text'] for a in opts)
        marks={}
        for item in opts:
            words=item.get('highlight') or ()
            if isinstance(words,str):words=[words]
            for word in words:
                if not word or word not in item['text'] or joined.count(word)!=1:
                    raise ValueError('合段后重点必须唯一，改用完整短语或保留分段。')
                marks[word]=words[word] if isinstance(words,dict) else p.colors['red']
        from rich_deck import paragraph_cuts
        paragraphs=[]
        for item in opts:
            t=item['text']
            red=set()
            for word in marks:
                pos=t.find(word)
                if pos>=0:red.update(range(pos,pos+len(word)))
            for cut in reversed(paragraph_cuts(t,w-14.4,18,red)):
                t=t[:cut]+'\v'+t[cut:]
            paragraphs.append(t)
        opts=[dict(text='\v'.join(paragraphs),highlight=marks)]
    nodes=[]
    heights=[]
    for spec in opts:
        t=spec.pop('text')
        obj=p.text('body',t,x,y,w,**spec)
        net=w-14.4-(22.5 if spec.get('marker') else 0)
        if net<=0:raise ValueError('说明列需预留项目符号和正文净宽')
        lines=sum(max(1,ceil(_text_span(s,18)/net)) for s in obj.text.splitlines())
        heights.append(7.2+32.67*lines)
        nodes.append(obj)
    free=h-sum(heights)-gap*(len(nodes)-1)
    if free < -1:
        required=sum(heights)+gap*(len(nodes)-1)
        saved=(len(nodes)-1)*(gap+7.2)
        hint=('若同属一段，设 compact=True 共用一个原生框，句间换行，预计需 %.1f pt。'%(required-saved)
              if joinable and not compact and required-saved<=h else '按净高重排或扩宽说明列。')
        print(f'说明列预计超高 {-free:.1f} pt，区域 {h:g} pt，预计需 {required:.1f} pt。{hint}核实实排高度，勿缩字。')
    top=y+(max(0,free)/2 if align=='center' else 0)
    for obj,height in zip(nodes,heights):
        obj.top=Pt(top)
        obj.height=Pt(height)
        top+=height+gap
    p.plan.setdefault('sentence_columns',[]).append(dict(
        ids=[a.shape_id for a in nodes],box=list(box),gap=gap,align=align))
    return nodes


def sentence_positions(shapes,spec):
    """Resolve a registered column against the current native text heights in points."""
    import math
    x,y,w,h=spec['box']
    gap=spec['gap']
    ids=spec['ids']
    if (not ids or len(set(ids))!=len(ids) or spec['align'] not in ('center','top') or
        not all(math.isfinite(v) for v in (x,y,w,h,gap)) or min(x,y,gap)<0 or min(w,h)<=0):
        raise ValueError('说明列范围或行序异常')
    nodes=[shapes[i] for i in ids]
    if any(a.name!=f'body_{a.shape_id}' or not a.has_text_frame or a.rotation or
           abs(a.left.pt-x)>.1 or abs(a.width.pt-w)>.1 for a in nodes):
        raise ValueError('说明列仅支持登记的同宽、未旋转的原生正文')
    free=h-sum(a.height.pt for a in nodes)-gap*(len(nodes)-1)
    if free<-.1:
        raise ValueError(f'说明列超高 {-free:.1f} pt。扩宽或删去重复解释，勿缩字号')
    top=y+(max(0,free)/2 if spec['align']=='center' else 0)
    result=[]
    for a in nodes:
        result.append((a,top))
        top+=a.height.pt+gap
    return result



def shared_evidence(p,box,main,items,*,share=.48,gap=24,side='left',role='stage'):
    """一张主证据跨行，旁列各项按解释长度分配空间。main 为 draw(p,box)。
    items 为 [(短签,判断,依据), ...]，判断须单行。可另用主图框选建立对应。
    例 shared_evidence(p,box,draw,items,role='condition')。不自动把同源证据当作独立验证。"""
    from evidence_parts import _text_span
    import math
    x,y,w,h=box
    items=list(items)
    if side not in ('left','right') or not items or role not in ('stage','condition'):
        raise ValueError('指定主图位置、事项和题签角色')
    cell=grid(box,columns=[share,1-share] if side=='left' else [1-share,share],rows=[1],gap_x=gap)
    a,b,c,d=cell(0,1 if side=='left' else 0)
    cap=max(72,max(_text_span(k,20,True)+36 for k,_,_ in items))
    heights=[]
    for key,title,note in items:
        if not title.strip() or not note.strip() or _text_span(title,20,True)>c-cap-23:
            raise ValueError(f'判断需简短并与短签同行：{title}')
        heights.append(51+34*sum(max(1,math.ceil(_text_span(t,18)/(c-15))) for t in note.splitlines()))
    extra=(d-sum(heights))/len(items)
    if extra<0:raise ValueError('证据旁注过密，请扩宽或合并重复说明')
    slots=[]
    for height in heights:
        slots.append((a,b+extra/2,cap))
        b+=height+extra
    nodes=labels(p,slots,[k for k,_,_ in items],role=role)
    for (u,v,_),(_,title,note) in zip(slots,items):
        p.text('group',title,u+cap+7,v,c-cap-7)
        p.text('body',note,u,v+39,c)
    return main(p,cell(0,0 if side=='left' else 1)),nodes

def path_effects(p,box,titles,draw,event,effects,*,share=.51,gap=24):
    """发生位置与并列后果。draw(p,box) 画路径，返回主图。event 为已核实的共同事件，effects 为两到三个并列结果。
    未确定因果、不同实验或串联步骤不可用。例 path_effects(p,box,['迁移路径','影响'],draw,'迁移',effects)"""
    effects=list(effects)
    if len(titles)!=2 or len(effects) not in (2,3) or len(set(effects))!=len(effects) or event in effects:
        raise ValueError('需两个分题、共同事件及不同的并列结果')
    if box[3]<210 or not .35<=share<=.65 or gap<12:raise ValueError('请重分主图与结果空间')
    cells=grid(box,columns=[share,1-share],rows=[1],gap_x=gap)
    a,b=peers(p,[cells(0,j) for j in range(2)],titles)
    main=draw(p,a)
    nodes=flow(p,b,[('stage',[event]),('subtopic',effects)],gap=50)
    return main,nodes


def feature_pin(p,picture,uv=None,*,px=None,xy=None,axes=None,radius=10,tip=None,color=None):
    """Circle one measured point. uv: image fractions. px: pixels in the embedded crop.
    xy: data pair with axes=(x_axis,y_axis), each (value1,pixel1,value2,pixel2[, "log"]).
    Calibrate to actual ticks in that crop, not its outer bounds. Pixel origin is top left.
    radius and optional leader tip are in slide points.
    """
    from pptx.util import Pt
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.dml.color import RGBColor
    from math import hypot
    if sum(v is not None for v in (uv,px,xy))!=1 or (xy is None)!=(axes is None):
        raise ValueError('选一种定位方式：uv、px 或 xy 配合 axes')
    if uv is None:
        width,height=picture.image.size
        if xy is not None:
            def project(value,axis,limit):
                a,start,b,end,*scale=axis
                if scale not in ([],['log']) or not (0<=start<=limit and 0<=end<=limit):
                    raise ValueError('按裁图内实际刻度标定，非线性轴仅支持 log')
                return axis_positions([value],start,end,domain=(a,b),log=bool(scale))[0]
            x,y=xy
            ax,ay=axes
            px=project(x,ax,width),project(y,ay,height)
        x,y=px
        uv=x/width,y/height
    u,v=uv
    if radius<=0:raise ValueError('标注半径必须为正')
    dx,dy=radius/picture.width.pt,radius/picture.height.pt
    mark=locate_region(p,picture,(u-dx,v-dy,u+dx,v+dy),weight=2.5,color=color)
    mark._element.xpath('./p:spPr/a:prstGeom')[0].set('prst','ellipse')
    if tip is not None:
        x,y=picture.left.pt+u*picture.width.pt,picture.top.pt+v*picture.height.pt
        a,b=tip
        length=hypot(a-x,b-y)
        if length<=radius:raise ValueError('引线终点须在圈外')
        line=p.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*map(Pt,(x+(a-x)*radius/length,y+(b-y)*radius/length,a,b)))
        line.line.color.rgb=RGBColor.from_string((color or p.colors['red']).lstrip('#'))
        line.line.width=Pt(2.5)
    return mark

def evidence_tab(p,title,x,y,w,*,height=38):
    """A centered short rectangle on the upper edge of an evidence group."""
    from evidence_parts import _text_span
    width=max(height*3,_text_span(title,20,True)+height+18)
    if width>w:raise ValueError('组题过长，缩短或改用通栏标题')
    label=p.text('dark_label',title,x+(w-width)/2,y,width,height,center=True)
    p.plan.setdefault('purposes',{})[str(label.shape_id)]=['section','dark_label']
    return label


def table_widths(rows,width,*,header=True,equal=()):
    """Allocate a compact table by its actual text. Equal groups use 0-based indices."""
    from evidence_parts import _text_span
    from math import isfinite
    if not rows or not rows[0] or not isfinite(width) or width<=0 or any(len(r)!=len(rows[0]) for r in rows):
        raise ValueError('请给出完整矩形表和可用总宽度')
    need=[max(48.,max(_text_span(t,20 if header and i==0 else 18,True)+18
                     for i,v in enumerate(col) for t in (str(v).splitlines() or [''])))
          for col in zip(*rows)]
    seen=set()
    for group in equal:
        group=tuple(group)
        if (len(set(group))!=len(group) or len(group)<2 or seen.intersection(group)
                or any(type(k)!=int or not 0<=k<len(need) for k in group)):
            raise ValueError('同宽列组按从 0 起的列号指定，不交叉')
        seen.update(group)
        peak=max(need[k] for k in group)
        for k in group:need[k]=peak
    minimum=sum(need)
    if minimum>width:
        raise ValueError(f'按现有文字单行排表约需 {minimum:.0f} pt。先按语义给长单元格换行，或调整分组与表区，保留单位和限定。')
    slack=width-minimum
    return [n+.5*slack*(1/len(need)+n/minimum) for n in need]


def states(p,box,items,*,gap=14):
    """A sequence at the same scale. Each item is (condition, draw(p,box), observation).
    The callback owns the geometry, not the headings or the captions.
    """
    from math import isfinite
    from evidence_parts import _text_span
    x,y,w,h=box
    items=list(items)
    if len(items)<2 or not all(map(isfinite,(*box,gap))) or h<130 or gap<0:
        raise ValueError('至少两个可对读的状态，预留题签、图形和说明高度')
    span=(w-gap*(len(items)-1))/len(items)
    frames=[]
    for j,(title,draw,note) in enumerate(items):
        if (not callable(draw) or not isinstance(title,str) or not isinstance(note,str) or not title.strip()
                or not note.strip() or len(title.splitlines())!=1 or len(note.splitlines())!=1
                or max(_text_span(title,20,True),_text_span(note,18,False))+20>span):
            raise ValueError(f'第 {j+1} 个状态需要独立短题、绘图函数和单行说明。给图示更多宽度或在相邻页展开。')
        frames.append((x+j*(span+gap),y+43,span,h-90))
    # No implied direction or equal time spacing. The caller labels the independent variable.
    for (a,b,c,d),(title,draw,note) in zip(frames,items):
        p.text('figure_title',title,a,y,c,35,center=True)
        draw(p,(a,b,c,d))
        p.text('body',note,a,y+h-40,c,40,center=True,marker=False)
    return frames


def aligned_panels(p,box,panels,*,gap=16):
    """Place a row of comparable Panel images at equal height. Return the pictures."""
    from math import isfinite
    x,y,w,h=box
    panels=list(panels)
    if len(panels)<2 or not all(map(isfinite,(*box,gap))) or gap<0 or h<=0 or w<=gap*(len(panels)-1):
        raise ValueError('等高并排需要至少两幅图及足够的图间距和净区')
    ratios=[]
    for a in panels:
        if not callable(getattr(a,'put',None)) or not hasattr(a,'pixels'):
            raise ValueError('请传入保留来源的 Panel')
        cw,ch=a.pixels
        if not all(isfinite(v) and v>0 for v in (cw,ch)):raise ValueError('检查图像尺寸')
        ratios.append(cw/ch)
    room=w-gap*(len(panels)-1)
    height=min(h,room/sum(ratios))
    u=x+(room-height*sum(ratios))/2
    out=[]
    for a,ratio in zip(panels,ratios):
        width=height*ratio
        out.append(a.put(p,(u,y+(h-height)/2,width,height)))
        u+=width+gap
    return out
