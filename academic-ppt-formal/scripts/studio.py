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
        elif self._planned>=4:
            raise ValueError('新稿请用 research.page 与 produce。复用旧稿的 Talk(outline=...) 见 references/research.md')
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

def check_purposes(p,start):
    for obj in p.spec['objects'][start:]:
        if obj['role'] not in ('dark_label','dark_capsule','pale_label','pale_long_label'):continue
        sid=str(obj['shape_id'])
        if sid not in p.plan.get('purposes',{}):
            raise ValueError(f"题签「{obj.get('text','')}」没有指定用途。改用 studio.labels(p,[(x,y,w)],[文字],role=用途)，主区 section、阶段 stage、分题 subtopic、条件 condition。")

def labels(p, boxes, titles, *, role, parent=None, style=None):
    """Place aligned sibling labels in (x,y,width) slots. Return native nodes for flow_link."""
    from evidence_parts import _text_span
    boxes,titles=list(boxes),list(titles)
    if not boxes or len(boxes)!=len(titles) or role not in LABEL_ROLES:
        raise ValueError("请按角色给出成对的题名和位置")
    kind=style or LABEL_ROLES[role]
    if not style and parent==kind:
        kind={"dark_label":"pale_long_label","dark_capsule":"pale_long_label",
              "pale_long_label":"group","pale_label":"group"}.get(kind,kind)
    if kind not in {*LABEL_ROLES.values(),"group","subheading"}:
        raise ValueError("未知标题样式")
    widths=[_text_span(t,20,True) for t in titles]
    capsule=kind in ("pale_label","dark_capsule")
    cap=max(72,max(widths)+36)
    jobs=[]
    for (x,y,w),t,v in zip(boxes,titles,widths):
        tw=min(w,cap) if capsule else w
        if not t.strip() or '\n' in t or v+(36 if capsule else 42 if kind=="subheading" else 15)>tw:
            raise ValueError(f"同级题名需要更宽区域或改短：{t}")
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


def evidence_band(p,box,items,*,role='subtopic',gap=18,frame=False,shared=None):
    """Independent findings stay beside their sources. One shared finding uses one common destination."""
    from evidence_parts import _text_span
    from research_layout import _insert
    from PIL import Image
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
        ratio=1
        if 'art' in item:
            art=item['art']
            if hasattr(art,'pixels'):a,b=art.pixels
            else:
                with Image.open(art) as im:a,b=im.size
            ratio=a/b
        mins.append(minimum)
        weights.append(item.get('weight',ratio))
    room=w-gap*(len(items)-1)
    if room<sum(mins) or min(weights)<=0 or h<160:raise ValueError('证据和读数放不下，应缩短组题或重组证据')
    # Maximize common plot height subject to intrinsic title and reading widths.
    widths=[0]*len(items)
    free=set(range(len(items)))
    while free:
        scale=room/sum(weights[j] for j in free)
        tight={j for j in free if weights[j]*scale<mins[j]}
        if not tight:
            for j in free:widths[j]=weights[j]*scale
            break
        for j in tight:widths[j]=mins[j];room-=mins[j]
        free-=tight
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
    """Weighted sections. Each (title, weight, render) uses its own content area."""
    parts=list(parts)
    if axis not in ('x','y') or not parts:raise ValueError("按 x 或 y 分区")
    weights=[a[1] for a in parts]
    cell=grid(box,columns=weights if axis=='x' else [1],rows=weights if axis=='y' else [1],gap_x=gap,gap_y=gap)
    out=[]
    for i,(title,_,draw) in enumerate(parts):
        region=cell(0,i) if axis=='x' else cell(i,0)
        if title:
            if i==0 or axis=='x':
                region,=peers(p,[region],[title])
            else:region=open_heading(p,region,title)
        out.append(draw(p,region))
    return out

def matched_evidence(p,box,images,metrics,*,reference=None,stub='指标',highlight=(),row_height=38):
    """多幅独立图与同名指标列。images={对象名:路径或 Panel}，metrics={量名及单位:{对象名:显示值}}。
    例 matched_evidence(p,p.area(),images,metrics,reference=('参考图',art),highlight=[('误差 / %','甲')])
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


def feature_pin(p,picture,uv,*,radius=10,tip=None,color=None):
    """Circle an observed feature in displayed image coordinates. Optional leader ends at tip in page pt."""
    from pptx.util import Pt
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.dml.color import RGBColor
    from math import hypot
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
    """A centered short trapezoid on the upper edge of an evidence group."""
    from evidence_parts import _text_span
    width=max(height*3,_text_span(title,20,True)+height+18)
    if width>w:raise ValueError('组题过长，缩短或改用通栏标题')
    label=p.text('dark_label',title,x+(w-width)/2,y,width,height,center=True)
    label._element.xpath('./p:spPr/a:prstGeom')[0].set('prst','trapezoid')
    next(o for o in p.spec['objects'] if o['shape_id']==label.shape_id)['geometry']='trapezoid'
    p.plan.setdefault('purposes',{})[str(label.shape_id)]=['section','dark_label']
    return label
