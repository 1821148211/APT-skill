"""Compare native text with the corresponding render. Advisory, no edits or visual scores."""
from pathlib import Path
from itertools import combinations
import json, re, unicodedata


def key(text):
    return ''.join(unicodedata.normalize('NFKC',text).split()).replace('−','-').replace('\xad','')


def characters(page):
    # PDF drawing order, not assumed to be the logical reading order of the slide.
    result=[]
    for block in page.get_text('rawdict',flags=0)['blocks']:
        for line in block.get('lines',()):
            if line.get('dir',(1,0))[0]<.99:continue
            for span in line['spans']:
                for char in span['chars']:
                    for c in key(char['c']):
                        result.append((c,char['bbox'],span['color']))
    return ''.join(x[0] for x in result),result


def box(a):
    return a.left.pt,a.top.pt,a.left.pt+a.width.pt,a.top.pt+a.height.pt


def union(rects):
    l,t,r,b=zip(*rects)
    return min(l),min(t),max(r),max(b)


def match(a,stream,chars,sx,sy):
    """Reject ambiguous overlaps. Allow a wrapped line to escape the original frame."""
    target=key(a.text)
    if not target:return []
    l,t,r,b=box(a)
    start=0
    choices=[]
    while True:
        pos=stream.find(target,start)
        if pos<0:break
        start=pos+1
        run=chars[pos:pos+len(target)]
        x,y,u,v=union(c[1] for c in run)
        if x/sx<l-6 or v/sy<t or y/sy>b:continue
        if u/sx>r+6:
            # WPS may hang the advance box of a full-width stop outside
            # the frame. Require an in-frame origin and a preceding glyph
            # on that line. Visible ink still goes through the escape test.
            if u/sx>r+24:continue
            if any(c not in ',.。!?、;:' or xx/sx>=r or not i or
                   abs(run[i-1][1][1]-yy)>3 or run[i-1][1][2]>xx+1
                   for i,(c,(xx,yy,end,_),_) in enumerate(run) if end/sx>r+6):
                continue
        choices.append(run)
    if len(choices)!=1:return []
    rows=[]
    for char in choices[0]:
        _,(x,y,u,v),rgb=char
        if not rows or abs(y+v-rows[-1][0])>max(6,.86*(v-y)):
            rows.append((y+v,[]))
        rows[-1][1].append(char)
    return [row for _,row in rows]


def ink(row,raster,dx,dy):
    """Estimate visible ink in character clips from the same PDF, including white-on-blue."""
    from PIL import ImageChops,Image
    from math import floor,ceil
    hits=[]
    # Adjacent same-colour glyphs can share a crop.
    from itertools import groupby
    for rgb,part in groupby(row,key=lambda c:c[2]):
        l,t,r,b=union(c[1] for c in part)
        tile=(max(0,floor(l*dx)),max(0,floor(t*dy)),
              min(raster.width,ceil(r*dx)),min(raster.height,ceil(b*dy)))
        if tile[0]>=tile[2] or tile[1]>=tile[3]:continue
        src=raster.crop(tile)
        ref=Image.new('RGB',src.size,((rgb>>16)&255,(rgb>>8)&255,rgb&255))
        a,c,d=ImageChops.difference(src,ref).split()
        bounds=ImageChops.lighter(ImageChops.lighter(a,c),d).point(lambda x:255 if x<48 else 0).getbbox()
        if bounds:
            hits.append(tuple((val+tile[i%2])/(dy if i%2 else dx) for i,val in enumerate(bounds)))
    return union(hits) if hits else None


def rounded(rect):
    return [round(v,1) for v in rect]


def overlap(a,b):
    return min(a[2],b[2])-max(a[0],b[0]),min(a[3],b[3])-max(a[1],b[1])


def offset_operators(items):
    """Return only isolated operators with an unambiguous pair of nearby numeric neighbours."""
    readings=[v for v in items if v['role'] in ('result','local_result','group') and len(v['lines'])==1]
    ops=[v for v in readings if v['text'] in ('÷','×','−','+','=','≈','≤','≥','<','>')]
    if not ops:return
    def cy(v):return (v['ink'][1]+v['ink'][3])/2
    numbers=[v for v in readings if re.match(r'^[+−-]?\d',v['text'])]
    for op in ops:
        x,y,r,b=op['ink']
        if b-y<6:continue
        left,right=[],[]
        for v in numbers:
            l,t,u,d=v['ink']
            if d-t<10 or abs(cy(v)-cy(op))>2*(d-t):continue
            if 0<=x-u<=10*(d-t):left.append(v)
            if 0<=l-r<=10*(d-t):right.append(v)
        if not left or not right:continue
        a=max(left,key=lambda v:v['ink'][2])
        c=min(right,key=lambda v:v['ink'][0])
        if (any(v is not a and v['ink'][2]>=a['ink'][0] for v in left) or
            any(v is not c and v['ink'][0]<=c['ink'][2] for v in right)):continue
        height=max(v['ink'][3]-v['ink'][1] for v in (a,c))
        offset=cy(op)-(cy(a)+cy(c))/2
        if abs(cy(a)-cy(c))<=height*.25 and abs(offset)>max(6,height*.5):
            yield a,op,c,offset


def frame_candidates(slide):
    """Only flag an object mostly inside one titled, unfilled section.

    Boxes can deliberately cross a frame. Report the geometry for visual
    review, without treating a caption's edit box as visible ink.
    """
    frames, headers, items = [], [], []
    for shape in slide.shapes:
        if shape.rotation or None in (shape.left, shape.top, shape.width, shape.height):
            continue
        if shape.width.pt <= 1 or shape.height.pt <= 1:
            continue
        bounds = box(shape)
        if shape.has_text_frame and shape.text.strip():
            if shape.name.startswith(('dark_label_', 'pale_long_label_')):
                headers.append(bounds)
            else:
                items.append((shape, bounds, '文字编辑框'))
        elif shape.has_chart or shape.has_table or int(shape.shape_type) == 13:
            items.append((shape, bounds, '图表' if shape.has_chart else '表格' if shape.has_table else '图片'))
        elif (int(shape.shape_type) == 1 and shape.width.pt >= 90 and shape.height.pt >= 96
              and shape._element.xpath('./p:spPr[a:prstGeom[@prst="rect"] and a:noFill and a:ln/a:solidFill]')):
            frames.append((shape.shape_id, bounds))
    sections = [(sid, rect) for sid, rect in frames
                if sum(all(abs(a-b) < 1 for a,b in zip(rect[:3], h[:3])) for h in headers) == 1]
    for shape, rect, kind in items:
        x,y,r,b = rect
        owners = []
        for sid, bounds in sections:
            dx,dy = overlap(rect, bounds)
            if dx > .72*(r-x) and dy > .72*(b-y):
                owners.append((sid,bounds))
        if len(owners) != 1:
            continue
        sid,(left,top,right,bottom) = owners[0]
        gaps = (left-x,top-y,r-right,b-bottom)
        if max(gaps) <= 2:
            continue
        edges = '、'.join(f'{edge}侧 {v:.1f} pt' for edge,v in zip('左上右下',gaps) if v > 2)
        yield dict(kind='section_overhang', ids=[shape.shape_id,sid],
                   message=f'{kind} {shape.shape_id} 越过分组框 {sid} 的{edges}。核对归属、可见边界和栏宽。')


def inspect_page(page,slide,width,height):
    from PIL import Image
    import pymupdf
    from template_guard import PROFILE
    author_field=PROFILE['paper_opening']['native_objects']['paper_author']
    stream,chars=characters(page)
    pix=page.get_pixmap(matrix=pymupdf.Matrix(2,2),alpha=False,annots=False)
    raster=Image.frombytes("RGB",(pix.width,pix.height),pix.samples)
    sx,sy=page.rect.width/width,page.rect.height/height
    shapes=[a for a in slide.shapes if a.has_text_frame and a.text.strip() and
            all(v is not None for v in (a.left,a.top,a.width,a.height)) and not a.rotation]
    issues=list(frame_candidates(slide))
    readings=[]
    missed=[]
    def flag(kind,rows,reason):
        issues.append(dict(kind=kind,ids=[r['id'] for r in rows],message=reason))
    for a in shapes:
        rows=match(a,stream,chars,sx,sy)
        inks=[ink(row,raster,2,2) for row in rows]
        if not rows or not all(inks):
            missed.append(a.shape_id)
            continue
        l,t,r,b=box(a)
        rect=union(inks)
        visible=rounded((rect[0]/sx,rect[1]/sy,rect[2]/sx,rect[3]/sy))
        lines=[''.join(c[0] for c in row) for row in rows]
        item=dict(id=a.shape_id,role=a.name.rsplit('_',1)[0],text=' '.join(a.text.split()),
                  frame=rounded((l,t,r,b)),ink=visible,lines=lines)
        readings.append(item)
        # Keep supplied bibliographic data intact. Inspect the actual line break, not
        # author count or punctuation conventions inferred from a particular language.
        if a.name==author_field and len(lines)>1:
            if (len(lines[-1])<=max(4,len(lines[-2])*.23) or
                re.search(r'[A-Z]\.$',lines[-2]) and re.match('[A-Z]',lines[-1])):
                flag('author_tail',[item],f'导读作者「{lines[-2][-9:]} / {lines[-1][:12]}」换行处可能拆开姓名或末行过短。按引用规范统一简写或保留全名核对断行，勿缩字。')
        if item['role'] not in ('heading','lead','body','short_body','group','result','figure_title','local_result','summary_label','subheading'):continue
        if len(lines)>1 and len(key(a.text))<=6 and re.fullmatch(r'[a-zA-Z0-9.%Ω+−°/-]+',key(a.text)):
            flag('token',[item],f'「{item["text"]}」短标识被折成 {len(lines)} 行。先按字宽和左右内边距增宽，保持对齐中心')
        if len(lines)>1 and len(lines[-1].strip('。！）》,，.'))<=2 and len(lines[-2])>=7:
            flag('tail',[item],f'「{lines[-2][-9:]} / {lines[-1]}」末行过短，检查整句换行与可用宽度')
        if len(lines)>1:
            from rich_deck import _inline_groups,_quantities
            if item['role'] in ('body','short_body','local_result'):
                # Inspect actual consecutive glyphs, including changes of Latin/CJK font.
                from itertools import groupby
                glyphs=[c for row in rows for c in row]
                cuts={sum(map(len,rows[:k])) for k in range(1,len(rows))}
                offset=0
                for rgb,run in groupby(glyphs,key=lambda c:c[2]):
                    text=''.join(c[0] for c in run)
                    if (rgb>>16)>max((rgb>>8)&255,rgb&255)+55 and any(offset<k<offset+len(text) for k in cuts):
                        flag('emphasis_split',[item],f'「{text[:26]}」的重点在实排中被拆行。先移动分句或调栏宽，再看放映画面。')
                        break
                    offset+=len(text)
            joined=''.join(lines)
            boundaries={sum(map(len,lines[:k])) for k in range(1,len(lines))}
            for group in _inline_groups(joined):
                if any(group.start()<k<group.end() for k in boundaries) and re.search('[a-zA-Z0-9、]',group[0]):
                    flag('inline_split',[item],f'「{group[0]}」在放映画面被拆行。核对图号、短算式、单位或检验量，优先在前面改分句或调整栏宽。')
                    break
        for first,second in zip(lines,lines[1:]):
            if (any(g.start()<len(first)<g.end() for g in _quantities(first+second)) or
                    re.search(r'\d[.,]?$',first) and re.match(r'(?:%|°C|[μmknM]?(?:Hz|V|A|W|Pa|Ω|mol|mm|g)\b|个百分点)',second)):
                flag('unit',[item],f'「{first[-7:]} / {second[:8]}」核对量值与单位的断行')
        excess=max(l-visible[0],visible[2]-r,t-visible[1],visible[3]-b)
        if excess>2:
            flag('escape',[item],f'「{item["text"][:14]}」可见字形可能超框 {excess:.1f} pt，检查相邻对象')
    body=[a for a in readings if a['role'] in ('body','short_body','group','local_result','figure_title','result','heading','subheading')]
    for a,b in combinations(body,2):
        dx,dy=overlap(a['ink'],b['ink'])
        if min(dx,dy)>1.5 and any(overlap(a['frame'],b['frame'])[i]>0 for i in (0,1)):
            flag('near',[a,b],f'「{a["text"][:10]}」与「{b["text"][:10]}」字形外包范围相交，核对各行是否遮挡')
    for a,op,c,dy in offset_operators(body):
        direction='偏下' if dy>0 else '偏上'
        flag('operator_row',[a,op,c],f'「{a["text"][:16]} {op["text"]} {c["text"][:16]}」中间符号比两侧读数{direction}约 {abs(dy):.1f} pt。若为同一算式，按数字行对齐，复看实际字形。')
    prose=[a for a in body if a['role'] in ('body','short_body')]
    # A frame intentionally surrounds children, so ordinary pair overlaps cannot
    # distinguish containment from an escaped final line. Inspect the actual ink.
    sections=[]
    for f in slide.shapes:
        if (int(f.shape_type)!=1 or f.has_text_frame and f.text.strip() or
                not f._element.xpath('./p:spPr/a:prstGeom[@prst="rect"]') or
                not f._element.xpath('./p:spPr/a:noFill') or
                any(t is None for t in (f.left,f.top,f.width,f.height))):continue
        l,t,r,b=box(f)
        if r-l<90 or b-t<96:continue
        headers=[q for q in readings if q['role'] in ('dark_label','pale_long_label')
                 and max(abs(q['frame'][k]-v) for k,v in enumerate((l,t,r)))<1]
        if len(headers)==1:sections.append((f.shape_id,l,headers[0]['frame'][3],r,b))
    for row in prose:
        u,v,x,y=row['ink']
        owners=[(sid,b) for sid,l,t,r,b in sections if
                u>=l-1 and x<=r+1 and t<=v<b and row['frame'][1]>=t-1]
        if len(owners)!=1:continue
        sid,b=owners[0]
        gap=round(b-y,1)
        if gap>=2:continue
        reason=f'「{row["text"][:13]}」可见字迹到底框仅 {gap:g} pt。上移末段或重分图文高度，保留段间净距。'
        issues.append(dict(kind='frame_edge',ids=[row['id'],sid],message=reason,gap=gap))
    # Detect prose broken over separate frames. Short scientific labels are legitimate.
    for a,b in combinations(prose,2):
        x,y=sorted((a,b),key=lambda e:e['ink'][1])
        left,top,right,bottom=x['ink']
        bl,bt,br,bb=y['ink']
        if (abs(left-bl)<6 and -1<bt-bottom<42 and
            re.search(r'[，、,（(]$',x['text']) and not re.match(r'^\d+$',y['text'])):
            flag('split',[x,y],f'「{x["text"][-10:]}」「{y["text"][:10]}」像同一句。若共读，合成一个可编辑正文段落')
    # Loose short prose separated in both directions, without a nearby visual referent.
    anchors=[box(a) for a in slide.shapes if int(a.shape_type) in (3,6,13,19) and
             a.width is not None and a.height is not None and a.width.pt*a.height.pt>width*height*.025]
    anchors += [a['frame'] for a in readings if a['role'] in ('dark_label','pale_long_label','pale_label','dark_capsule','group','figure_title','subheading')]
    short=[a for a in prose if 4<=len(key(a['text']))<=18 and len(a['lines'])==1 and
           re.search('[一-龥]',a['text'])]
    loose=[]
    for a in short:
        if not any(dx>8 and dy>=-24 or dy>8 and dx>=-24 for dx,dy in
                   (overlap(a['ink'],b) for b in anchors)):
            loose.append(a)
    if (len(loose)>=3 and max(a['ink'][0] for a in loose)-min(a['ink'][0] for a in loose)>.18*width
        and max(a['ink'][1] for a in loose)-min(a['ink'][1] for a in loose)>.12*height):
        flag('scattered',loose,'短句分散，如「'+'」「'.join(a['text'] for a in loose[:3])+'」。找各自对应物，保留对读或流程，合并同一解释')
    if missed:
        issues.append(dict(kind='text_unmatched',ids=missed,
            message='实排未能唯一定位文字对象 '+'、'.join(map(str,missed))+'。放大核实是否漏字、遮挡或字体替换。'))
    return dict(slide=page.number+1,matched=readings,unmatched=missed,watch=issues)


def locate_overlaps(report,pages):
    """Add measured evidence to the original failure. Never clear a geometry alert."""
    by_slide={p['slide']:{str(v['id']):v for v in p['matched']} for p in pages}
    shown=0
    for issue in report.get('alerts',[]):
        if issue.get('kind')!='check_overlap' or len(issue.get('pair',()))!=2:continue
        items=by_slide.get(issue['slide'],{})
        a,b=[items.get(str(k)) for k in issue['pair']]
        if not a or not b:continue
        fx,fy=overlap(a['frame'],b['frame'])
        if min(fx,fy)<=0:continue
        ix,iy=overlap(a['ink'],b['ink'])
        issue['ink_overlap_pt']=[round(ix,1),round(iy,1)]
        if min(ix,iy)>0:
            note='字迹外包范围也相交，核对各行后重排'
        else:
            axis='上下' if iy<ix else '左右'
            note=f'字迹外包范围{axis}相隔约 {-min(ix,iy):.1f} pt，仍需分开可编辑框'
        issue['fix']=(f'「{a["text"][:13]}」与「{b["text"][:13]}」框横向重合 {fx:.1f} pt，纵向重合 {fy:.1f} pt。'
                      f'{note}。调整较短方向的间距，保留标注与对应数据的位置关系。')
        if shown<4:print('实排相交',issue['slide'],*issue['pair'],issue['fix'])
        shown+=1


def write_review(out,report,pages):
    locate_overlaps(report,pages)
    info=dict(sha256=report['sha256'],pdf_sha256=report['pdf_sha256'],
              units='pt, left top right bottom',
              scope='未旋转顶层原生文本。ink 为 PDF 字符附近同色像素范围的估计。未匹配、组内、图表和图片文字请直接看实图。',pages=pages)
    Path(out,'render-review.json').write_text(json.dumps(info,ensure_ascii=False,indent=2),'utf8')
    report['render_watch']=[dict(slide=p['slide'],**item) for p in pages for item in p['watch']]
    if report['render_watch']:
        for v in report['render_watch'][:6]:print('实排复看',v['slide'],v['ids'],v['message'])
        print('完整定位见 render-review.json。只修实际问题。')

