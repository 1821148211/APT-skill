"""Inspect the actual deliverable and prepare per-page images for visual review."""
import argparse
import json
import shutil
import subprocess
import tempfile
from pathlib import Path
from zipfile import ZipFile
from pptx import Presentation
from file_records import digest
from template_guard import PROFILE
from hierarchy import geometry_alerts
from textbox_geometry import wps_batch


def place_opening(page,n,ev):
    from pptx.util import Pt
    byname = {a.name:a for a in page.shapes}
    heights = {r['name']:r['natural_height_pt'] for r in ev['measurements'] if r['slide']==n}
    profile = PROFILE['paper_opening']
    names = profile['native_objects']
    from rich_deck import opening_positions
    fields=[(byname[names['paper_'+k+'_label']],byname[names['paper_'+k]])
            for k in ('title','author','journal')]
    positions=opening_positions([heights[value.name] for _,value in fields],
                                label_heights=[label.height.pt for label,_ in fields],
                                bottom=byname[names['paper_summary']].top.pt)
    for (label,value),(y,top) in zip(fields,positions):
        label.top=Pt(y)
        value.top=Pt(top)
        value.height=Pt(heights[value.name])


def edit_roundtrip(file,pages):
    """Exercise existing native text only in memory, then reopen by page and shape ID."""
    from io import BytesIO
    from pptx import Presentation
    def targets(deck):
        for n in pages:
            slide=deck.slides[n-1]
            for obj in slide.shapes:
                if obj.has_text_frame and obj.text.strip():
                    yield (n,'text',obj.shape_id),obj.text_frame
                elif obj.has_table:
                    for i,row in enumerate(obj.table.rows,1):
                        for j,c in enumerate(row.cells,1):
                            if not c.is_spanned and c.text.strip():
                                yield (n,'cell',obj.shape_id,i,j),c.text_frame
            if slide.has_notes_slide:
                frame=slide.notes_slide.notes_text_frame
                if frame is not None and frame.text.strip():
                    yield (n,'notes'),frame
    deck=Presentation(file)
    edits={}
    counts={str(n):dict(text=0,cell=0,notes=0) for n in pages}
    for key,frame in targets(deck):
        if key in edits:raise ValueError(f'编辑对象编号重名 {key}')
        counts[str(key[0])][key[1]]+=1
        edits[key]=frame.text='edit-'+str(len(edits)+1)
    buf=BytesIO()
    deck.save(buf)
    observed={key:frame.text for key,frame in targets(Presentation(buf))}
    bad=[key for key,value in edits.items() if observed.get(key)!=value]
    if bad:raise ValueError(f'内存试改重开不一致 {bad[:6]}')
    return dict(status='READ_BACK' if edits else 'NO_TARGET',tested=len(edits),pages=counts,
                scope='python-pptx 内存副本的非空顶层文本、表格非空格及已有讲稿。未验证格式留存、图表、组合、实键操作或增行重排。')


def layout_for(src, alerts):
    path = src.with_suffix('.layout.json')
    if not path.is_file():
        return {}
    try:
        data = json.loads(path.read_text('utf8'))
        if data['sha256'] != digest(src):
            raise ValueError('PPTX 已变化')
        pages = data['pages']
        if not isinstance(pages,dict) or not all(k.isdecimal() and int(k)>0 and isinstance(v,dict)
                                                 for k,v in pages.items()):
            raise ValueError('部件页码或格式不符')
        return pages
    except (OSError, ValueError, TypeError, KeyError) as exc:
        alerts.append(dict(kind='layout_skipped',fix=f'{exc}，已跳过专项检查与调线，请核对同次保存的文件'))
        return {}


def align_dividers(source, target, plans, alerts):
    """Use actual normalized bounds. Only opted-in objects in the working copy may move."""
    from evidence_parts import position_template_dividers
    deck = Presentation(source)
    moved = []
    for page, plan in plans.items():
        lines = plan.get('auto_dividers', [])
        if not lines and not plan.get('row_bounds') and not plan.get('sentence_columns'):
            continue
        n = int(page)
        shapes = {s.shape_id:s for s in deck.slides[n-1].shapes} if n<=len(deck.slides) else {}
        for spec in plan.get('sentence_columns',[]):
            from studio import sentence_positions
            try:
                for obj,top in sentence_positions(shapes,spec):
                    if abs(obj.top.pt-top)>.01:
                        obj.top=round(top*12700)
                        moved.append([n,obj.shape_id])
            except (KeyError,TypeError,AttributeError,ValueError) as exc:
                alerts.append(dict(slide=n,kind='column_fit',fix=str(exc)))
        for sid,lo,hi in plan.get('row_bounds',[]):
            obj=shapes.get(sid)
            if obj is None or obj.height/12700>hi-lo:continue
            top=round(((lo+hi)*12700-obj.height)/2)
            if abs(obj.top-top)>1270:
                obj.top=top
                moved.append([n,sid])
        for entry in lines:
            try:
                line = shapes[entry['shape_id']]
                if line.name != f'auto_divider_{line.shape_id}':
                    raise ValueError('分隔线已被替换或改名')
                before = (line.left,line.top)
                position_template_dividers(deck,{page:dict(auto_dividers=[entry])})
                if before != (line.left,line.top):
                    moved.append([n,line.shape_id])
            except (KeyError, ValueError, AttributeError, IndexError, TypeError) as exc:
                alerts.append(dict(slide=n,kind='divider_spacing',fix=f'{exc}，请复查分组边界和净距'))
    with target.open('xb') as stream:
        if moved:
            deck.save(stream)
        else:
            with source.open('rb') as original:
                shutil.copyfileobj(original,stream)
    return moved


def type_errors(frame,size,bold,spacing,bullet=None):
    """Check the declared native style, not inherited or retained template text."""
    for p in frame.paragraphs:
        if not p.text.strip():continue
        if spacing is not None and (p.line_spacing is None or abs(p.line_spacing-spacing)>.0001):yield '行距'
        if bullet:
            style=p._p
            char,hang=bullet
            if (style.xpath('./a:pPr/a:buChar/@char')!=[char] or
                style.xpath('./a:pPr/a:buFont/@typeface')!=['Wingdings'] or
                style.xpath('./a:pPr/@marL')!=[hang] or style.xpath('./a:pPr/@indent')!=['-'+hang]):
                yield '项目符号或悬挂'
        for r in p.runs:
            if not r.text.strip():continue
            if r.font.size is None or abs(r.font.size.pt-size)>.01:yield f'字号应为 {size} pt'
            if bold and not r.font.bold:yield '字重'
            for tag in ('latin','ea'):
                if r._r.xpath(f'./a:rPr/a:{tag}/@typeface')!=[PROFILE['font'][tag]]:yield '字体'


def table_issues(shapes,plan,n):
    from pptx.enum.text import MSO_ANCHOR,PP_ALIGN
    # Compare actual coloured spans, including unexpected marks in other cells.
    def marked(seq):
        offset=0
        for text,red in seq:
            if red:yield from enumerate(text,offset)
            offset+=len(text)
    for sid,spec in plan.get('table_marks',{}).items():
        table=shapes[int(sid)].table
        expected={(i,j):parts for i,j,parts in spec['cells']}
        for i,row in enumerate(table.rows,1):
            for j,cell in enumerate(row.cells,1):
                if cell.is_spanned or not cell.text.strip():continue
                header=spec['header'] and i==1
                faults=set(type_errors(cell.text_frame,20 if header else 18,header,1))
                if cell.vertical_anchor!=MSO_ANCHOR.MIDDLE or any(
                        p.alignment!=PP_ALIGN.CENTER for p in cell.text_frame.paragraphs if p.text.strip()):
                    faults.add('双向居中')
                if faults:yield dict(slide=n,shape=int(sid),kind='table_style',row=i,column=j,review=sorted(faults))
                if not spec['cells']:continue
                parts=expected.pop((i,j),[])
                runs=[r for p in cell.text_frame.paragraphs for r in p.runs]
                actual=[(r.text,any(rgb.upper()==spec['color'].upper()
                          for rgb in r._r.xpath('./a:rPr/a:solidFill/a:srgbClr/@val'))) for r in runs]
                if list(marked(actual))!=list(marked(parts)):
                    yield dict(slide=n,shape=int(sid),kind='table_emphasis',row=i,column=j)
        if expected:yield dict(slide=n,shape=int(sid),kind='table_emphasis',missing=list(expected))


def label_issues(a,n,registered=False):
    """Read the native object, leaving semantic rank and nonstandard templates to review."""
    from native_style import check_stage_title
    role=a.name.rsplit('_',1)[0]
    if role not in {'dark_label','dark_capsule','pale_long_label','pale_label'} or not a.has_text_frame:return
    root=a._element
    def get(path):
        return root.xpath(path)
    errors=[]
    capsule=role in ('dark_capsule','pale_label')
    outline=role=='pale_label'
    dark=role.startswith('dark')
    geom=get('./p:spPr/a:prstGeom/@prst')
    if capsule:
        if geom!=['roundRect'] or get('./p:spPr/a:prstGeom/a:avLst/a:gd/@fmla')!=['val 50000'] or a.width<=a.height:
            errors.append('圆端几何')
    elif role=='dark_label' and geom==['trapezoid']:
        if a.width<3*a.height or a.rotation or get('./p:spPr/a:xfrm[@flipV="1" or @flipH="1"]'):
            errors.append('梯形题签过窄或被翻转')
    elif geom!=['rect'] and not (role=='dark_label' and geom==['ellipse'] and a.text.strip().isdigit()):
        errors.append('矩形或编号几何')
    if outline:
        if not get('./p:spPr/a:noFill') or not get('./p:spPr/a:ln/a:solidFill') or get('./p:spPr/a:effectLst/a:outerShdw'):
            errors.append('无填充、浅描边或阴影')
    elif not get('./p:spPr/a:solidFill'):
        errors.append('缺实底')
    def light(rgb):
        v=bytes.fromhex(rgb)
        return sum(c*k for c,k in zip(v,(.2126,.7152,.0722)))>160
    for color in get('./p:spPr/a:ln/a:solidFill/a:srgbClr/@val' if outline else './p:spPr/a:solidFill/a:srgbClr/@val'):
        if light(color)==dark:errors.append('背景或边线明度')
    for props in get('./p:txBody/a:p/a:r/a:rPr'):
        if props.get('b') not in ('1','true'):errors.append('字重')
    for color in get('./p:txBody/a:p/a:r/a:rPr/a:solidFill/a:srgbClr/@val'):
        if (color.upper()!='FFFFFF' if dark else light(color)):errors.append('字色')
    if registered:
        if get('./p:txBody/a:bodyPr/@anchor')!=['ctr'] or any(p.xpath('./a:pPr/@algn')!=['ctr'] for p in get('./p:txBody/a:p')):
            errors.append('题签双向居中')
        if outline:
            if get('./p:spPr/a:ln/@w')!=['12700']:errors.append('空心签线宽')
        elif not get('./p:spPr/a:ln/a:noFill') or not get('./p:spPr/a:effectLst/a:outerShdw'):
            errors.append('实底签无描边、轻投影')
    if role=='dark_capsule':
        try:check_stage_title(a.text)
        except ValueError:errors.append('深色圆端内容')
    if errors:yield dict(slide=n,shape=a.shape_id,kind='label_style',review=sorted(set(errors)))


def inspect(file, plans=None):
    file = Path(file)
    return _inspect(file, Presentation(file), plans)


def _inspect(file, prs, plans):
    pages = range(1, len(prs.slides)+1)
    report = dict(file=file.name, sha256=digest(file), pages=len(pages),
                  edit=edit_roundtrip(file, pages), charts=[], alerts=[], hidden=[])
    for n, slide in enumerate(prs.slides, 1):
        plan = (plans or {}).get(str(n),{})
        purposes=plan.get('purposes',plan.get('research',{}).get('required',{}).get('purposes',{}))
        if plan:
            from research_layout import panel_issues
            from evidence_parts import check_category_grids
            nodes = {s.shape_id:s._element for s in slide.shapes}
            try:
                shapes={a.shape_id:a for a in slide.shapes}
                for sid,record in plan.get('research',{}).get('objects',{}).items():
                    if not record.get('text'):continue
                    from native_style import TEXT_PROFILES,read_role
                    role=record['name'].rsplit('_',1)[0]
                    if role not in TEXT_PROFILES:continue
                    _,style=read_role({'role':role},PROFILE)
                    actual=plan.get('text_styles',{}).get(sid)
                    default=[style['font_pt'],style['bold'],style.get('line_spacing')]
                    if actual and actual[:3]==default:continue
                    faults=set(type_errors(shapes[int(sid)].text_frame,*default))
                    if faults:report.setdefault('style_watch',[]).append(dict(slide=n,
                        message=f"对象{sid} 与默认样式有差异（{'、'.join(sorted(faults))}），核对是否为指定样式或认可手调。"))
                for sid,style in plan.get('text_styles',{}).items():
                    faults=set(type_errors(shapes[int(sid)].text_frame,*style))
                    if faults:report['alerts'].append(dict(slide=n,shape=int(sid),kind='text_style',review=sorted(faults)))
                report['alerts'].extend(table_issues(shapes,plan,n))
                for sid,(purpose,kind) in purposes.items():
                    if not shapes[int(sid)].name.startswith(kind+'_'):
                        report['alerts'].append(dict(slide=n,shape=int(sid),kind='label_role',expected=kind))
                for mid,bid,did,kid,hid,tid,lo,hi,minimum,idx in plan.get('focus_rows',[]):
                    m,b,d,k,h,t=[shapes[v] for v in (mid,bid,did,kid,hid,tid)]
                    if (b.text!=str(idx) or k.text!=str(idx)
                        or abs(b.top+b.height/2-m.top-m.height/2)>12700
                        or min(d.width/m.width,d.height/m.height)<minimum-.005
                        or any(a.top.pt<lo-1 or a.top.pt+a.height.pt>hi+1 for a in (d,k,h,t))
                        or b.left<m.left+m.width or b.left+b.width>d.left or d.left+d.width>min(k.left,t.left)
                        or t.top<h.top+h.height):
                        report['alerts'].append(dict(slide=n,kind='focus_pair',mark=mid))
                for sid,text in plan.get('diagram_symbols',[]):
                    if shapes[sid].text!=text or shapes[sid].height.pt>41:
                        report['alerts'].append(dict(slide=n,kind='diagram_symbol',shape=sid))
                for gid,title,parts in plan.get('drawings',[]):
                    g=shapes[gid]
                    if g.name!=title or [a.name for a in getattr(g,'shapes',[])]!=parts:
                        report['alerts'].append(dict(slide=n,kind='native_drawing',group=gid))
                for gid,mid,bid,rx,ry,did,lo,hi in plan.get('callout_pairs',[]):
                    g,m,b,t=[shapes[k] for k in (gid,mid,bid,did)]
                    if (m.text!=b.text or g.rotation or abs(m.left+m.width/2-g.left-rx*g.width)>12700
                        or abs(m.top+m.height/2-g.top-ry*g.height)>12700
                        or t.top<lo*12700-12700 or t.top+t.height>(hi+1)*12700):
                        report['alerts'].append(dict(slide=n,kind='callout_pair',mark=mid))
                for spec in plan.get('sentence_columns',[]):
                    from studio import sentence_positions
                    try:
                        positions=list(sentence_positions(shapes,spec))
                    except (KeyError,TypeError,AttributeError,ValueError) as exc:
                        report['alerts'].append(dict(slide=n,kind='column_fit',fix=str(exc)))
                        continue
                    for obj,top in positions:
                        if abs(obj.top.pt-top)>1:
                            report['alerts'].append(dict(slide=n,kind='column_position',shape=obj.shape_id))
                for sid,lo,hi in plan.get('row_bounds',[]):
                    t=shapes[sid]
                    if t.height>(hi-lo)*12700 or abs(2*t.top+t.height-(lo+hi)*12700)>25400:
                        report['alerts'].append(dict(slide=n,kind='row_bounds',shape=sid))
                for head,image,table,index,name in plan.get('matched_columns',[]):
                    lab,pic,tbl=shapes[head],shapes[image],shapes[table]
                    widths=[c.width for c in tbl.table.columns]
                    pos=tbl.left+sum(widths[:index])+widths[index]/2
                    if (lab.text!=name or any(abs(obj.left+obj.width/2-pos)>12700 for obj in (lab,pic))
                        or pic.top+pic.height>tbl.top or lab.top+lab.height>pic.top):
                        report['alerts'].append(dict(slide=n,kind='matched_column',pair=[head,image],column=index+1))
                for source,mark,coords in plan.get('region_links',[]):
                    pic,frame=shapes[source],shapes[mark]
                    l,t,r,b=coords
                    expected=[pic.left+l*pic.width,pic.top+t*pic.height,(r-l)*pic.width,(b-t)*pic.height]
                    actual=[frame.left,frame.top,frame.width,frame.height]
                    if (any(abs(a-e)>12700 for a,e in zip(actual,expected)) or pic.rotation or frame.rotation
                        or any((pic.crop_left,pic.crop_top,pic.crop_right,pic.crop_bottom))):
                        report['alerts'].append(dict(slide=n,kind='region_shift',pair=[source,mark]))
                for source,caption in plan.get('evidence_pairs',[]):
                    obj,note=shapes[source],shapes[caption]
                    if (obj.left+obj.width/2<note.left or obj.left+obj.width/2>note.left+note.width
                        or obj.top+obj.height>note.top+12700):
                        report['alerts'].append(dict(slide=n,kind='evidence_alignment',pair=[source,caption]))
                report['alerts'].extend(panel_issues(slide,plan,n))
                report['alerts'].extend(check_category_grids(nodes,None,plan.get('category_grids',[]),n))
            except (KeyError, ValueError, AttributeError, IndexError, TypeError) as exc:
                report['alerts'].append(dict(slide=n,kind='layout_incomplete',fix=str(exc)))
        if slide._element.get('show') in ('0','false'):
            report['hidden'].append(n)
        if (prs.slide_width.pt, prs.slide_height.pt) == (960,540):
            report['alerts'].extend(geometry_alerts(slide._element,n))
        for a in slide.shapes:
            report['alerts'].extend(label_issues(a,n,str(a.shape_id) in purposes))
            if a.has_chart:
                book = a.chart.part.chart_workbook.xlsx_part
                if book is None:report.setdefault('style_watch',[]).append(dict(slide=n,
                    message=f'图表对象{a.shape_id} 未发现嵌入工作簿，核对外链来源和数据可编辑性。'))
                report['charts'].append(dict(page=n, id=a.shape_id, workbook=book is not None))
            if a.left is None or a.top is None or a.width is None or a.height is None:
                continue
            left,top,width,height=a.left,a.top,a.width,a.height
            if int(a.shape_type)==9 and a.rotation%180==90:
                left,top=left+(width-height)/2,top+(height-width)/2
                width,height=height,width
            if min(left,top,prs.slide_width-left-width,prs.slide_height-top-height)<-12700:
                report['alerts'].append(dict(slide=n,shape=a.shape_id,kind='edge'))
    return report


def summary_overflow(page,box,text):
    """Require matching text and visible dark ink beyond the fixed light strip."""
    import pymupdf
    # A wrapped first or last line can have its centre outside the strip.
    # Match complete adjacent words before testing ink, excluding unrelated captions.
    target=''.join(text.split())
    if not target:return False
    nearby=[w for w in page.get_text('words')
            if box.x0 <= (w[0]+w[2])/2 <= box.x1 and w[3]>box.y0-box.height and w[1]<box.y1+box.height]
    words=[]
    for i,w in enumerate(nearby):
        if not target.startswith(w[4]):continue
        end=i
        pos=0
        while end<len(nearby) and pos<len(target) and target.startswith(nearby[end][4],pos):
            pos+=len(nearby[end][4])
            end+=1
        if pos==len(target) and any(a[1]<box.y1 and a[3]>box.y0 for a in nearby[i:end]):
            words=nearby[i:end]
            break
    if not words:return False
    if max(w[1] for w in words)-min(w[1] for w in words)<.45*box.height:return False
    for x,y,u,v,*_ in words:
        for lo,hi in ((y,box.y0-1),(box.y1+1,v)):
            if hi<=lo:continue
            clip=pymupdf.Rect(x,lo,u,hi) & page.rect
            if clip.is_empty:continue
            ink=page.get_pixmap(clip=clip,colorspace=pymupdf.csGRAY,alpha=False,annots=False)
            if sum(value<115 for value in ink.samples)>=4:return True
    return False

def rendered_labels(page,slide,width,height):
    """PDF text bounds include font metrics. Flag candidates, never auto-resize."""
    from native_style import FIXED_LABELS
    from pymupdf import Rect
    sx,sy=page.rect.width/width,page.rect.height/height
    for shape in slide.shapes:
        summary=shape.name==PROFILE['paper_opening']['native_objects']['paper_summary']
        if not shape.has_text_frame or (not summary and shape.name.rsplit('_',1)[0] not in FIXED_LABELS):
            continue
        box=Rect(shape.left.pt*sx,shape.top.pt*sy,
            (shape.left.pt+shape.width.pt)*sx,(shape.top.pt+shape.height.pt)*sy)
        if summary:
            if summary_overflow(page,box,shape.text):
                yield dict(slide=page.number+1,shape=shape.shape_id,kind='opening_summary_overflow',fix='导读灰条文字越界，精简后重新渲染')
            continue
        hits=[r for r in page.search_for(shape.text.strip()) if r.intersects(box)]
        if not hits:
            yield dict(slide=page.number+1,shape=shape.shape_id,kind='label_unmatched')
            continue
        span=hits[0]
        for r in hits[1:]:
            span |= r
        exceeds=max((box.x0-span.x0)/sx,(span.x1-box.x1)/sx,(box.y0-span.y0)/sy,(span.y1-box.y1)/sy)
        if exceeds>2:
            yield dict(slide=page.number+1,shape=shape.shape_id,kind='label_bounds',pt=round(exceeds,1))


def images(file, out, report, target,plans=None, *, deck=None):
    if deck is None:
        deck=Presentation(target)
    import pymupdf
    from render_review import inspect_page,write_review
    from visual_path import walkthrough
    rendered=[]
    # Small, unmodified projections for the first read, separate from the full zoom.
    (out/'screen').mkdir(exist_ok=True)
    with pymupdf.open(file) as doc:
        if len(doc)!=report['pages']:
            raise ValueError('导出页数不符，请检查隐藏页和实际导出文件')
        for i,page in enumerate(doc,1):
            slide=deck.slides[i-1]
            if i not in report.get('hidden',[]) and str(i) not in report.get('hidden',[]):
                page.get_pixmap(matrix=pymupdf.Matrix(720/page.rect.width,720/page.rect.width),annots=False).save(out/'screen'/f'{i:02}.png')
            rendered.append(inspect_page(page,slide,deck.slide_width.pt,deck.slide_height.pt))
            plan=(plans or {}).get(str(i),{})
            rendered[-1]['watch'].extend(walkthrough(slide,plan))
            for alert in rendered_labels(page,slide,deck.slide_width.pt,deck.slide_height.pt):
                if alert['kind'] in ('label_unmatched','label_bounds'):
                    note='未匹配到文字' if alert['kind']=='label_unmatched' else f"字界超出约 {alert['pt']} pt"
                    rendered[-1]['watch'].append(dict(kind=alert['kind'],ids=[alert['shape']],
                        message=f'题签{note}，请放大核实实际文字和框边。'))
                else:report['alerts'].append(alert)
            page.get_pixmap(matrix=pymupdf.Matrix(1600/page.rect.width,1600/page.rect.width)).save(out/f'{i:02}.png')
    report['pdf_sha256']=digest(file)
    write_review(out,report,rendered)
    # Only the author's own registered frame can make this a hard issue.
    for alert in report['render_watch']:
        if alert['kind']!='frame_edge' or alert['gap']>=-1:continue
        scope=(plans or {}).get(str(alert['slide']),{}).get('section_frames',[])
        if any(item[0]==alert['ids'][1] for item in scope):
            report['alerts'].append(dict(slide=alert['slide'],kind='frame_escape',
                                          pair=alert['ids'],fix=alert['message']))
    from reading import reading_review
    reading_review(deck,out,report,plans)


def fresh_wps_pdf(pptx, destination, hidden_pages):
    from pywintypes import com_error
    from textbox_geometry import open_wps

    try:
        with open_wps(pptx) as (app, deck):
            renderer = f"WPS {app.Version}"
            for index in hidden_pages:
                # Export all physical pages. Only this read-only application session is changed.
                deck.Slides(index).SlideShowTransition.Hidden = 0
            deck.SaveAs(str(destination), 32)
    except com_error as exc:
        raise ValueError(f"WPS could not export the physical pages: {exc}") from exc
    return renderer

@wps_batch()
def proof(src,out,engine='auto',fit=False,review=None):
    src=Path(src).resolve()
    out=Path(out).resolve()
    out.mkdir(parents=True,exist_ok=False)
    if engine not in ('auto','file','wps','office'):raise ValueError('渲染器用 auto、wps、office 或 file')
    if engine=='auto':
        from importlib.util import find_spec
        engine='wps' if find_spec('win32com') else 'office' if shutil.which('soffice') else 'file'
    target=src
    alerts, moved = [], []
    plans = layout_for(src,alerts)
    if fit:
        if engine!='wps':
            raise ValueError('--fit 只用于 WPS 新稿，其他环境省略')
        import textbox_geometry as g
        with ZipFile(src) as z:
            slides=g.inventory(z)
            height=g.page_height(z)
        if slides:
            initial=digest(src)
            deck=Presentation(src)
            names=set(PROFILE['paper_opening']['native_objects'].values())-{'研究阶段页眉'}
            if len(deck.slides)>1 and names <= {a.name for a in deck.slides[1].shapes}:
                # Only the opening consumes provisional heights. The adjusted
                # file still gets a fresh, exhaustive WPS measurement below.
                if 2 not in slides:
                    raise ValueError('导读页缺少可测量的文本框')
                _,opening=g.measure_wps(src,{2:slides[2]},height)
                if digest(src)!=initial:
                    raise ValueError('导读测量期间文件有变化，重新核验')
                place_opening(deck.slides[1],2,dict(measurements=opening))
                adjusted=out/'opening-work.pptx'
                with adjusted.open('xb') as stream:
                    deck.save(stream)
                with ZipFile(adjusted) as z:
                    slides=g.inventory(z)
                initial=digest(adjusted)
            else:
                adjusted=src
            del deck
            app,rows=g.measure_wps(adjusted,slides,height)
            ev=dict(schema_version=2,source_sha256=initial,renderer=app,scope=None,
                    measurements=rows,measurement_method='wps',operation='TextFrame2.AutoSize reset and reflow')
            target=out/("fitted-"+src.name)
            if any(plan.get('sentence_columns') or plan.get('row_bounds') or plan.get('auto_dividers') for plan in plans.values()):
                with tempfile.TemporaryDirectory(dir=out) as folder:
                    normalized = Path(folder)/'normalized.pptx'
                    g.normalize(adjusted,normalized,slides,ev,None)
                    moved = align_dividers(normalized,target,plans,alerts)
            else:
                g.normalize(adjusted,target,slides,ev,None)
            ev['normalized_sha256']=digest(target)
            # Positioning changes the y-origin in the original measurement.
            # Keep that evidence. Reopen the actual positioned file exactly once.
            if moved:
                (out/'geometry-before-move.json').write_text(json.dumps(ev,ensure_ascii=False,indent=2),'utf8')
                with ZipFile(target) as package:
                    placed=g.inventory(package)
                old={(r['slide'],r['shape_id']):r for r in rows}
                # Only registered y coordinates may move, never text, width or height.
                if {(n,i) for n,(_,_,boxes) in placed.items() for i in boxes}!=set(old):
                    raise ValueError('重排后文字框清单改变')
                for n,(_,_,boxes) in placed.items():
                    for i,(_,name,bounds) in boxes.items():
                        r=old[n,i]
                        x,y,w,h=r['source_pt']
                        natural=r['natural_height_pt']
                        top=y+h-natural if r['bottom_anchored'] else y
                        if (name!=r['name'] or not all(g.near(a,b) for a,b in zip(
                             [x,w,natural],[bounds[0],bounds[2],bounds[3]])) or
                            ([n,i] not in moved and not g.near(bounds[1],top))):
                            raise ValueError(f'重排意外改变第 {n} 页对象 {i}')
                renderer,measured=g.measure_wps(target,placed,height)
                if digest(target)!=ev['normalized_sha256']:
                    raise ValueError('重排复测时稿件已改变')
                ev=dict(schema_version=2,source_sha256=digest(target),renderer=renderer,
                        scope=None,measurements=measured,measurement_method='wps',
                        operation='Reopen positioned copy, reset TextFrame2.AutoSize and verify')
            (out/'geometry.json').write_text(json.dumps(ev,ensure_ascii=False,indent=2),'utf8')
            geometry = g.verify(target,out/'geometry.json')
            alerts.extend(geometry.get('issues',[]))
            if plans:
                with target.with_suffix('.layout.json').open('x',encoding='utf8') as f:
                    json.dump(dict(sha256=digest(target),pages=plans),f,ensure_ascii=False)
    # Share the read-only model within this proof only. The edit test and
    # the final independent package review both reopen the file themselves.
    expected = digest(target)
    readonly=Presentation(target)
    report=_inspect(target,readonly,plans)
    if report['sha256'] != expected:
        raise ValueError('回读期间文件有变化，重新核验')
    from content_probe import audit,save
    report['content_review']=list(audit(readonly))
    if report['content_review']:
        save(report['content_review'],out/'notes-review.json')
        print('备注读数未在可编辑正文找到，核对原图与原件。页码',
              [v['page'] for v in report['content_review']],out/'notes-review.json')
    # Inspection and fitting can both encounter exactly the same column failure.
    failed_columns={(a['slide'],a['fix']) for a in alerts if a.get('kind')=='column_fit'}
    report['alerts']=[a for a in report['alerts'] if a.get('kind')!='column_fit'
                      or (a.get('slide'),a.get('fix')) not in failed_columns]
    report['alerts'].extend(alerts)
    rows={(int(n),a[0]) for n,plan in plans.items() for a in plan.get('row_bounds',[])}
    columns={(int(n),sid) for n,plan in plans.items() for col in plan.get('sentence_columns',[]) for sid in col['ids']}
    report['layout'] = dict(components={n:list(plan) for n,plan in plans.items()},
                            moved_dividers=[a for a in moved if tuple(a) not in rows|columns],
                            reflowed_text=[a for a in moved if tuple(a) in columns],
                            centered_text=[a for a in moved if tuple(a) in rows])
    report['renderer']=None
    log=out/'report.json'
    def record():
        log.write_text(json.dumps(report,ensure_ascii=False,indent=2),'utf8')
    record()
    pdf=out/target.with_suffix('.pdf').name
    if engine=='wps':
        report['renderer']=fresh_wps_pdf(target,pdf,report['hidden'])
    elif engine=='office':
        with tempfile.TemporaryDirectory() as folder:
            subprocess.run(['soffice','-env:UserInstallation='+Path(folder).as_uri(),'--headless',
                            '--convert-to','pdf','--outdir',str(out),str(target)], check=True,timeout=180)
        report['renderer']='LibreOffice'
    if engine!='file':
        images(pdf,out,report,target,plans,deck=readonly)
        if digest(target)!=report['sha256']:
            raise ValueError('制图期间文件有变化，重新核验')
        record()
    del readonly
    from deck_review import check
    from package_release import check_review_source
    check_review_source(__file__)
    decision=json.loads(Path(review).read_text('utf-8-sig')) if review else None
    if decision and fit and decision.get('sha256')==digest(src):
        decision['sha256']=digest(target)
    plan,errors=check(target,decision,plans)
    if plan['sha256'] != report['sha256'] or digest(target) != report['sha256']:
        raise ValueError('验收期间稿件已改变，请对同一版本重新核验')
    (out/'review-plan.json').write_text(json.dumps(plan,ensure_ascii=False,indent=2),'utf8')
    report['review_sha256']=digest(out/'review-plan.json')
    if target.parent not in (out,out.parent):report['source_path']=str(target)
    for row in report.get('style_watch',[]):print('样式复看',row['slide'],row['message'])
    if plan.get('wording_watch'):
        print('措辞复看',*plan['wording_watch'],sep='\n')
    if report['alerts']:
        errors.append('有未解决的几何或对象提示，查 report.json')
        for alert in report['alerts']:
            if alert.get('kind') in ('table_style','text_style','table_emphasis','label_style','label_role','frame_escape'):
                print('对象回读',alert)
    if not report.get('pdf_sha256'):errors.append('未完成实页渲染')
    if report.get('pdf_sha256'):
        report['images']={f'{i:02}.png':digest(out/f'{i:02}.png') for i in range(1,report['pages']+1)}
        report['screen']={p.name:digest(p) for p in (out/'screen').glob('*.png')}
    layout=target.with_suffix('.layout.json')
    if layout.is_file():
        stamp=digest(layout)
        if layout_for(target,[])!=plans or digest(layout)!=stamp:
            errors.append('检查过程中布局记录已变化，请重新核验')
        report['layout_sha256']=stamp
    elif plans:errors.append('缺少本次回读使用的布局记录')
    report['technical']=dict(status='BLOCKED' if errors else 'READY',errors=errors)
    report['delivery']=dict(status='BLOCKED' if errors else 'REVIEW_REQUIRED',errors=errors)
    record()
    for msg in errors:print('未通过',msg)
    print(target, report['pages'],'页',report['renderer'] or '仅文件，尚未渲染',
          '需复核的几何提示',len(report['alerts']),log)
    if not errors:
        print('投影连翻',out/'screen','逐页放大核依据、层级、字体、颜色、间距和裁边，含隐藏页',out)
        print('新稿、重排和独立论证单页先看实图修正，再独审。见',Path(__file__).resolve().parents[1]/'references/peer.md')
    return report


def local_edit(before,after):
    """Check observable text-only scope. A matching structure alone does not rule out re-layout."""
    from hashlib import sha256
    def inventory(path):
        doc=Presentation(path)
        structure=[doc.slide_width,doc.slide_height]
        words=[]
        def walk(items):
            for a in items:
                bounds=tuple(round(v.pt,1) if v is not None else None for v in (a.left,a.top,a.width,a.height))
                structure.append((a.shape_id,a._element.tag,bounds,round(a.rotation,2)))
                if a.has_text_frame:words.append(a.text)
                if a.has_table:
                    words.extend(c.text for c in a.table.iter_cells())
                    structure.append(([c.width for c in a.table.columns],[r.height for r in a.table.rows]))
                if hasattr(a,'shapes'):walk(a.shapes)
                if int(a.shape_type)==13:
                    structure.append((sha256(a.image.blob).digest(),a.crop_left,a.crop_top,a.crop_right,a.crop_bottom))
                if a.has_chart:
                    structure.append(a.chart._chartSpace.xpath('.//c:pt/c:v/text()'))
        for slide in doc.slides:
            structure.append((slide.slide_id,slide._element.get('show') in ('0','false')))
            walk(slide.shapes)
            note=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
            words.append(note.text if note is not None else '')
        return structure,words
    base,old=inventory(before)
    current,new=inventory(after)
    if base!=current:raise ValueError('画幅、页序、对象位置、图片或图表数据已变化，请核对范围。重排用独立评审。')
    if old==new:raise ValueError('未发现正文、表格或备注改字，请核对原件和修改副本。')


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pptx',type=Path)
    parser.add_argument('out',type=Path)
    parser.add_argument('--engine',choices=['auto','wps','office','file'],default='auto')
    parser.add_argument('--fit',action='store_true',help='WPS 测量新稿的自然文本高度，另存副本再渲染')
    parser.add_argument('--review',type=Path,help='已核对的 review-plan.json')
    parser.add_argument('--original',type=Path,help='局部改字前的原件')
    parser.add_argument('--deliver',type=Path,help='局改看图后从同一初检目录另存。新稿和整稿重排用 peer.py')
    args=parser.parse_args()
    if args.deliver:
        from peer import snapshot
        from package_release import check_review_source
        check_review_source(__file__)
        if not args.original or not args.original.is_file() or args.fit:
            parser.error('仅局部改字可在看图后用 --original 原稿.pptx 另存。新稿和重排用 peer.py')
        if not (args.out/'report.json').is_file():
            parser.error('先省略 --deliver 渲染修改副本，核对实页后沿用同一初检目录')
        state=snapshot(args.out,args.pptx)
        plans=layout_for(args.pptx,[])
        if args.review and not plans:
            prior=json.loads(args.review.read_text('utf8')).get('pages',{})
            if any(v.get('fact') for v in prior.values()):parser.error('请找回对应稿件的 .layout.json')
        records=[p['research']['required'] for p in plans.values() if p.get('research')]
        if any(v.get('trial') for v in records):
            parser.error('局部试排不能交付')
        if any(v.get('outline') for v in records):
            parser.error('整稿请用 peer.py deliver 导出已审版本')
        try:local_edit(args.original,args.pptx)
        except ValueError as exc:parser.error(str(exc))
        data=args.pptx.read_bytes()
        import hashlib
        if hashlib.sha256(data).hexdigest()!=state['sha256']:parser.error('源文件已改变')
        if args.deliver.suffix.lower()!='.pptx':parser.error('交付应为 PPTX')
        with args.deliver.open('xb') as stream:stream.write(data)
        print('已另存局改副本',args.deliver)
    else:
        r=proof(args.pptx,args.out,args.engine,args.fit,args.review)
        if r['delivery']['errors']:raise SystemExit(2)
