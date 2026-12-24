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


def place_opening(page,n,ev):
    from pptx.util import Pt
    byname = {a.name:a for a in page.shapes}
    heights = {r['name']:r['natural_height_pt'] for r in ev['measurements'] if r['slide']==n}
    profile = PROFILE['paper_opening']
    names = profile['native_objects']
    y = profile['fields'][0]['label_box_pt'][1]
    for key,field in zip(['title','author','journal'],profile['fields']):
        label = byname[names['paper_'+key+'_label']]
        a = byname[names['paper_'+key]]
        label.top = Pt(y)
        a.top = Pt(y+label.height.pt+field['label_to_value_gap_pt'])
        a.height = Pt(heights[a.name])
        y = a.top.pt+a.height.pt+(field.get('gap_after_value_pt') or 0)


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
    """Use actual normalized bounds. Only opted-in lines in the working copy may move."""
    from evidence_parts import position_template_dividers
    deck = Presentation(source)
    moved = []
    for page, plan in plans.items():
        lines = plan.get('auto_dividers', [])
        if not lines and not plan.get('row_bounds'):
            continue
        n = int(page)
        shapes = {s.shape_id:s for s in deck.slides[n-1].shapes} if n<=len(deck.slides) else {}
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


def label_issues(a,n):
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
    if role=='dark_capsule':
        try:check_stage_title(a.text)
        except ValueError:errors.append('深色圆端内容')
    if errors:yield dict(slide=n,shape=a.shape_id,kind='label_style',review=sorted(set(errors)))


def inspect(file, plans=None):
    file = Path(file)
    prs = Presentation(file)
    pages = range(1, len(prs.slides)+1)
    report = dict(file=file.name, sha256=digest(file), pages=len(pages),
                  edit=edit_roundtrip(file, pages), charts=[], alerts=[], hidden=[])
    for n, slide in enumerate(prs.slides, 1):
        plan = (plans or {}).get(str(n))
        if plan:
            from research_layout import panel_issues
            from evidence_parts import check_category_grids
            nodes = {s.shape_id:s._element for s in slide.shapes}
            try:
                shapes={a.shape_id:a for a in slide.shapes}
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
            report['alerts'].extend(label_issues(a,n))
            if a.has_chart:
                book = a.chart.part.chart_workbook.xlsx_part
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


def rendered_labels(page,slide,width,height):
    """PDF text bounds include font metrics. Flag candidates, never auto-resize."""
    from native_style import FIXED_LABELS
    from pymupdf import Rect
    sx,sy=page.rect.width/width,page.rect.height/height
    for shape in slide.shapes:
        if not shape.has_text_frame or shape.name.rsplit('_',1)[0] not in FIXED_LABELS:
            continue
        box=Rect(shape.left.pt*sx,shape.top.pt*sy,
            (shape.left.pt+shape.width.pt)*sx,(shape.top.pt+shape.height.pt)*sy)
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


def review_map(deck,out,report):
    """Bring similar evidence arrangements together, without grading them."""
    import re
    from PIL import Image, ImageDraw
    from collections import defaultdict
    families=defaultdict(list)
    for n,slide in enumerate(deck.slides,1):
        shapes=list(slide.shapes)
        pics=[a for a in shapes if a.shape_type==13 and a.width*a.height>.05*deck.slide_width*deck.slide_height]
        if not pics:continue
        main=max(pics,key=lambda a:a.width*a.height)
        pos=(main.left+main.width/2)/deck.slide_width
        side='left' if pos<.4 else 'right' if pos>.6 else 'middle'
        text=[a for a in shapes if a.has_text_frame and a.text.strip() and .21<a.top/deck.slide_height<.92]
        ordinary=[a for a in text if a.name.startswith(('body_', 'short_body_'))]
        if not ordinary:continue
        clues=[a.text[:110] for a in ordinary if re.search(r'\d+[.]\d+|\d+[%％]|局部|放大|箭头|圈出',a.text)]
        families[(side,len(pics))].append(dict(page=n,passages=clues))
    report['review']=[]
    for (side,count),items in families.items():
        if len(items)<2 and not items[0]['passages']:continue
        report['review'].append(dict(position=side,pictures=count,items=items))
        for start in range(0,len(items),6):
            group=items[start:start+6]
            if len(group)<2:continue
            sheet=Image.new("RGB",(1200,370*((len(group)+1)//2)),"#e3e8ec")
            for j,it in enumerate(group):
                x,y=j%2*600,j//2*370
                with Image.open(out/("%02d.png"%it["page"])) as im:
                    im.thumbnail((594,340))
                    sheet.paste(im,(x+3,y+3))
                ImageDraw.Draw(sheet).text((x+8,y+345),str(it['page']),fill="black")
            sheet.save(out/f"review-{side}-{count}-{start}.jpg",quality=92)
    if report['review']:
        print("对照 review 图片与 report.review 中的原句，查不同任务是否套用同一构图，读数和局部能否直接找到。仅供回看。")


def images(file, out, report, target):
    deck=Presentation(target)
    import pymupdf
    with pymupdf.open(file) as doc:
        if len(doc)!=report['pages']:
            raise ValueError('导出页数不符，请检查隐藏页和实际导出文件')
        for i,page in enumerate(doc,1):
            slide=deck.slides[i-1]
            leads=[o for o in slide.shapes if o.name.startswith(('heading_','lead_')) and o.has_text_frame]
            if leads:
                top=max(o.top.pt+o.height.pt for o in leads)*page.rect.height/deck.slide_height.pt
                if 0<top<page.rect.height*.55:
                    folder=out/'evidence'
                    folder.mkdir(exist_ok=True)
                    clip=pymupdf.Rect(0,top,page.rect.width,page.rect.height)
                    page.get_pixmap(clip=clip,matrix=pymupdf.Matrix(1.5,1.5)).save(folder/f'{i:02}.png')
            report['alerts'].extend(rendered_labels(page,deck.slides[i-1],deck.slide_width.pt,deck.slide_height.pt))
            page.get_pixmap(matrix=pymupdf.Matrix(1600/page.rect.width,1600/page.rect.width)).save(out/f'{i:02}.png')
    report['pdf_sha256']=digest(file)
    review_map(deck,out,report)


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

def proof(src,out,engine='auto',fit=False,review=None):
    src=Path(src).resolve()
    out=Path(out).resolve()
    out.mkdir(parents=True,exist_ok=False)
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
            app,rows=g.measure_wps(src,slides,height)
            from template_guard import PROFILE
            deck=Presentation(src)
            names=set(PROFILE['paper_opening']['native_objects'].values())-{'研究阶段页眉'}
            if len(deck.slides)>1 and names <= {a.name for a in deck.slides[1].shapes}:
                place_opening(deck.slides[1],2,dict(measurements=rows))
                adjusted=out/'opening-work.pptx'
                with adjusted.open('xb') as stream:
                    deck.save(stream)
                with ZipFile(adjusted) as z:
                    slides=g.inventory(z)
                initial=digest(adjusted)
                app,rows=g.measure_wps(adjusted,slides,height)
            else:
                adjusted=src
            ev=dict(schema_version=2,source_sha256=initial,renderer=app,scope=None,
                    measurements=rows,measurement_method='wps',operation='TextFrame2.AutoSize reset and reflow')
            target=out/("fitted-"+src.name)
            if any(plan.get('row_bounds') or plan.get('auto_dividers') for plan in plans.values()):
                with tempfile.TemporaryDirectory(dir=out) as folder:
                    normalized = Path(folder)/'normalized.pptx'
                    g.normalize(adjusted,normalized,slides,ev,None)
                    moved = align_dividers(normalized,target,plans,alerts)
            else:
                g.normalize(adjusted,target,slides,ev,None)
            ev['normalized_sha256']=digest(target)
            (out/'geometry.json').write_text(json.dumps(ev,ensure_ascii=False,indent=2),'utf8')
            geometry = g.verify(target,out/'geometry.json')
            alerts.extend(geometry.get('issues',[]))
            if plans:
                with target.with_suffix('.layout.json').open('x',encoding='utf8') as f:
                    json.dump(dict(sha256=ev['normalized_sha256'],pages=plans),f,ensure_ascii=False)
    report=inspect(target,plans)
    from content_probe import audit,save
    report['content_review']=list(audit(Presentation(target)))
    save(report['content_review'],out/'notes-review.json')
    from reading import critique
    report['design_review']=list(critique(Presentation(target)))
    for item in report['design_review']:print('构图复看',item['slide'],*item['actions'])
    report['alerts'].extend(alerts)
    rows={(int(n),a[0]) for n,plan in plans.items() for a in plan.get('row_bounds',[])}
    report['layout'] = dict(components={n:list(plan) for n,plan in plans.items()},
                            moved_dividers=[a for a in moved if tuple(a) not in rows],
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
        images(pdf,out,report,target)
        if digest(target)!=report['sha256']:
            raise ValueError('制图期间文件有变化，重新核验')
        record()
    from deck_review import check
    from package_release import check_review_source
    check_review_source(__file__)
    decision=json.loads(Path(review).read_text('utf8')) if review else None
    if decision and fit and decision.get('sha256')==digest(src):
        decision['sha256']=digest(target)
    plan,errors=check(target,decision,plans)
    if decision and decision.get('sha256')==plan['sha256']:
        for key in ('key_page','pair_report','pair_pages','choice','tradeoff'):
            if key in decision:plan[key]=decision[key]
    (out/'review-plan.json').write_text(json.dumps(plan,ensure_ascii=False,indent=2),'utf8')
    if report['alerts']:errors.append('有未解决的几何或对象提示，查 report.json')
    if not report.get('pdf_sha256'):errors.append('未完成实页渲染')
    report['delivery']=dict(status='BLOCKED' if errors else 'READY',errors=errors)
    record()
    for msg in errors:print('未通过',msg)
    print(target, report['pages'],'页',report['renderer'] or '仅文件，尚未渲染',
          '需复核的几何提示',len(report['alerts']),log)
    return report


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pptx',type=Path)
    parser.add_argument('out',type=Path)
    parser.add_argument('--engine',choices=['auto','wps','office','file'],default='auto')
    parser.add_argument('--fit',action='store_true',help='WPS 测量新稿的自然文本高度，另存副本再渲染')
    parser.add_argument('--review',type=Path,help='已核对的 review-plan.json')
    parser.add_argument('--deliver',type=Path,help='仅通过验收时导出新 PPTX')
    parser.add_argument('--peer',type=Path,help='核对复核意见、成稿与实图')
    args=parser.parse_args()
    full=[v['research']['required'] for v in layout_for(args.pptx,[]).values()
          if v.get('research',{}).get('required',{}).get('outline')] if args.deliver else []
    if any(v.get('trial') for v in full):parser.error('双案仅供试排，选稿后再交付')
    if args.deliver:
        from package_release import check_review_source
        check_review_source(__file__)
    if args.deliver and args.review:
        prior=json.loads(args.review.read_text('utf8')).get('pages',{})
        if any(v.get('fact') for v in prior.values()) and not layout_for(args.pptx,[]):
            parser.error('缺少与稿件对应的 .layout.json，无法复核原生对象与提纲')
    if full:
        from study import portions,signature
        expected=signature(portions())
        if any(v.get('guide_source')!=expected for v in full):
            parser.error('整稿与现行规则阅读记录不符，按 SKILL.md 重新核对后生成')
    if full and not args.peer:
        parser.error('整稿交付须先完成整稿复审并传 --peer，见 references/peer.md。普通试排不加 --deliver。')
    r=proof(args.pptx,args.out,args.engine,args.fit,args.review)
    if r['delivery']['errors']:raise SystemExit(2)
    if args.deliver:
        src=args.out/r['file'] if args.fit else args.pptx
        if args.peer:
            from peer import verify
            check_review_source(__file__)
            verify(args.peer,args.out,src)
        check_review_source(__file__)
        data=src.read_bytes()
        import hashlib
        if hashlib.sha256(data).hexdigest()!=r['sha256']:raise ValueError('源文件已改变')
        if args.deliver.suffix.lower()!='.pptx':parser.error('交付应为 PPTX')
        with args.deliver.open('xb') as stream:stream.write(data)
        print('通过程序检查，已另存',args.deliver)
