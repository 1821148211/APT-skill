"""Measure, reflow, export and check a new native portable or preset blue deck or preflight an existing export."""
import argparse
from hashlib import sha256
from pathlib import Path
import json
from zipfile import ZipFile
import re
from xml.etree import ElementTree as ET
from PIL import Image, ImageDraw
from check_pptx_style import check, presentation_slide_parts
from template_guard import PROFILE, objects, object_identity, NS, RULE, protect_new
from textbox_geometry import (inventory, page_height, measure_wps, normalize, verify_geometry,
                              open_wps, fingerprint, check_declared_textboxes)
from strict_delivery import validate_schema, box_pt, paper_image
from review_body import inspect


def read(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def dump(path, obj):
    if path.exists():
        raise FileExistsError(f'{path} 已存在。请在新目录复验，保留原记录')
    with path.open('x',encoding='utf8') as f:
        json.dump(obj,f,ensure_ascii=False,indent=2)


def page_map(specs,mode,shown,count,scope):
    """Positional plans are unambiguous only for an entire visible custom deck."""
    if isinstance(specs,list):
        if mode!='custom' or scope or len(shown)!=count or len(specs)!=count:
            raise ValueError('数组页纲只适用于全部可见的自带模板整份文件，每页一项。局改或隐藏页请用实体页号对象。')
        if any(isinstance(row,dict) and any(k in row for k in ('page','slide','page_number','slide_number')) for row in specs):
            raise ValueError('页纲含显式页码，请改用实体页号作键，勿混用数组位置。')
        specs={str(n):row for n,row in enumerate(specs,1)}
    if not isinstance(specs,dict) or not all(isinstance(v,dict) for v in specs.values()):
        raise ValueError('页纲应为实体页号到逐页记录的映射。')
    return specs


def check_thresholds(slide,entries,n):
    """Compare chart, axis and editable worksheet to the recorded observations."""
    from io import BytesIO
    from decimal import Decimal,InvalidOperation
    from openpyxl import load_workbook
    from openpyxl.utils.exceptions import InvalidFileException
    from zipfile import BadZipFile
    from review_story import chart_entries
    from strict_delivery import CHART_NS
    from pptx.oxml.ns import qn
    charts={s.shape_id:s.chart for s in slide.shapes if s.has_chart}
    ns={**CHART_NS,'a':qn('a:ln')[1:].split('}')[0]}
    def num(x):
        v=Decimal(str(x))
        if not v.is_finite():raise ValueError('非有限值')
        return v
    for spec in entries:
        ident=None
        try:
            ident=spec['id']
            chart=charts[ident]
            root=ET.fromstring(chart.part.blob)
            line,=root.findall('.//c:lineChart',ns)
            a,b=line.findall('c:ser',ns)
            v,=root.findall('.//c:valAx',ns)
            cat,=root.findall('.//c:catAx',ns)
            def prop(node,path):
                child=node.find(path,ns)
                return None if child is None else child.get('val')
            if (prop(line,'c:grouping')!='standard' or v.find('c:scaling/c:logBase',ns) is not None
                    or v.find('c:dispUnits',ns) is not None or any(prop(ax,'c:scaling/c:orientation') not in (None,'minMax') for ax in (v,cat))):
                raise ValueError('仅可用同一正向线性值轴和普通分类轴')
            if [num(prop(v,path)) for path in ('c:scaling/c:min','c:scaling/c:max','c:majorUnit')]!=list(map(num,spec['axis'])):
                raise ValueError('值轴范围或步长变化')
            if (a.find('c:spPr/a:ln/a:noFill',ns) is None or prop(a,'c:marker/c:symbol')!='circle'
                    or prop(b,'c:spPr/a:ln/a:prstDash')!='dash' or b.find('c:spPr/a:ln/a:noFill',ns) is not None
                    or root.find('c:chart/c:legend',ns) is None):
                raise ValueError('保持各点独立、判据虚线及原生图例可见')
            keys=spec['labels'];limit=spec['limit'];metric=spec['metric']
            if 'reference_format' in spec:
                from evidence_parts import threshold_label
                ref=threshold_label(metric,limit,spec['rule'],spec['reference_format'])
            else:
                ref={'<=':'上限 ≤ ','>=':'下限 ≥ '}[spec['rule']]+str(limit)
            if ref!=spec['reference']:raise ValueError('判据名称与方向或阈值不符')
            actual=[(s,k,num(x)) for s,k,x in chart_entries(chart)]
            expect=[(metric,k,num(x)) for k,x in zip(keys,spec['values'],strict=True)]+[(ref,k,num(limit)) for k in keys]
            if actual!=expect:raise ValueError('系列、类别、读数或阈值缓存变化')
            for series,col in [(a,'B'),(b,'C')]:
                formulas=[e.text for e in series.findall('.//c:f',ns)]
                if formulas!=['Sheet1!$%s$1'%col,'Sheet1!$A$2:$A$%d'%(len(keys)+1),'Sheet1!$%s$2:$%s$%d'%(col,col,len(keys)+1)]:
                    raise ValueError('类别或读数引用变化 '+col)
            book=load_workbook(BytesIO(chart.part.chart_workbook.xlsx_part.blob),read_only=True,data_only=False)
            try:
                rows=book['Sheet1'].iter_rows(min_row=1,max_row=len(keys)+1,max_col=3,values_only=True)
                if next(rows)[1:]!=(metric,ref):raise ValueError('工作簿标题发生变化')
                for (k,x,t),label,y in zip(rows,keys,spec['values'],strict=True):
                    if k!=label or num(x)!=num(y) or num(t)!=num(limit):raise ValueError('核对工作簿类别、读数及阈值 '+str(label))
            finally:book.close()
        except (ValueError,KeyError,TypeError,IndexError,AttributeError,InvalidOperation,StopIteration,BadZipFile,InvalidFileException,ET.ParseError) as exc:
            yield dict(slide=n,shape=ident,kind='threshold_plot_mismatch',fix=str(exc) or '检查图表结构与数据')



def check_intervals(slide,entries,n):
    """Check each signed estimate and both asymmetric endpoints against the plan."""
    from io import BytesIO
    from math import isclose,isfinite
    from openpyxl import load_workbook
    from openpyxl.utils.exceptions import InvalidFileException
    from zipfile import BadZipFile
    from review_story import cached_values
    from strict_delivery import CHART_NS
    shapes={s.shape_id:s for s in slide.shapes if s.has_chart}
    def equal(x,y):
        return isfinite(float(x)) and isfinite(float(y)) and isclose(float(x),float(y),abs_tol=1e-12,rel_tol=1e-12)
    for spec in entries:
        ident=None
        try:
            ident=spec['id']
            chart=shapes[ident].chart
            root=ET.fromstring(chart.part.blob)
            series,=root.findall('.//c:lineChart/c:ser',CHART_NS)
            err,=series.findall('c:errBars',CHART_NS)
            if any(err.find('c:'+key,CHART_NS).get('val')!=value
                   for key,value in [('errDir','y'),('errBarType','both'),('errValType','cust')]):
                raise ValueError('须显示双向自定义纵向区间')
            axis,=root.findall('.//c:valAx',CHART_NS)
            cat,=root.findall('.//c:catAx',CHART_NS)
            refs=cat.findall('c:crossesAt',CHART_NS)
            if (len(refs)!=1 or cat.findall('c:crosses',CHART_NS)
                    or not equal(refs[0].get('val'),spec['reference'])):
                raise ValueError('区间图横向参照线须在类别轴指定原值，检查实排纵轴刻度')
            sides=axis.findall('c:crosses',CHART_NS)
            if (len(sides)!=1 or sides[0].get('val')!='min' or axis.findall('c:crossesAt',CHART_NS)):
                raise ValueError('请将纵轴置于类别起点，避免刻度压住估计值')
            for key,path in [('lower','c:scaling/c:min'),
                             ('upper','c:scaling/c:max'),('step','c:majorUnit')]:
                if not equal(axis.find(path,CHART_NS).get('val'),spec[key]):
                    raise ValueError('参照或轴范围变化 '+key)
            book=load_workbook(BytesIO(chart.part.chart_workbook.xlsx_part.blob),read_only=True,data_only=True)
            try:
                sheet=book['Sheet1']
                rows=spec['rows']
                cells=list(sheet.iter_rows(min_row=1,max_row=len(rows)+1,max_col=4,values_only=True))
            finally:book.close()
            if cells[0][1:]!=(spec['metric'],spec['interval']+'上界减估计值',spec['interval']+'估计值减下界'):
                raise ValueError('工作表指标或区间名称不匹配')
            def data(parent,key,col,string=False):
                typ='str' if string else 'num'
                ref=parent.find('c:'+key+'/c:'+typ+'Ref',CHART_NS)
                if ref.findtext('c:f','',CHART_NS)!='Sheet1!$%s$2:$%s$%d'%(col,col,len(rows)+1):
                    raise ValueError('区间数据引用变动 '+col)
                return cached_values(ref.find('c:'+typ+'Cache',CHART_NS))
            cols=[data(series,'cat','A',True),data(series,'val','B'),data(err,'plus','C'),data(err,'minus','D')]
            for j,(original,cached,saved) in enumerate(zip(rows,zip(*cols,strict=True),cells[1:],strict=True),1):
                label,value,lo,hi=original
                for key,v,up,down in (cached,saved):
                    if (key!=label or not equal(v,value) or float(up)<0 or float(down)<0
                            or not equal(float(v)+float(up),hi) or not equal(float(v)-float(down),lo)):
                        raise ValueError(f'第 {j} 项 {label} 的类别、估计值或界限发生变化')
        except (ValueError,KeyError,TypeError,IndexError,AttributeError,BadZipFile,InvalidFileException,ET.ParseError) as exc:
            yield dict(slide=n,shape=ident,kind='interval_plot_mismatch',fix=str(exc))





def check_template_colors(root,spec,n):
    """Check only new explicitly colored objects. Skip fixed template and research artwork."""
    rows=spec.get('theme_roles')
    if rows is None:return
    from measure_slide_layout import palette,template_palette
    try:
        saved=spec['theme']
        theme=(template_palette(saved['primary'],saved['pale'],spec['tones']) if 'tones' in spec
               else palette(saved['primary'],saved['pale']))
        if not isinstance(rows,dict) or saved!=theme:raise ValueError()
    except (TypeError,KeyError,ValueError,AttributeError):
        yield dict(slide=n,kind='invalid_template_palette')
        return
    nodes={str(object_identity(a).get('id')):a for a in objects(root)}
    for ident,role in rows.items():
        node=nodes.get(ident)
        if node is None:
            yield dict(slide=n,kind='missing_theme_object',shape=ident)
            continue
        fill={'dark_label':'band','pale_label':'pale','pale_long_label':'pale','flow_arrow':('line' if 'line' in theme else 'band'),'summary_label':'summary'}.get(role)
        text={'dark_label':'band_text','pale_label':'pale_text','pale_long_label':'pale_text',
              'heading':'heading','group':'heading','subheading':'heading','main_column_heading':'heading',
              'local_result':'heading','structural_output':'heading','result':'emphasis',
              'summary_label':'summary_text','source':'source','figure_title':'body','independent_condition':'body',
              'body':'body','short_body':'body','left_single':'body','left_multiline':'body'}.get(role)
        def check(node,path,expected):
            c=node.find(path+'/a:srgbClr',NS)
            return c is not None and c.get('val','').upper()==theme[expected][1:] and not len(c)
        if fill and not check(node,'p:spPr/a:solidFill',fill):
            yield dict(slide=n,shape=ident,kind='template_fill_mismatch',expected=theme[fill])
        line={'leader':'line','connector':'line','divider':'divider','frame':'frame'}.get(role)
        if line and not check(node,'p:spPr/a:ln/a:solidFill',line if line in theme else 'band'):
            yield dict(slide=n,shape=ident,kind='template_line_mismatch',expected=theme.get(line,theme['band']))
        if text:
            runs=[r for r in node.findall('p:txBody/a:p/a:r',NS) if r.findtext('a:t','',NS).strip()]
            allowed=[text,'emphasis'] if role in ('body','short_body') else [text]
            if not runs or not all(any(check(r,'a:rPr/a:solidFill',k) for k in allowed) for r in runs):
                yield dict(slide=n,shape=ident,kind='template_text_mismatch',expected=theme[text])





def fixed_page(spec):
    return (spec.get('role') in ('cover','section','closing') and
            not any(spec.get(k) for k in ('focus','units','regions','claims','originals','interval_plots','source_refs','structure','lead')))

def plan_fields(spec,n,problems,custom=False):
    if custom and fixed_page(spec):
        return []
    if any(not isinstance(spec.get(k),str) or not spec[k].strip() for k in ('read','source')):
        problems.append(dict(slide=n,kind='missing_reading_or_source'))
    reading=compact(spec['read']) if isinstance(spec.get('read'),str) else ''
    if re.fullmatch(r'(?:左图右文|上图下文|左右对照|从左到右|从上到下|先看图|再看说明|展示结果|图文并茂|按顺序读|依次阅读|结果分析|对照分析|并列展示|[，、。,.；→])+',reading):
        problems.append(dict(slide=n,kind='generic_reading',fix='在 read 指出具体对象、参照及判断，不能只报方向或版型'))
    focus=spec.get('focus',[])
    if (not custom or focus) and (not isinstance(focus,list) or not focus or not all(isinstance(t,str) and compact(t) for t in focus)):
        problems.append(dict(slide=n,kind='missing_focus'))
        return []
    return focus


def table_fact_warnings(src,body_pages,story):
    """Flag facts only found in table cells before running Office. Never infer row identity."""
    text,table=[],[]
    with ZipFile(src) as z:
        parts=presentation_slide_parts(z)
        for n in body_pages:
            for node in objects(ET.fromstring(z.read(parts[n-1]))):
                for cell in node.findall('.//a:tc',NS):
                    table.append(compact(''.join(t.text or '' for t in cell.findall('.//a:t',NS))))
                box=box_pt(node)
                if box and 110<=box[1]<510 and node.find('p:txBody',NS) is not None:
                    text.append(compact(''.join(t.text or '' for t in node.findall('p:txBody/a:p/a:r/a:t',NS))))
    if table:
        for i,item in enumerate(story['evidence'],1):
            for fact in item.get('facts',[]):
                if (focus_matches(fact,table,split_runs=False)
                        and not focus_matches(fact,text,split_runs=False)):
                    yield f'证据 {i} 的“{fact}”仅在表格中找到。表格读数用 cells 绑定行名、列名和值，facts 只核正文文字。'


def before_wps(data,plan,src=None):
    """Skip expensive Office work for an incomplete plan or changed source."""
    specs=read(plan)
    problems=[]
    if src:
        with ZipFile(src) as z:
            parts=presentation_slide_parts(z)
            for key,page in data['slides'].items():
                if page['page_role']!='body':
                    continue
                n=int(key)
                for o in page['objects']:
                    if o['role']=='caption':
                        problems.append(dict(slide=n,kind='strict_small_note_outside_footer',shape_id=o.get('shape_id')))
                root=ET.fromstring(z.read(parts[n-1]))
                # Adjacent numeric cells must not be merged into a fictitious number.
                texts=[span for a in objects(root) for part in (a.findall('.//a:tc',NS) or [a])
                       for span in focus_spans(''.join(t.text or '' for t in part.findall('.//a:t',NS)))]
                # Charts, fields and formulae can render text outside a:t. Only warn here.
                absent=[v for v in specs.get(key,{}).get('focus',[]) if isinstance(v,str) and compact(v)
                        and not focus_matches(v,texts,split_runs=False)]
                if absent:
                    # A negative threshold is not the positive lookup requested. Look at
                    # complete text segments and leave chart-derived values to the renderer.
                    if not root.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart'):
                        fragments=[compact(''.join(r.text or '' for r in para.findall('.//a:t',NS)))
                                   for para in root.findall('.//a:p',NS)]
                        for v in absent:
                            if compact(v)[0].isdigit() and not focus_matches(v,fragments,split_runs=False) and focus_matches('-'+v,fragments,split_runs=False):
                                problems.append(dict(slide=n,kind='focus_sign',text=v,fix='文字中仅找到负值。请对照原始数据核负号，确认后改正文或 focus。'))
                    import sys
                    print(f'第{n}页未在原生文字找到 {absent}，请核实正文及图表，仍以导出检查为准',file=sys.stderr)
    seen={}
    for key,page in data['slides'].items():
        if page['page_role']!='body':
            continue
        spec=specs.get(key,{})
        plan_fields(spec,int(key),problems)
        for image in spec.get('images',[]):
            source=plan.parent/image['original']
            if source not in seen:
                seen[source]=fingerprint(source) if source.is_file() else None
            if not seen[source] or seen[source]!=image['original_sha256']:
                problems.append(dict(slide=int(key),kind='image_changed_since_plan',source=str(source)))
    return problems


def page_signatures(z):
    # Anything shared (rels, media, theme, master, order, notes) invalidates the whole cache.
    parts=presentation_slide_parts(z)
    shared=sha256()
    for path in sorted(set(z.namelist())-set(parts)):
        shared.update(path.encode()+b'\0'+sha256(z.read(path)).digest())
    return {str(i):sha256(shared.digest()+part.encode()+z.read(part)).hexdigest()
            for i,part in enumerate(parts,1)}


def saved_geometry(folder):
    if not folder:
        return None
    try:
        report=read(folder/'review.json')
        path=folder/'geometry.json'
        if fingerprint(path)!=report['artifacts']['geometry.json']:
            return None
        ev=read(path)
        if (ev.get('measurement_method')=='wps' and ev.get('scope') is None
                and not ev.get('draft_only') and ev.get('page_signatures')
                and report['pptx']==ev['normalized_sha256']==fingerprint(folder/'deck.pptx')
                and verify_geometry(folder/'deck.pptx',ev)['geometry_consistency']=='PASS'):
            return ev
    except (KeyError,TypeError,ValueError,OSError):
        pass
    return None


def calibrate(src, dst, contract, draft_from=None):
    from pptx import Presentation
    from pptx.util import Pt
    data = read(contract)
    if data['mode'] not in ('full','sample') or data['schema_version'] != 2:
        raise ValueError('Only new native work. For revisions use the scoped revision workflow.')
    with ZipFile(src) as z:
        parts = presentation_slide_parts(z)
        validate_schema(data,len(parts))
        roles = [data['slides'][str(i+1)]['page_role'] for i in range(len(parts))]
        problems = list(protect_new(z,parts,data))
        if problems:
            raise ValueError(str(problems[:4]))
    check_declared_textboxes(src,data['slides'])
    def measure(file,only=None):
        prior=saved_geometry(draft_from) if only is None else None
        with ZipFile(file) as z:
            slides, height = inventory(z),page_height(z)
            signatures=page_signatures(z) if only is None else {}
        digest = fingerprint(file)
        cached=set()
        if prior:
            cached={n for n in slides if signatures[str(n)]==prior['page_signatures'].get(str(n))}
        live={n:v for n,v in slides.items() if n not in cached and (only is None or n in only)}
        app, rows = measure_wps(file, live, height)
        if cached and app!=prior['renderer']:
            cached.clear()
            app,rows=measure_wps(file,slides,height)
        if cached:
            rows.extend(r for r in prior['measurements'] if r['slide'] in cached)
            rows.sort(key=lambda r:(r['slide'],r['shape_id']))
        return slides,dict(schema_version=2,source_sha256=digest,renderer=app,scope=None,
                           measurements=rows,page_signatures=signatures,draft_only=bool(draft_from),reused_pages=sorted(cached),measurement_method='wps',operation='TextFrame2.AutoSize reset and reflow')
    file = src
    if 'paper_opening' in roles:
        n = roles.index('paper_opening')+1
        _,ev=measure(file,{n})
        deck = Presentation(src)
        page = deck.slides[n-1]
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
        file = dst/'opening.pptx'
        deck.save(file)
    dividers={int(n) for n,slide in data['slides'].items() if any(
        item['role']=='divider' and 'group_spacing' in item for item in slide['objects'])}
    if dividers:
        _,ev=measure(file,dividers)
        from evidence_parts import position_dividers
        adjusted=Presentation(file)
        position_dividers(adjusted,data,ev['measurements'])
        file=dst/'aligned.pptx'
        adjusted.save(file)
    slides,ev=measure(file)
    final = dst/'deck.pptx'
    normalize(file,final,slides,ev,None)
    ev['normalized_sha256']=fingerprint(final)
    dump(dst/'geometry.json',ev)
    geometry = verify_geometry(final,ev,wps_executed=True)
    with open_wps(final) as (_,doc):
        doc.SaveAs(str((dst/'deck.pdf').resolve()),32)
    return final, dst/'deck.pdf', geometry


def compact(v):
    from unicodedata import normalize as unicode_normalize
    return re.sub(r'\s+', '', unicode_normalize('NFKC', v))


def table_marker_overlap(root):
    """Only project-native numbered circles entering the edge of a separate native table."""
    tables=[];labels=[]
    for obj in objects(root):
        box=box_pt(obj)
        if not box:continue
        if obj.find('.//a:tbl',NS) is not None:
            tables.append(box)
            continue
        name=obj.find('p:nvSpPr/p:cNvPr',NS)
        geom=obj.find('p:spPr/a:prstGeom',NS)
        if name is None or geom is None or geom.get('prst')!='ellipse':continue
        if not name.get('name','').startswith('dark_label_'):continue
        text=compact(''.join(t.text or '' for t in obj.findall('p:txBody/a:p/a:r/a:t',NS)))
        if not re.fullmatch(r'\d{1,2}',text):continue
        labels.append((name.get('id'),box,text))
    for key,(x,y,w,h),text in labels:
        cx=x+w/2;cy=y+h/2
        for a,b,c,d in tables:
            if not b<=cy<=b+d or a<=cx<=a+c:continue
            overlap=min(x+w,a+c)-max(a,x)
            if overlap>0.8:
                yield dict(kind='number_on_table_edge',shape_id=int(key),number=text,
                           intrusion_pt=round(overlap,2),fix='编号圆压入相邻表格边缘。留出栏间空隙，复核表格、编号和同组正文的左缘。')


def heading_overlap(root,blocks,scale):
    """Only flag a real multiline heading whose next run collides with a separate native line.
    Never reject on frame height alone. Coordinates in the PDF are normalized to 540 pt.
    """
    def plain(v):
        return compact(v).lstrip('Ø•➢')
    native=[]
    for a in objects(root):
        box=box_pt(a)
        if not box or a.find('p:txBody',NS) is None or not 67<=box[1]<184:continue
        text=plain(''.join(x.text or '' for x in a.findall('p:txBody/a:p/a:r/a:t',NS)))
        if text:native.append((box,text))
    candidates=[(box,text) for box,text in native if box[1]<=88 and box[2]>400]
    if len(candidates)!=1:return
    box,title=candidates[0]
    lines=[]
    for b in blocks:
        for row in b.get('lines',[]):
            if abs(row.get('dir',[1,0])[1])>.01:continue
            spans=[a for a in row['spans'] if plain(a['text'])]
            if not spans:continue
            top=spans[0]['bbox'][1]*scale
            if not 62<top<190:continue
            value=plain(''.join(a['text'] for a in spans))
            if value:lines.append((value,spans))
    for start,runs in lines:
        if len(start)==len(title) or not title.startswith(start) or len(start)<4:continue
        if abs(runs[0]['bbox'][1]*scale-box[1])>14:continue
        end=title[len(start):]
        for tail,rest in lines:
            if tail!=end or (rest[0]['origin'][1]-runs[0]['origin'][1])*scale<14:continue
            for text,under in lines:
                if text in (tail,start) or len(text)<3:continue
                if not any(by>box[1]+18 and abs(under[0]['bbox'][1]*scale-by)<=13 and t.startswith(text)
                           for (_,by,_,_),t in native):continue
                for a in rest:
                    for c in under:
                        x,y,r,d=a['bbox'];l,t,u,b=c['bbox']
                        h=min(d,b)-max(y,t);w=min(r,u)-max(x,l)
                        if w*scale<5 or h<.44*min(d-y,b-t):continue
                        if abs(a['origin'][1]-c['origin'][1])>.62*min(a['size'],c['size']):continue
                        return dict(kind='rendered_heading_overlap',ending=tail[:22],next_line=text[:28],
                                    overlap_pt=[round(w*scale,2),round(h*scale,2)],
                                    fix='总述换行后与下一行文字相压。缩短总述，或按两行实排高度下移正文并复核剩余图幅。')



def focus_spans(raw):
    """Retain literal text. Also expose unmistakable count clauses after a decimal.
    Test the original full-width punctuation before NFKC erases that distinction.
    Ambiguous grouped numbers, commas in data and decimal commas stay intact.
    """
    yield compact(raw)
    if '，' not in raw:
        return
    text=re.sub(r'\s+', '', raw)
    breaks=list(re.finditer(r'(?<![\d.,，])\d+\.(?:\d{1,2}|\d{4,})，(?=\d+(?:组|个|人|例|次|项|台|名|种|批|辆|份|套|点|条|对|页|轮|位|座|只|件|家|篇|根|段|类|款|所|场|班|年|日|月))',text))
    if breaks:
        start=0
        for m in breaks:
            yield compact(text[start:m.end()-1])
            start=m.end()
        yield compact(text[start:])


def focus_precision_hint(needle, spans):
    """Explain a mismatch without changing the exact display check or suggesting a new value."""
    key=compact(needle).replace('−','-')
    if not re.fullmatch(r'-?(?:0|[1-9]\d*)(?:\.\d+)?',key):
        return {}
    equal=[]
    for t in spans:
        text=compact(t).replace('−','-')
        if text==key or not re.fullmatch(r'-?(?:0|[1-9]\d*)(?:\.\d+)?',text):continue
        if text.startswith('-')!=key.startswith('-'):continue
        if text.partition('.')[0]==key.partition('.')[0] and text.partition('.')[2].rstrip('0')==key.partition('.')[2].rstrip('0'):
            equal.append(text)
    if not equal:return {}
    return dict(display_candidates=sorted(set(equal)),fix='找到数值相等但小数位不同的独立文字。先核所属类别、单位、原始精度与标签格式。focus 写实排原词，points 仍按工作簿原值。不得据此跳过核查。')


def focus_matches(needle, spans, *, split_runs=True):
    """Do not borrow digits, signs or only the first part of a physical unit."""
    key=compact(needle).replace('−','-')
    if not key:
        return False
    first=r'(?<![0-9.±﹣])(?<!\d,)(?<!\d[eE])(?<!\d[eE]\+)(?:(?<![–-])|(?<=[0-9][–-]))' if key[0].isdigit() else ''
    if re.match(r'[±+–-](?:\d|\.\d)',key):
        first=r'(?<![\d.±–-])(?<!\d[eE])'
    last=r'(?![0-9]|[.,][0-9]|[eE][+\-]?\d)' if key[-1].isdigit() else ''
    # NFKC turns Chinese punctuation into ",". A new dated clause
    # after a decimal is distinct from a grouping comma or decimal mark.
    if re.search(r'\d\.\d+$',key):
        last=r'(?![0-9]|\.[0-9]|,(?!(?:(?:0?[1-9]|1[0-2])月|(?:19|20)\d{2}年|(?:0?[1-9]|[12]\d|3[01])日))\d|[eE][+\-]?\d)'
    pattern=re.compile(first+re.escape(key)+last)
    # Legacy callers supply font runs. Keep units and punctuation together,
    # without synthesizing a larger number from two standalone values.
    if split_runs and len(spans)>1:
        groups=[]
        for value in spans:
            if not value:
                continue
            if not groups or (groups[-1][-1].isdigit() and value[0].isdigit()):
                groups.append(value)
            else:
                groups[-1]+=value
        spans=groups
    # compact() removes spaces in PDF runs. Check the complete unit token rather
    # than banning all adjacent letters (25 °C RT, 5 Hz EEG are legitimate).
    atom=r'(?:[A-Za-zμΩ°]+|%|‰|(?:千|厘|毫|微|纳|皮|兆|公)?(?:米|克|升|秒|伏|安|瓦|焦|牛|帕|赫|度)|分钟|小时|摄氏度|瓦时|安时)'
    power=r'(?:\^?[+\-]?\d+)?'
    unit=re.search(rf'\d(?:{atom}{power}[/∕⁄·⋅∙*×每])*({atom}){power}$',key)
    extended=r'(?:[fpnumcdhkMGTμ]?(?:m|s|g|A|V(?:pp|pk|rms)?|W|Hz|Pa|Ah|Wh|Ω|F|H|J|T|N|K|L|l|mol|rad|S|B|bit|bps)|min|mmHg|mbar|mil|rpm|°[CF])'
    for raw in spans:
        value=raw.replace('−','-')
        for hit in pattern.finditer(value):
            if key[0].isdigit() and re.search(r'[×⋅*]10-$',value[:hit.start()]):
                continue
            if unit:
                tail=compact(value[hit.end():]).replace('−','-')
                # Units with a denominator, product or exponent are different.
                if re.match(r'(?:[/∕⁄·⋅∙*×]|每)(?=[A-Za-zμΩ°元瓦度秒时分千克米升轮件次个台批组日天周月年人小])',tail):
                    continue
                if re.match(rf'(?:{extended})?(?:\^?[+\-]?[123](?![\dA-Za-zμΩ°])|\^[+\-]?\d)',tail):
                    continue
                suffix=re.match(r'[A-Za-zμΩ]+',tail)
                if suffix and re.fullmatch(extended,unit[1]+suffix[0]):
                    continue
                if ((unit[1].endswith(('瓦','安')) and tail.startswith('时')) or
                        (unit[1].endswith('赫') and tail.startswith('兹'))):
                    continue
            return True
    return False


def numeric_segments(node):
    # Explicit line breaks can separate a point estimate from a percentage on the next line.
    # Formatting runs and automatic wraps do not, by themselves, establish a boundary.
    paragraphs=node.findall('p:txBody/a:p',NS)
    if len(paragraphs)!=1 or paragraphs[0].find('a:br',NS) is None:return []
    rows=['']
    for child in paragraphs[0]:
        if child.tag=='{'+NS['a']+'}br':rows.append('')
        elif child.tag=='{'+NS['a']+'}r':
            rows[-1]+=compact(child.findtext('a:t','',NS))
    if not all(rows):return []
    if any(a[-1].isdigit() and b[0].isdigit() for a,b in zip(rows,rows[1:])):
        return rows
    return []


def in_text_frame(box, bounds, text):
    # WPS may hang a single CJK punctuation mark across the right inset.
    # Callers still require reconstruction of the original paragraph.
    x,y,w,h=box
    left,top,right,bottom=bounds
    over=2 if text.strip() in {'、','，','。','；','：','！','？'} and left<x+w else 0
    return x<=(left+right)/2<=x+w+over and y<=(top+bottom)/2<=y+h

def wrapped_body_frames(root, lines, scale, roles, *, xscale=None, split_alerts=None):
    """Recover a wrap only when PDF glyphs reproduce one native body paragraph."""
    for node in objects(root):
        key=str(object_identity(node).get('id'))
        role=roles.get(key)
        if role not in {'body','short_body','independent_condition','group',
                'left_single','left_multiline','subheading','structural_output','result','local_result',
                'pale_long_label','dark_label','pale_label','figure_title','main_column_heading'}:
            if role!='retained_text' or xscale is None:continue
        if xscale is not None:
            xf=node.find('p:spPr/a:xfrm',NS)
            if xf is None or xf.get('rot','0')!='0':continue
        box=box_pt(node)
        paragraphs=node.findall('p:txBody/a:p',NS)
        if not box or len(paragraphs)!=1:
            continue
        raw=compact(''.join(t.text or '' for t in paragraphs[0].findall('a:r/a:t',NS)))
        if not raw:continue
        x,y,w,h=box
        seen=[]
        centres=[]
        for line in lines:
            group=[]
            ys=[]
            for span in line:
                l,t,r,b=span['bbox']
                sx=scale if xscale is None else xscale
                if in_text_frame(box,(l*sx,t*scale,r*sx,b*scale),span['text']):
                    group.append(span['text'])
                    ys.append((t+b)*scale/2)
            if group:
                seen.append(compact(''.join(group)))
                centres.append(sum(ys)/len(ys))
        if len(seen)>1 and ''.join(seen).lstrip('Ø')==raw:
            if split_alerts is not None:
                for j,(left,right) in enumerate(zip(seen,seen[1:])):
                    if centres[j+1]-centres[j]<6:continue
                    if ((re.search(r'\d/$',left) and re.match(r'\d',right))
                            or (left[-1:].isdigit() and re.match(r'/\d',right))):
                        split_alerts.append(dict(shape_id=key,kind='check_split_ratio',
                            line_end=left[-12:],next_start=right[:12],
                            check='同框比值在斜线处换行。核分母和单位，优先在分句处换行或调整列宽。'))
                        break
            yield from numeric_segments(node) or focus_spans(''.join(t.text or '' for t in paragraphs[0].findall('a:r/a:t',NS)))


def source_comparisons(path,spec,base):
    """One view per distinct source page. Do not substitute page one for a missing binding."""
    if path.suffix.lower()!='.pdf':
        with Image.open(path) as src:
            yield '',src.convert('RGB')
        return
    import pymupdf as pdf
    pages=[]
    for image in spec.get('images',[]):
        if (base/image['original']).resolve()!=path.resolve():continue
        page=image.get('crop_source',{}).get('page')
        if page is None:
            match=re.search(r'（PDF 第 (\d+) 页左上宽高比例 ',str(image.get('panel','')))
            if match:page=int(match[1])
        if type(page)!=int:raise ValueError('PDF 原件须用 panel_crop 的 page 绑定来源实体页，或保留原页 PNG')
        if page not in pages:pages.append(page)
    if not pages:raise ValueError('没有登记 PDF 实体页，不能核对原图')
    with pdf.open(path) as doc:
        if doc.needs_pass or not doc.is_pdf:raise ValueError('原件必须是可读 PDF')
        for page in pages:
            if not 1<=page<=len(doc):raise ValueError(f'原件缺少实体第 {page} 页')
            yield f' p.{page}',preview(doc[page-1],1200)


def check_images(file,root,n,spec,base,problems,alerts):
    pictures={int(object_identity(a).get('id')):a for a in root.findall('.//p:pic',NS)}
    seen=set()
    refs=spec.get('originals',[])
    with ZipFile(file) as z:
        part=presentation_slide_parts(z)[n-1]
        for item in spec.get('images',[]):
            ident=item['shape_id']
            loc=dict(slide=n,shape_id=ident)
            if ident not in pictures or ident in seen or item['original'] not in refs:
                problems.append(dict(kind='missing_or_ambiguous_image_binding',**loc))
                continue
            seen.add(ident)
            pic=pictures[ident]
            blob=paper_image(z,part,pic)
            digest=sha256(blob).hexdigest() if blob else None
            original=fingerprint(base/item['original'])
            if digest!=item['embedded_sha256'] or original!=item['original_sha256']:
                problems.append(dict(kind='image_changed_since_plan',**loc))
            if 'crop_source' in item:
                from io import BytesIO
                from research_layout import _materialize
                try:
                    crop=item['crop_source']
                    actual,_,_=_materialize(base/item['original'],crop['bounds'],crop['page'])
                    with Image.open(BytesIO(actual)) as a,Image.open(BytesIO(blob)) as b:
                        if a.size!=b.size or a.convert('RGBA').tobytes()!=b.convert('RGBA').tobytes():
                            raise ValueError('按登记范围重取的像素与入稿图不一致，核来源、页码、比例或渲染器')
                except (ImportError,TypeError,RuntimeError,KeyError,ValueError,OSError) as exc:
                    problems.append(dict(kind='source_crop_mismatch',fix=str(exc),**loc))
            if item.get('panel'):
                alerts.append(dict(kind='check_panel_boundaries',panel=item['panel'],**loc))
            elif original!=digest:
                problems.append(dict(kind='expected_whole_source_image',**loc))
            crop=pic.find('p:blipFill/a:srcRect',NS)
            if crop is not None and any(float(v) for v in crop.attrib.values()):
                problems.append(dict(kind='unexpected_second_crop',**loc))
        for ident in sorted(pictures.keys()-seen):
            alerts.append(dict(slide=n,shape_id=ident,kind='unbound_picture_check_full_source_and_endpoints'))
        if len(pictures)==len(refs)==1 and not seen and Path(refs[0]).suffix.lower()!='.pdf':
            with Image.open(base/refs[0]) as src:
                box=box_pt(next(iter(pictures.values())))
                if box and box[3]>0:
                    ratio=(box[2]/box[3])/(src.width/src.height)
                    if abs(ratio-1)>.02:
                        alerts.append(dict(slide=n,kind='possible_crop_or_distortion',width_height_ratio_change=round(ratio-1,4)))


def preview(page,width):
    import pymupdf as pdf
    k = width/page.rect.width
    pm = page.get_pixmap(matrix=pdf.Matrix(k,k),colorspace=pdf.csRGB,alpha=False)
    return Image.frombytes('RGB',(pm.width,pm.height),pm.samples)


def sheet(rows,path,w=800):
    result=Image.new('RGB',(w*2+12,(round(w*9/16)+32)*len(rows)), '#dce4ec')
    draw=ImageDraw.Draw(result)
    for i,pair in enumerate(rows):
        for j,(label,im) in enumerate(pair):
            im=im.copy()
            h=round(w*9/16)
            im.thumbnail((w,h))
            x,y=j*(w+12),i*(h+32)
            draw.text((x+5,y+4),label,fill='#184D79')
            result.paste(im,(x+(w-im.width)//2,y+23+(h-im.height)//2))
    result.save(path,compress_level=1)


def shared_source_views(specs,slides,base,dst,*,deck=None):
    """Link different slides back to one physical source page. Review only."""
    groups={}
    for n in slides:
        spec=specs.get(str(n),{})
        for pic in spec.get('images',[]):
            crop=pic.get('crop_source') or {}
            page=crop.get('page')
            if not pic.get('original_sha256') or pic.get('original') not in spec.get('originals',[]):continue
            path=base/pic['original']
            if path.suffix.lower()=='.pdf':
                if type(page)!=int or not crop.get('bounds'):continue
                detail=crop['bounds']
            elif (deck and path.suffix.lower() in ('.png','.jpg','.jpeg') and pic.get('embedded_sha256')
                    and pic['original_sha256']!=pic['embedded_sha256']):
                page=None
                detail=pic['embedded_sha256']
            else:continue
            key=pic['original_sha256'],page
            groups.setdefault(key,[]).append((n,pic['shape_id'],path,detail))
    result=[]
    media=None
    for (digest,page),uses in groups.items():
        if len({u[0] for u in uses})<2:continue
        import pymupdf as pdf
        from research_layout import _area
        path=uses[0][2]
        if fingerprint(path)!=digest:raise ValueError('跨页对照前原件已变')
        if page is None:
            from io import BytesIO
            if media is None:
                with ZipFile(deck) as package:
                    media={sha256(package.read(k)).hexdigest():k for k in package.namelist()
                           if k.startswith('ppt/media/')}
            with Image.open(path) as src:
                src.thumbnail((2400,3400))
                full=src.convert('RGB')
            origin='Image'
        else:
            with pdf.open(path) as doc:
                if not 1<=page<=len(doc):raise ValueError('跨页对照缺原页')
                source=doc[page-1]
                full=preview(source,min(2400,max(1,int(3400*source.rect.width/source.rect.height))))
            origin=f'PDF p.{page}'
        for i in range(0,len(uses),3):
            part=uses[i:i+3]
            name=f'shared-source-{len(result)+1:02}.png'
            canvas=Image.new('RGB',(1960,1330),'white')
            ink=ImageDraw.Draw(canvas)
            def place(img,x,y,w,h,label):
                pic=img.copy()
                pic.thumbnail((w,h-30))
                ink.rectangle((x,y,x+w,y+23),fill='#184D79')
                ink.text((x+10,y+5),label,fill='white')
                canvas.paste(pic,(x+(w-pic.width)//2,y+27+(h-30-pic.height)//2))
            place(full,12,12,944,1306,f'{origin}   |   source {digest[:10]}   |   full page')
            height=1306//len(part)
            for j,(n,ident,_,bounds) in enumerate(part):
                if page is None:
                    with ZipFile(deck) as package:
                        data=package.read(media[bounds])
                    with Image.open(BytesIO(data)) as src:
                        crop=src.convert('RGBA')
                        background=Image.new('RGB',crop.size,'white')
                        background.paste(crop,mask=crop.getchannel('A'))
                        crop=background
                else:
                    x,y,w,h=_area(bounds)
                    crop=full.crop((int(x*full.width),int(y*full.height),
                                    min(full.width,int((x+w)*full.width)+1),min(full.height,int((y+h)*full.height)+1)))
                kind='embedded image' if page is None else 'source detail'
                place(crop,970,12+j*height,978,height,f'Slide {n}   |   shape {ident}   |   {kind}')
            canvas.save(dst/name,compress_level=1)
            result.append(dict(file=name,source=digest,page=page,uses=[[n,ident] for n,ident,_,_ in part]))
    return result


def _comparison_rows(spec,path,base,label,source_image,im,n,j,root,size):
    rows=[[(f'original {j}'+label,source_image),(f'page {n}',im)]]
    from research_layout import _context
    pictures={int(object_identity(e).get('id')):e for e in root.findall('./p:cSld/p:spTree/p:pic',NS)}
    sx=im.width*12700/int(size.get('cx'))
    sy=im.height*12700/int(size.get('cy'))
    for part in spec.get('images',[]):
        area=part.get('crop_source')
        if not area or (base/part['original']).resolve()!=path.resolve():continue
        page=area['page']
        if page is not None and label!=f' p.{page}':continue
        try:
            rim=_context(path,area['bounds'],page)
        except (ImportError,TypeError,RuntimeError,ValueError,OSError,KeyError):
            # Unsafe crops are checked separately in check_images(). Do not
            # replace a missing context with an unrelated illustration.
            raise ValueError(f"不能生成形状 {part['shape_id']} 的边界核对图，先核实原图、页号和裁切范围") from None
        ident=part['shape_id']
        row=[(f"shape {ident}   |   source{label}   |   crop inside magenta guide",rim)]
        pos=box_pt(pictures[ident]) if ident in pictures else None
        if pos:
            x,y,w,h=pos
            rect=(max(0,round((x-7)*sx)),max(0,round((y-7)*sy)),
                  min(im.width,round((x+w+7)*sx)),min(im.height,round((y+h+7)*sy)))
            if rect[0]<rect[2] and rect[1]<rect[3]:
                row.append((f'page {n}   |   shape {ident}   |   rendered detail',im.crop(rect)))
        rows.append(row)
    return rows



def visual_review(root,spec,n,spans=(),scale=1):
    """Screen visible layout on the final geometry. A flag requires a reason, not automatic padding."""
    ids={int(object_identity(a).get('id')):a for a in objects(root)}
    roles={v['shape_id']:v['role'] for v in spec['objects'] if v.get('shape_id') in ids}
    rect={k:box_pt(ids[k]) for k in roles if box_pt(ids[k])}
    def select(*names):
        return [k for k in rect if roles[k] in names]
    # Older files and user-supplied effects have no generated shadow commitment.
    for k in spec.get('block_shadows',[]):
        node=ids.get(k)
        effects=node.findall('p:spPr/a:effectLst/a:outerShdw',NS) if node is not None else []
        if (len(effects)!=1 or any(effects[0].get(key)!=val for key,val in
                [('blurRad','40000'),('dist','23000'),('dir','5400000')])
                or effects[0].find("a:srgbClr[@val='000000']/a:alpha[@val='35000']",NS) is None):
            yield dict(slide=n,kind='review_block_shadow',shape_id=k,
                       check='核实块状对象的原生向下外阴影，检查丢失、重复或样式变化。保留指定例外并说明')
    media=select('picture','chart')
    groups=select('group','main_column_heading','subheading')
    rows=select('body','short_body','left_single','left_multiline')
    scene=spec.get('structure','')
    from template_guard import interval
    for obj in spec['objects']:
        spacing=obj.get('group_spacing',{})
        k=obj.get('shape_id')
        if obj['role']!='divider' or not spacing.get('axis') or k not in ids:
            continue
        axis=spacing['axis']
        measured={i:interval(ids[i],axis) if i in ids else None for i in [k,*spacing['before'],*spacing['after']]}
        if all(measured.values()):
            left=measured[k][0]-max(measured[i][1] for i in spacing['before'])
            right=min(measured[i][0] for i in spacing['after'])-measured[k][1]
            if min(left,right)<7.2*12700:
                numbered_after=any(roles.get(i)=='dark_label' and
                    ''.join(t.text or '' for t in ids[i].findall('.//a:t',NS)).strip().isdigit()
                    and abs(measured[i][0]-measured[k][1]-right)<=12700 for i in spacing['after'])
                state='tight_number_divider' if axis=='y' and numbered_after and right<4.5*12700 else 'review_divider_clearance'
                yield dict(slide=n,kind=state,shape=k,gaps_pt=[round(v/12700,2) for v in (left,right)],
                           check='分隔线旁的编辑边界偏紧。量最近字形和编号的实际净距，先调行位再居中')
    if spec.get('targets'):
        for t in spec['targets']:
            yield dict(slide=n,kind='inspect_arrow_tip',picture=t['picture'],title=t['title'],target=t['detail'],
                       check='看箭头尖落点与线段覆盖。不得碰到关键曲线、图例或数字')
    elif media and (scene=='notes' or (scene=='focus' and len(rows)>=2)):
        yield dict(slide=n,kind='verify_figure_mapping',figures=media,notes=groups,
                   check='逐项指向实际轴区间、系列或标签，原图号只放来源。若需要猜测位置，用 locate 加引线或等效定位后重导')
    if len(groups)>=2 and scene in ('rows','notes','locate') and not select('divider','frame'):
        # WPS natural single-line body at 18 pt is just under 40 pt.
        if any(rect[i][3]>50 for i in rows):
            yield dict(slide=n,kind='verify_note_spacing',groups=groups,
                       check='多行解读先试组间分隔，记录同列首行与组间净距，保留足以区分的行带或留白')
    main=[rect[k] for k in rect if roles[k] not in {'header','header_rule','heading','source',
          'summary_label','summary','independent_condition','frame','divider','leader','connector','flow_arrow'}]
    if main:
        # A shared condition beneath a table belongs to the evidence area.
        first_y=min(y for x,y,w,h in main)
        top=max([112]+[rect[k][1]+rect[k][3] for k in select('heading')])
        for k in select('independent_condition'):
            if rect[k][1]+rect[k][3]<=first_y+1:
                top=max(top,rect[k][1]+rect[k][3])
            else:
                main.append(rect[k])
        bottom=min([513]+[rect[k][1] for k in select('summary_label','source')])
        x0=min(x for x,y,w,h in main)
        x1=max(x+w for x,y,w,h in main)
        y0=min(y for x,y,w,h in main)
        y1=max(y+h for x,y,w,h in main)
        if bottom>top and ((y1-y0)<.64*(bottom-top) or x1-x0<.64*892 or
                             max(y0-top,bottom-y1)>.26*(bottom-top)):
            yield dict(slide=n,kind='review_content_extent',
                       margins_pt=[round(v,1) for v in (x0-34,y0-top,926-x1,bottom-y1)],
                       check='左上右下余量。核有效图面、文字行长和证据完整性。优先重新分配图文与间距')
    if scene in ('rows','notes','locate') and len(rows)>=2:
        widths=[]
        for k in rows:
            x,y,w,h=rect[k]
            visible=[]
            for span in spans:
                a,b,c,d=[v*scale for v in span['bbox']]
                if span['text'].strip() and x<=(a+c)/2<=x+w and y<=(b+d)/2<=y+h:
                    visible.extend([a,c])
            if visible and w>0:
                widths.append(round((max(visible)-min(visible))/w,2))
        if len(widths)>=2 and max(widths)<.56:
            yield dict(slide=n,kind='review_short_rows',occupied=widths,
                       check='多行实际文字均只用半栏左右。核查是否漏了条件或反例，或改为左签右文、补对应图表，避免拉宽空框')
    if scene in ('parallel','shared') and len(media)>=2:
        for i,k in enumerate(media):
            for j in media[i+1:]:
                x,y,w,h=rect[k];a,b,c,d=rect[j]
                if (x+w<=a or a+c<=x) and min(y+h,b+d)-max(y,b)>.5*min(h,d) and max(abs(y-b),abs(y+h-b-d))>6:
                    yield dict(slide=n,kind='review_plot_alignment',pair=[k,j],
                               check='核图内坐标区和图下注释基线，说明不等高的依据，不拉伸原图')



def geometry_alerts(root, n):
    items=[]
    for node in objects(root):
        box=box_pt(node)
        if not box or box[1]<67:
            continue
        ident=object_identity(node).get('id')
        if node.tag.endswith('}sp') and not any(t.text for t in node.findall('.//a:t',NS)):
            continue
        if node.tag.split('}')[-1] not in ('pic','graphicFrame','sp'):
            continue
        trans=node.find('p:spPr/a:xfrm',NS)
        if trans is not None and int(trans.get('rot','0')):
            continue
        x,y,w,h=box
        if min(x,y)<-.25 or x+w>960.25 or y+h>540.25:
            yield dict(slide=n,shape=ident,kind='check_edges')
        for key,u,v,a,b in items:
            dx=min(x+w,u+a)-max(x,u)
            dy=min(y+h,v+b)-max(y,v)
            if dx>1 and dy>1:
                yield dict(slide=n,pair=[key,ident],kind='check_overlap',pt=[round(dx,1),round(dy,1)])
        items.append((ident,x,y,w,h))


# NFKC turns ℃ into °C. Require a unit boundary to avoid ordinary English words.
UNIT_START = re.compile(
    r'(?:[%‰°]|层|个百分点|百分点|分钟|小时|毫秒|秒|张|次|例|根|组|倍|万张|轮|件|台|套|块|名|个|幅|条|片|段|帧|周|个月|毫升|微米|纳米|毫米|千克|毫克|(?:[fpnumμkMGTc]?)(?:mol|cd|[kM]?Wh|Ah|Hz|Pa|Ω|m|s|g|A|V|W|J|F|L|l|K|N|C|H|eV|B|h|min)'
    r'(?![a-zA-Z]))'
)


def split_number_unit(a,b):
    if not a or not b:
        return False
    if a[-1].isdigit() and UNIT_START.match(b):
        return True
    unit='个百分点'
    return any(a.endswith(unit[:i]) and a[:-i][-1:].isdigit() and b.startswith(unit[i:])
               for i in range(1,len(unit)))


def chart_label_alerts(root,n,spans,scale):
    """Flag a visible orphan decimal in a chart. Keep original numbers intact."""
    for node in objects(root):
        if node.find('.//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart') is None:continue
        pos=box_pt(node)
        if not pos:continue
        x,y,w,h=pos
        for span in spans:
            a,b,c,d=[v*scale for v in span['bbox']]
            if not (x<=(a+c)/2<=x+w and y<=(b+d)/2<=y+h):continue
            if re.fullmatch(r'[−+\-]?\d+[.][%‰]?',compact(span['text'])):
                yield dict(slide=n,shape_id=object_identity(node).get('id'),kind='review_chart_decimal',
                           label=span['text'],check='数字后的小数点可能悬空。核对整数、小数位格式和百分比倍率。保留原值，改标签格式后重导。')
                break


def text_alerts(root,n,spans,scale,declared=None):
    """Flag short final lines and split values, only for identifiable native text boxes."""
    for node in objects(root):
        if declared is not None and object_identity(node).get('id') not in declared:
            continue
        if node.find('p:txBody/a:bodyPr/a:spAutoFit',NS) is None:
            continue
        box=box_pt(node)
        if not box or declared is None and box[1]<67:
            continue
        x,y,w,h=box
        expected=compact(''.join(t.text or '' for t in node.findall('p:txBody/a:p/a:r/a:t',NS)))
        if not expected:
            continue
        lines={}
        for s in spans:
            u,v,a,b=[q*scale for q in s['bbox']]
            if x<=(u+a)/2<=x+w and y<=(v+b)/2<=y+h:
                key=round(s['origin'][1]*scale)
                lines.setdefault(key,[]).append((u,s['text']))
        parts=[compact(''.join(t for _,t in sorted(row))) for _,row in sorted(lines.items())]
        parts=[v for v in parts if v]
        # Superscripts/subscripts shift the baseline without adding a line.
        if (len(parts)>1 and max(lines)-min(lines)>12 and
                object_identity(node).get('name','').startswith('left_single_')):
            yield dict(slide=n,shape_id=object_identity(node).get('id'),kind='check_wrapped_left_single')
        if len(parts)<2 or expected not in ''.join(parts):
            continue
        tail=parts[-1]
        loc=dict(slide=n,shape_id=object_identity(node).get('id'))
        for a,b in zip(parts,parts[1:]):
            if split_number_unit(a,b):
                yield dict(**loc,kind='check_split_number_unit',line_end=a[-10:],next_start=b[:10])
                break
        else:
            if len(tail)<=3 and len(parts[-2])>=7 and expected.endswith(tail):
                yield dict(**loc,kind='check_short_last_line',last=tail)


def custom_table_regions(root,spec,n,spans,scale,alerts):
    """Use the actual row/column boundaries for supported native tables."""
    from final_review import table_rows
    refs=spec.get('source_refs')
    if not isinstance(refs,list) or not any(isinstance(r,dict) and
            ('csv_cell' in r or 'csv_rate' in r) for r in refs):return
    for node in objects(root):
        table=node.find('a:graphic/a:graphicData/a:tbl',NS)
        if table is None:continue
        box=box_pt(node)
        ident=object_identity(node).get('id')
        widths=[int(c.get('w','0'))/12700 for c in table.findall('a:tblGrid/a:gridCol',NS)]
        heights=[int(r.get('h','0'))/12700 for r in table.findall('a:tr',NS)]
        values=table_rows(node)
        if (not spans or not box or not widths or not heights or
                any(len(r)!=len(widths) for r in values) or min(widths+heights)<=0 or
                any(a in c.attrib for c in table.findall('.//a:tc',NS)
                    for a in ('hMerge','vMerge','rowSpan','gridSpan'))):
            alerts.append(dict(slide=n,shape=ident,kind='review_source_render',
                     check='表格含合并、变换或无法提取位置。按原生表与实际 PDF 逐格比对位置、文字和单位。'))
            continue
        regions=[]
        y=box[1]
        for i,(row,h) in enumerate(zip(values,heights),1):
            x=box[0]
            for j,(v,w) in enumerate(zip(row,widths),1):
                if v:regions.append(dict(label=f'table {ident} row {i} col {j}',text=v,box=[x,y,w,h]))
                x+=w
            y+=h
        yield from region_issues(dict(regions=regions),n,spans,scale)


def region_glyphs(page):
    """A PDF span can cross a cell boundary. Preserve each glyph's origin, color and bounds."""
    return [dict(text=char['c'],bbox=char['bbox'],color=s['color'])
            for block in page.get_text('rawdict',flags=0)['blocks']
            for line in block.get('lines',[]) for s in line.get('spans',[])
            for char in s.get('chars',[]) if char['c'].strip()]


def _cell_style(runs):
    return [(glyph,run['color'].upper(),run['bold']) for run in runs for glyph in compact(run['text'])]


def _cell_emphasis(root,regions,n):
    """Preserve the particular number emphasized, even when the cell value is unchanged."""
    tables={object_identity(node).get('id'):node.find('.//a:tbl',NS) for node in objects(root)}
    for entry in regions:
        if 'cell_runs' not in entry:continue
        try:
            lookup=re.fullmatch(r'table (\d+) row (\d+) col (\d+)',entry['label'])
            ident,i,j=lookup.groups()
            row=tables[ident].findall('a:tr',NS)[int(i)-1]
            cell=row.findall('a:tc',NS)[int(j)-1]
            parts=[]
            for run in cell.findall('a:txBody/a:p/a:r',NS):
                text=run.findtext('a:t','',NS)
                if not text.strip():continue
                style=run.find('a:rPr',NS)
                parts.append(dict(text=text,color=style.find('a:solidFill/a:srgbClr',NS).get('val'),
                                  bold=style.get('b','0') in ('1','true')))
            if _cell_style(parts)==_cell_style(entry['cell_runs']):continue
        except (ValueError,AttributeError,IndexError,KeyError,TypeError):
            pass
        yield dict(slide=n,kind='table_emphasis_changed',region=entry['label'],
                   fix='核对单元格内实际着色及加粗的读数，整格标红可能误示其他指标。')


def region_issues(spec,n,spans,scale):
    """Compare simple native cells and paired readings at their assigned positions."""
    for entry in spec.get('regions',[]):
        x,y,w,h=entry['box']
        found=[]
        for span in spans:
            u,v,a,b=[q*scale for q in span['bbox']]
            if x<=(u+a)/2<x+w and y<=(v+b)/2<y+h and compact(span['text']):
                found.append(span)
        value=compact(''.join(s['text'] for s in found))
        loc=dict(slide=n,region=entry['label'],expected=entry['text'])
        if value!=compact(entry['text']):
            yield dict(**loc,kind='check_rendered_region',observed=value)
        elif entry.get('color') and any(s['color']!=int(entry['color'],16) for s in found):
            yield dict(**loc,kind='check_rendered_emphasis',expected_rgb=entry['color'])
        elif 'cell_runs' in entry:
            expected=[(c,int(col,16)) for c,col,_ in _cell_style(entry['cell_runs'])]
            observed=[(c,s['color']) for s in found for c in compact(s['text'])]
            if observed!=expected:
                yield dict(**loc,kind='check_rendered_emphasis',expected_runs=entry['cell_runs'])


def reference_inputs(path,approved=False):
    """A comparison aid conveys no approval. Validate the closed pair on opt-in."""
    path=Path(path).resolve()
    reference=read(path)
    if (not isinstance(reference,dict) or reference.get('mode') not in ('portable','research','paper','sample')
            or reference.get('review_version') not in (2,3) or reference.get('status')!='REVIEW_REQUIRED'
            or not isinstance(reference.get('inspection'),dict) or not reference['inspection']
            or not reference.get('pptx') or (reference.get('geometry') or {}).get('draft_only')):
        raise ValueError('须用非中间稿的兼容原生报告，待复核报告只可作普通参考')
    paths={'reference':path}
    if approved:
        from close_review import close,require_layout
        folder=path.parent
        if path.name!='review.json' or reference.get('reader_review')!=2 or reference.get('review_version')!=3:
            raise ValueError('认可基线需要现行终审的 review.json')
        pair=reference.get('reviewed_files',{})
        pptx=Path(pair.get('pptx',folder/'deck.pptx'))
        pdf=Path(pair.get('pdf',folder/'deck.pdf'))
        paths.update(reference_pptx=pptx,reference_pdf=pdf,
                     reference_closure=folder/'closure.json',reference_decisions=folder/'decisions.json')
        checked=close(folder,pptx,pdf,verify=True)
        if checked['status']!='REVIEW_RECORDED':
            raise ValueError('认可基线须有完整原生结案')
        require_layout(reference,read(paths['reference_decisions']))
    return reference,paths


def task_spec(path):
    """Explicit user constraints, separate from the scientific evidence outline."""
    from run import scene_titles
    t=read(path)
    def need(ok,msg):
        if not ok:raise ValueError('任务文件：'+msg)
    def pos(n):return type(n)==int and n>0
    def text(s):return isinstance(s,str) and bool(s.strip())
    need(isinstance(t,dict),'需要 JSON 对象')
    counts={'total','visible','body'}
    keyset={'scene','purpose','mode','min','max','exact','seconds','budget','notes','goals','template','independent_reader'}
    if 'independent_reader' in t:need(type(t['independent_reader']) is bool,'independent_reader 需为布尔值')
    need(not set(t)-keyset,'未识别字段 '+str(sorted(set(t)-keyset)))
    need(text(t.get('scene')) and t['scene'] in scene_titles() and text(t.get('purpose')),'写明主任务 scene 和听众要解决的 purpose')
    if 'mode' in t:need(t['mode'] in ('paper','research','sample','custom','portable'),'mode 与终审路径一致')
    for key in ('min','max','exact'):
        if key not in t:continue
        limit=t[key]
        need(isinstance(limit,dict) and limit and set(limit)<=counts and all(pos(v) for v in limit.values()),'页数按 total、visible、body 区分，值为正整数')
    low=0
    for axis in ('body','visible','total'):
        n=t.get('exact',{}).get(axis)
        low=max(low,t.get('min',{}).get(axis,0),n or 0)
        need(low<=min(t.get('max',{}).get(axis,low),n or low),'正文、放映页和文件总页数冲突')
    if 'seconds' in t:need(pos(t['seconds']) and 'budget' in t,'限时按秒填写，并给出逐页计划 budget')
    if 'budget' in t:
        need(isinstance(t['budget'],list) and t['budget'] and all(type(v)==int and v>=0 for v in t['budget']) and sum(t['budget'])>0,'budget 按放映顺序列出各页非负整数秒数')
    if 'notes' in t:
        n=t['notes']
        need(n in ('body','visible') or (isinstance(n,list) and n and all(pos(i) for i in n)),'notes 用 body、visible 或实体页号列表')
    goals=t.get('goals',[])
    need(isinstance(goals,list),'goals 用数组')
    for g in goals:
        need(isinstance(g,dict) and set(g)<={'page','criterion','quote'} and pos(g.get('page')) and text(g.get('criterion'))
            and ('quote' not in g or text(g['quote'])),'每项给出 page、criterion，可附一行内的 quote')
    if 'template' in t:
        k=t['template']
        need(isinstance(k,dict) and set(k)=={'file','map','sha256'} and text(k.get('file')),'模板需 file、map、sha256')
        need(isinstance(k['map'],dict) and k['map'] and all(re.fullmatch('[1-9][0-9]*',i) and pos(j) for i,j in k['map'].items()),'map 为新稿实体页号到模板示例页号')
        f=path.parent/k['file']
        need(f.is_file() and fingerprint(f)==k['sha256'],'原件缺失或指纹已改变，核对指定模板版本')
    return t


def divider_alerts(root,page,n,width,height):
    '''Compare native auto dividers with actual PDF words, including wrapped lines.'''
    words=None
    for node in objects(root):
        ident=object_identity(node)
        if ident is None or ident.get('name')!='auto_divider_'+str(ident.get('id')):
            continue
        box=box_pt(node)
        if not box:
            continue
        x,y,w,h=box
        if (w==0)==(h==0):
            continue
        if words is None:
            words=page.get_text('words')
        vertical=w==0
        line=node.find('p:spPr/a:ln',NS)
        half=int(line.get('w',12700))/25400 if line is not None else .5
        candidates=[]
        for l,t,r,b,text,*_ in words:
            l,r=l*width/page.rect.width,r*width/page.rect.width
            t,b=t*height/page.rect.height,b*height/page.rect.height
            if vertical:
                if b<=y or t>=y+h:continue
                gap=max(l-x,x-r)-half
            else:
                if r<=x or l>=x+w:continue
                gap=max(t-y,y-b)-half
            if gap<4:
                candidates.append((gap,text))
        if candidates:
            gap,text=min(candidates)
            yield dict(kind='review_divider_clearance',slide=n,shape=int(ident.get('id')),
                       gap_pt=round(gap,2),text=text[:48],
                       check='按渲染实页核对分隔线与两侧字形。负值为文字边界相交，若压字或偏向一侧，调整组距或重算中线后重验。')


def task_quote(quote,lines):
    from review_story import label_key
    q=label_key(quote)
    if not q:
        return False
    # Match whole numeric tokens. Require an explicit range or expression
    # when a preceding dash could be a minus sign. Preserve Chinese context.
    numeric=re.match(r'[±+\-–﹣]?(?:\d|\.\d)',q)
    left=r'(?<![\d.±\-–﹣])(?<!\d,)(?<!\d[eE])(?<!\d[eE]\+)' if numeric else ''
    right=r'(?!\d|[.,]\d|[eE][+\-]?\d)' if q[-1].isdigit() else ''
    pattern=re.compile(left+re.escape(q)+right)
    return any(pattern.search(label_key(line)) for line in lines)


def apply_task(path,file,pdf_path,report,count):
    from pptx import Presentation
    from template_guard import template_differences
    import pymupdf
    t=task_spec(path)
    problems=report['blocks']
    alerts=report['review']
    visible=report['visible_pages']
    body=report['body_pages']
    actual=dict(total=count,visible=len(visible),body=len(body))
    result=dict(scene=t['scene'],purpose=t['purpose'],counts=actual,scope='按登记的要求核对。时长为计划，实讲及评分要人工判断。')
    if 'mode' in t and t['mode']!=report['mode']:
        problems.append(dict(kind='task_mode',want=t['mode'],actual=report['mode']))
    for rule,op in [('min',int.__ge__),('max',int.__le__),('exact',int.__eq__)]:
        for key,n in t.get(rule,{}).items():
            if not op(actual[key],n):problems.append(dict(kind='task_count',basis=key,rule=rule,want=n,actual=actual[key]))
    if 'budget' in t:
        span=sum(t['budget'])
        result.update(planned_seconds=span,limit_seconds=t.get('seconds'),budget=t['budget'])
        if len(t['budget'])!=len(visible) or span>t.get('seconds',span):
            problems.append(dict(kind='task_timing',planned=span,limit=t.get('seconds'),entries=len(t['budget']),visible=len(visible)))
    if 'notes' in t:
        target=t['notes']
        targets=body if target=='body' else visible if target=='visible' else target
        slides=Presentation(file).slides
        if not targets:problems.append(dict(kind='task_notes_no_pages'))
        for n in targets:
            slide=slides[n-1] if n<=count else None
            frame=slide.notes_slide.notes_text_frame if slide is not None and slide.has_notes_slide else None
            if frame is None or not frame.text.strip():problems.append(dict(kind='task_notes_missing',slide=n))
    if 'template' in t:
        k=t['template']
        problems.extend(template_differences(path.parent/k['file'],file,k['map']))
        result['template_map']=k['map']
        result['unmapped_pages']=sorted(set(range(1,count+1))-set(map(int,k['map'])))
        alerts.append(dict(kind='review_template_objects',check='逐页核固定图文、背景、页码和占位符。另核未映射页 '+str(result['unmapped_pages'])+' 的版式和来源。'))
    alerts.append(dict(kind='review_task',check='核对任务原话、听众与交付范围，记录能支持判断的实页。任务目标为“'+t['purpose']+'”'))
    with pymupdf.open(pdf_path) as doc:
        for g in t.get('goals',[]):
            n=g['page']
            if n not in visible or visible.index(n)>=len(doc):
                problems.append(dict(kind='task_not_visible',slide=n,criterion=g['criterion']))
                continue
            if 'quote' in g and not task_quote(g['quote'],doc[visible.index(n)].get_text().splitlines()):
                problems.append(dict(kind='task_missing_quote',slide=n,criterion=g['criterion'],quote=g['quote']))
            alerts.append(dict(kind='review_criterion',slide=n,check='指出本页用什么证据回答“'+g['criterion']+'”这一要求。'))
    report['task']=result
    if t.get('independent_reader'):report['independent_reader']=True


def legend_checks(slide,n):
    """Flag a conflicting manual key only when geometry and another key support the mapping."""
    from collections import defaultdict
    from strict_delivery import CHART_NS
    labels=defaultdict(set)
    swatches=[]
    words=[]
    for shape in slide.shapes:
        if shape.has_chart:
            root=ET.fromstring(shape.chart.part.blob)
            for series in root.findall('.//c:ser',CHART_NS):
                color=series.find('c:spPr/a:solidFill/a:srgbClr',{**CHART_NS,'a':NS['a']})
                names=series.findall('c:tx//c:v',CHART_NS)
                if color is not None and len(names)==1 and names[0].text:
                    labels[color.get('val','').upper()].add(names[0].text)
        elif shape.has_text_frame:
            box=box_pt(shape._element)
            if not box:continue
            x,y,w,h=box
            if shape.text.strip():
                words.append((shape.shape_id,shape.text.strip(),x,y+h/2))
            elif 4<=w<=35 and 4<=h<=25:
                fill=shape._element.find('p:spPr/a:solidFill/a:srgbClr',NS)
                if fill is not None:
                    swatches.append((fill.get('val','').upper(),x+w,y+h/2))
    seen=[]
    for color,right,mid in swatches:
        if len(labels.get(color,()))!=1:continue
        nearby=[v for v in words if -1<=v[2]-right<=12 and abs(v[3]-mid)<=6]
        if len(nearby)!=1:continue
        sid,text,_,_=nearby[0]
        seen.append((sid,text,next(iter(labels[color])),mid,color))
    for sid,text,name,mid,color in seen:
        if compact(text)==compact(name):continue
        if any(other!=color and abs(y-mid)<=6 and compact(t)==compact(s) for _,t,s,y,other in seen):
            yield dict(slide=n,kind='review_legend_series',shape=sid,rgb=color,label=text,series=name,
                       check='手工图例与同色原生系列名不一致。对照工作簿和原始结果，确认简称、组别及参照组，误标须修正后重验。')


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


def audit(file,pdf_path,mode,dst,contract=None,plan=None,geometry=None,story=None,*,reference=None,scope=None,geometry_file=None,reference_path=None,approved=False,scope_path=None,task=None,edit_test=False):
    import pymupdf
    from final_review import collect,form,readout
    problems,alerts,missing=[],[],[]
    rendered={}
    result=None
    extra={}
    if reference_path:
        reference,extra=reference_inputs(reference_path,approved)
    elif approved:
        raise ValueError('认可基线需要原始报告路径')
    elif reference is not None:
        # Keep direct Python callers compatible while pinning the actual snapshot.
        path=dst/'reference-input.json'
        dump(path,reference)
        reference,extra=reference_inputs(path)
    if scope_path:
        scope=read(scope_path)
        if not scope:
            raise ValueError('局改范围不能为空')
        extra['scope']=scope_path
    elif scope:
        extra['scope']=dst/'scope-input.json'
        dump(extra['scope'],scope)
    bound={k:dict(path=str(v.resolve()),sha256=fingerprint(v)) for k,v in extra.items()}
    if any(key in extra and read(extra[key])!=data for key,data in (('reference',reference),('scope',scope))):
        raise ValueError('参考报告或范围文件在读取时发生变化')
    scope=scope or {}
    if scope and (mode!='custom' or not isinstance(scope,dict)):
        raise ValueError('局改仅用于 custom 实页辅助')
    if reference and (mode=='custom' or reference.get('review_version') not in (2,3) or not reference.get('inspection')):
        raise ValueError('仅原生稿支持报告对照')
    if geometry_file:
        from textbox_geometry import verify
        if read(geometry_file).get('scope') is not None:
            problems.append('geometry_scope_mismatch')
        geometry=verify(file,geometry_file)
    report=dict(mode=mode,pptx=fingerprint(file),pdf=fingerprint(pdf_path),blocks=problems,
                pending=missing,review=alerts,visual_and_scientific_review='MANUAL',geometry=geometry)
    report['reviewed_files']=dict(pptx=str(file.resolve()),pdf=str(pdf_path.resolve()))
    if reference:
        report['reference_kind']='verified_closure' if approved else 'comparison_only'
        report['reference_pptx']=reference['pptx']
    report['scope']='PDF text and image review aids only' if mode=='custom' else 'New preset blue work file; verify all rendered pages and sources separately'
    report['editable_behavior']='NOT_TESTED'
    portable=mode=='portable'
    if portable:
        report['scope']='Portable native file, without protected school artwork. Review evidence and rendered pages.'
    with ZipFile(file) as z:
        roots=[ET.fromstring(z.read(p)) for p in presentation_slide_parts(z)]
        size=ET.fromstring(z.read('ppt/presentation.xml')).find('p:sldSz',NS)
        aspect=int(size.get('cx'))/int(size.get('cy'))
    count=len(roots)
    if not count:
        raise ValueError('Empty slide list')
    roles=['body']*count
    if mode!='custom':
        if mode in ('paper','research'):
            if count < (4 if mode=='paper' else 3):
                problems.append('insufficient_pages')
            roles[0],roles[-1]='cover','closing'
            if mode=='paper' and count>2:
                roles[1]='paper_opening'
                expected=set(PROFILE['paper_opening']['native_objects'].values())
                if {object_identity(a).get('name') for a in objects(roots[1])}!=expected:
                    problems.append('missing_native_paper_opening')
            if {object_identity(a).get('name') for a in objects(roots[-1])}!=set(RULE['closing']['objects']):
                problems.append('missing_native_closing')
            if not set(RULE['cover']['fields'])<={object_identity(a).get('name') for a in objects(roots[0])}:
                problems.append('missing_native_cover')
        if not contract or not contract.exists():
            problems.append('missing_object_contract')
        else:
            data=read(contract)
            validate_schema(data,count)
            if portable!=(data.get('template',{}).get('family')=='portable'):
                raise ValueError('Template mismatch: --mode portable requires Deck(portable=True) and vice versa')
            if portable and data.get('mode')=='full':
                roles[0]='cover'
            if (not portable and data.get('mode')!=('sample' if mode=='sample' else 'full')) or data.get('schema_version')!=2:
                problems.append('wrong_contract_mode_or_version')
            if mode=='paper' and data.get('scenario')!='single_paper':
                problems.append('wrong_scenario')
            if mode=='research' and data.get('scenario')=='single_paper':
                problems.append('wrong_scenario')
            strict=check(str(file),delivery=True,contract=str(contract),strict=True)
            dump(dst/'strict.json',strict)
            report['strict_file_passed']=strict['passed']
            report['contract']=fingerprint(contract)
            for issue in strict['issues']:
                if issue.get('kind')=='strict_unfilled_required_field' and issue.get('role') in ['date','presenter']:
                    missing.append(issue)
                else:
                    problems.append(issue)
            for i,role in enumerate(roles):
                page=data['slides'][str(i+1)]
                actual=page['page_role']
                if actual!=role and not (role=='body' and actual=='section'):
                    problems.append(dict(slide=i+1,expected=role,actual=actual))
                if actual=='body' and not page.get('page_purpose') and not page.get('backup_purpose'):
                    problems.append(dict(slide=i+1,kind='missing_page_purpose'))
                roles[i]=actual
            alerts.extend(strict.get('manual_review_items',[]))
            alerts.extend(strict.get('delivery_review_items',[]))
            for row in strict.get('evidence_review',[]):
                if row.get('review'):
                    alerts.append(dict(slide=row['slide'],kind='claim_review',items=row['review']))
        if not geometry:
            missing.append('geometry_not_measured_in_this_run')
        elif geometry.get('geometry_consistency')!='PASS':
            problems.append('geometry_unresolved')
    specs=read(plan) if plan and plan.exists() else {}
    if specs:
        report['plan']=fingerprint(plan)
    shown=[i for i,r in enumerate(roots,1) if r.get('show') not in ('0','false')]
    specs=page_map(specs,mode,shown,count,scope)
    if not shown:
        problems.append('no_visible_pages')
    report['visible_pages']=shown
    report['body_pages']=[n for n in shown if roles[n-1]=='body']
    review=[]
    with pymupdf.open(pdf_path) as pdf:
        if len(shown)!=len(pdf):
            problems.append('pdf_page_count_or_hidden_order_mismatch')
        if specs.keys()-{str(n) for n in shown}:
            problems.append('plan_points_outside_visible_pages')
        interval_deck=None
        for n,page in zip(shown,pdf):
            root=roots[n-1]
            if abs(page.rect.width/page.rect.height/aspect-1)>.005:
                problems.append(dict(slide=n,kind='pdf_aspect_mismatch'))
            im=preview(page,1440)
            im.save(dst/f'{n:02}.png',compress_level=1)
            rendered[str(n)]=[line.strip() for line in page.get_text().splitlines() if line.strip()]
            if scope and str(n) not in scope:
                review.append((str(n),im.resize((560,round(560*im.height/im.width)))))
                continue
            review.append((str(n),im.resize((560,round(560*im.height/im.width)))))
            if roles[n-1]!='body':
                if portable and contract and contract.exists():
                    spans=[compact(t['text']) for b in page.get_text('dict',flags=0)['blocks']
                           for line in b.get('lines',[]) for t in line['spans']]
                    for item in data['slides'][str(n)]['objects']:
                        if compact(item.get('text','')) not in ''.join(spans):
                            problems.append(dict(slide=n,kind='portable_cover_text_not_rendered',role=item['role']))
                continue
            spec=specs.get(str(n),{})
            if not scope:
                alerts.extend(divider_alerts(root,page,n,int(size.get('cx'))/12700,int(size.get('cy'))/12700))
            if mode=='custom' and fixed_page(spec) and (
                    root.find('.//a:tbl',NS) is not None or any(node.tag.endswith('}chart') for node in root.iter())):
                # Validate the data-bearing page without changing the supplied plan.
                spec=dict(spec,role='body')
            if mode=='custom' and spec.get('role') in ('cover','section','opening','closing'):
                roles[n-1]=spec['role']
                report['body_pages'].remove(n)
            if mode=='custom':
                problems.extend(check_template_colors(root,spec,n))
            if spec.get('picture_columns'):
                if interval_deck is None:
                    from pptx import Presentation
                    interval_deck=Presentation(file)
                from research_layout import verify_columns
                problems.extend(dict(slide=n,kind='picture_column_mismatch',fix=error)
                                for error in verify_columns(interval_deck.slides[n-1],spec))
            if spec.get('zoom_pairs'):
                if interval_deck is None:
                    from pptx import Presentation
                    interval_deck=Presentation(file)
                from research_layout import verify_zoom
                problems.extend(dict(slide=n,kind='zoom_pair_mismatch',fix=error)
                                for error in verify_zoom(interval_deck.slides[n-1],spec))
            if spec.get('threshold_plots'):
                if interval_deck is None:
                    from pptx import Presentation
                    interval_deck=Presentation(file)
                problems.extend(check_thresholds(interval_deck.slides[n-1],spec['threshold_plots'],n))
            if spec.get('interval_plots'):
                if interval_deck is None:
                    from pptx import Presentation
                    interval_deck=Presentation(file)
                problems.extend(check_intervals(interval_deck.slides[n-1],spec['interval_plots'],n))
            focus=plan_fields(spec,n,problems,custom=mode=='custom')
            if mode=='custom' and not focus:
                alerts.append(dict(slide=n,kind='manual_page_match',check='未设可抽字锚点，核对本页画面、顺序和原稿对象'))
            text_blocks=page.get_text('dict',flags=0)['blocks']
            spans=[s for b in text_blocks for l in b.get('lines',[]) for s in l['spans']]
            blue=mode!='custom'
            rendered_scale=int(size.get('cy'))/12700/page.rect.height
            if not scope:
                alerts.extend(chart_label_alerts(root,n,spans,rendered_scale))
                if abs(rendered_scale-1)<.002 and root.find('.//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart') is not None:
                    from visual_review import label_gaps
                    if interval_deck is None:
                        from pptx import Presentation
                        interval_deck=Presentation(file)
                    from visual_review import xy_label_review
                    for hit in xy_label_review(page,interval_deck.slides[n-1]):
                        (problems if hit['kind']=='overlap_xy_value' else alerts).append(dict(slide=n,**hit))
                    for item in label_gaps(page,interval_deck.slides[n-1]):
                        alerts.append(dict(slide=n,shape_id=item['shape'],kind='review_chart_values',check=item['message']))
            if not blue and not scope and isinstance(spec.get('theme_roles'),dict):
                roles_for_text={i for i,kind in spec['theme_roles'].items()
                    if kind in ('body','short_body','independent_condition','group','figure_title','left_single','left_multiline','local_result','subheading','heading')}
                alerts.extend(text_alerts(root,n,spans,rendered_scale,roles_for_text))
            partial=[item for item in spec.get('regions',[]) if 'cell_runs' in item]
            if partial:
                problems.extend(_cell_emphasis(root,partial,n))
                if not blue:
                    problems.extend(region_issues(dict(regions=partial),n,region_glyphs(page),int(size.get('cy'))/12700/page.rect.height))
            if not blue:
                problems.extend(custom_table_regions(root,spec,n,region_glyphs(page),int(size.get('cy'))/12700/page.rect.height,alerts))
                if spec.get('category_grids'):
                    from evidence_parts import check_category_grids
                    matrix_nodes={int(object_identity(o).get('id')):o for o in objects(root)}
                    problems.extend(check_category_grids(matrix_nodes,None,spec['category_grids'],n))
            if blue and contract and contract.exists():
                header=next(i for i in data['slides'][str(n)]['objects'] if i['role']=='header')
                obj=next((a for a in objects(root) if (str(header.get('shape_id'))==str(object_identity(a).get('id'))
                    or (header.get('name') and header['name']==object_identity(a).get('name')))),None)
                title=compact(''.join(t.text or '' for t in obj.findall('.//a:t',NS))) if obj is not None else ''
                if not title or title not in ''.join(compact(t['text']) for t in spans if t['bbox'][1]*540/page.rect.height<65):
                    problems.append(dict(slide=n,kind='header_not_rendered'))
            omit_lead=blue and data['slides'][str(n)].get('omit_heading') is True
            if omit_lead:
                report.setdefault('header_only_pages',[]).append(n)
            top=65 if omit_lead else 115
            if blue:
                problems.extend(dict(slide=n,**q) for q in table_marker_overlap(root))
            if blue and not omit_lead:
                collision=heading_overlap(root,text_blocks,540/page.rect.height)
                if collision:problems.append(dict(slide=n,**collision))
                for a in objects(root):
                    box=box_pt(a)
                    if box and 68<=box[1]<=88 and a.find('p:txBody',NS) is not None:
                        top=max(top,box[1]+box[3]-2)
            body=[]
            body_lines=[]
            for block in text_blocks:
                for line in block.get('lines',[]):
                    runs=[t for t in line['spans'] if not blue or top<=t['bbox'][1]*540/page.rect.height<510]
                    if runs and (not blue or max(t['size'] for t in runs)*540/page.rect.height>=13.5):
                        body.extend(focus_spans(''.join(t['text'] for t in runs)))
                        body_lines.append(runs)
            if blue and any(not focus_matches(v,body,split_runs=False) for v in focus):
                by_role={str(o.get('shape_id')):o['role'] for o in data['slides'][str(n)]['objects']}
                body.extend(wrapped_body_frames(root,body_lines,540/page.rect.height,by_role))
            elif not blue and not scope and isinstance(spec.get('native_roles'),dict):
                # Only reconstruct a single registered body paragraph. The
                # original glyphs must be present inside the native frame.
                splits=[]
                body.extend(wrapped_body_frames(root,body_lines,rendered_scale,spec['native_roles'],
                            xscale=int(size.get('cx'))/12700/page.rect.width,split_alerts=splits))
                alerts.extend(dict(slide=n,**item) for item in splits)
            for needle in focus:
                if not focus_matches(needle,body,split_runs=False):
                    problems.append(dict(slide=n,kind='verify_focus_in_render',text=needle,**focus_precision_hint(needle,body)))
            if blue:
                if spec.get('regions'):
                    problems.extend(region_issues(spec,n,region_glyphs(page),540/page.rect.height))
                info=dict(review=[],lead='') if omit_lead else inspect(root,PROFILE)
                if info['review']:
                    alerts.append(dict(slide=n,lead=info['review']))
                if info['lead'] and compact(info['lead']) not in ''.join(compact(s['text']) for s in spans):
                    problems.append(dict(slide=n,kind='lead_not_in_pdf_check_order_or_glyphs'))
                by_id={str(o.get('shape_id')):o['role'] for o in data['slides'][str(n)]['objects']}
                relation=data['slides'][str(n)].get('structure','')
                from hierarchy import flow_crossings,flow_checks
                native_roles={int(k):v for k,v in by_id.items() if k.isdigit()}
                node_map={int(object_identity(o).get('id')):o for o in objects(root)}
                problems.extend(flow_checks(node_map,native_roles,spec,n))
                if relation=='flow' or spec.get('flow_paths') or 'leader' in native_roles.values():
                    problems.extend(flow_crossings(root,page,n,native_roles))
                for candidate in visual_review(root,dict(data['slides'][str(n)],block_shadows=spec.get('block_shadows',[])),n,spans,540/page.rect.height):
                    (problems if candidate['kind']=='tight_number_divider' else alerts).append(candidate)
                if isinstance(relation,str) and relation.startswith('open:'):
                    alerts.append(dict(slide=n,kind='verify_open_reading',reason=relation[5:]))
                for alert in geometry_alerts(root,n):
                    pair=alert.get('pair',[])
                    if 'summary_label' in {by_id.get(str(i)) for i in pair} and alert['pt'][1]>4:
                        problems.append(dict(alert,kind='summary_obscures_content'))
                    else:
                        alerts.append(alert)
                alerts.extend(text_alerts(root,n,spans,540/page.rect.height))
            originals=spec.get('originals',[])
            if root.findall('.//p:pic',NS) or spec.get('images'):
                check_images(file,root,n,spec,plan.parent if plan else file.parent,problems,alerts)
            if root.findall('.//p:pic',NS) and not originals:
                alerts.append(dict(slide=n,kind='compare_pictures_to_full_sources'))
            for j,ref in enumerate(originals,1):
                path=plan.parent/ref
                try:
                    for index,(label,source_image) in enumerate(source_comparisons(path,spec,plan.parent)):
                        suffix='' if not index else '-'+str(index+1)
                        rows=_comparison_rows(spec,path,plan.parent,label,source_image,im,n,j,root,size)
                        sheet(rows,
                              dst/f'compare-{n:02}-{j}{suffix}.png',1100)
                except (OSError,ValueError,RuntimeError,ImportError,TypeError,KeyError) as exc:
                    problems.append(dict(kind='cannot_compare_source',slide=n,source=str(path),fix=str(exc)))
                report.setdefault('originals',[]).append([n,j,fingerprint(path)])
    if mode!='custom' and contract and contract.exists():
        run=[]
        def repetition(pages):
            if len(pages)>=3:
                alerts.append(dict(slides=list(pages),kind='review_repeated_reading',
                    check='连看这段，说明哪些同口径对象需要固定对照。若读法已换，调整构图，避免把流程、定位或配对值都排成清单'))
        for n in report['body_pages']:
            spec=data['slides'][str(n)]
            value=spec.get('structure','')
            if not isinstance(value,str):
                value=''
            kind=value.split(':',1)[0]
            if run and (kind!=prev or n!=run[-1]+1):
                repetition(run)
                run=[]
            if kind in ('notes','rows','open','parallel','shared','locate','focus'):
                run.append(n)
            prev=kind
        repetition(run)
    for i in range(0,len(review),10):
        chunk=review[i:i+10]
        sheet([chunk[k:k+2] for k in range(0,len(chunk),2)],dst/f'overview-{1+i//10}.png',560)
    if mode!='custom' and not story:
        missing.append('missing_source_story')
    report['status']='BLOCKED' if problems else 'INCOMPLETE' if missing else 'REVIEW_REQUIRED'
    content={'status':'MANUAL_ONLY' if mode=='custom' else 'NOT_CHECKED',
             'next':'核原文与全部实页，检查论证、图注和编辑行为。'}
    if mode=='custom' and story and not scope:
        report['custom_roles']={str(n):specs.get(str(n),{}).get('native_roles',{}) for n in report['body_pages']}
        report['scope']='自带模板。按登记原生对象、实际画幅及渲染回查提纲。母版与原件仍须对照。'
    if mode!='custom' or (story and not scope):
        if problems:
            content.update(status='BLOCKED',next='先修复文件或导出错误。')
        elif story:
            from review_story import evaluate
            try:
                result=evaluate(read(story),dst,report=report,pptx=file,pdf=pdf_path)
                result['story_sha256']=fingerprint(story)
                dump(dst/'story.json',result)
                content.update({k:result[k] for k in ('status','story_sha256','unmatched','unmapped_pages','scale_issues','layout_review')})
                if result['status']=='REWORK':
                    content['next']='回查 story.json 的缺项、跨页拆分、未覆盖页及同尺度图。'
                    if result['unmatched']:
                        ambiguous=[(r['item'],r['nearest']) for r in result['evidence']
                                   if not r['matched'] and any(a.get('kind')=='cells' and a.get('objects_with_labels',0)>1
                                                             for a in r.get('binding_issues',[]))]
                        if ambiguous:
                            content['table_hint']=dict(item_page=ambiguous[:6],
                                fix='同页多表行列同名。若确为两张并排原生表，每表一条 evidence，给 cells 配 table_side，按实页指定 left/right 或 top/bottom。核表题、单位和数值。')
                    if mode=='custom' and result['unmatched']:
                        missing=[{'item':r['item'],'nearest':r['nearest'],'missing':r['missing'][:4]}
                                 for r in result['evidence'] if r.get('missing') and not r.get('matched')]
                        if missing:
                            content['missing_text']=missing[:4]
                            content['next']='按 nearest 核正文原词、单位和同框归属。实页有字时先查换行是否越出原框，核 fit_template_notes 返回稿，勿删提纲证据。详见 story.json。'
            except (OSError,ValueError) as err:
                content.update(status='REWORK',next=str(err))
        else:
            content['next']='尚未核来源提纲。交付前用 --story 或 review_story.py 对照，逐页核实。'
    report['content_review']=content
    if content['status']=='REWORK':
        report['status']='BLOCKED'
    report['full_native']=mode in ('paper','research') or (mode=='portable' and data.get('mode')=='full')
    report['structures']={str(n):data['slides'][str(n)].get('structure') for n in report['body_pages']} if mode!='custom' and contract and contract.exists() else {}
    speaker_notes={}
    from pptx import Presentation
    for n,slide in enumerate(Presentation(file).slides,1):
        if n not in shown or (scope and str(n) not in scope):continue
        alerts.extend(legend_checks(slide,n))
        if slide.has_notes_slide:
            frame=slide.notes_slide.notes_text_frame
            if frame is not None:
                speaker_notes[n]=frame.text.splitlines()
    collect(report,roots,data['slides'] if mode!='custom' and contract and contract.exists() else {},
            specs,roles,rendered,read(story) if result else None,result,reference,scope,speaker_notes)
    if mode!='custom':
        report['visual_pass']=1
        from final_review import unit_prompt
        for n in report['body_pages']:
            message=unit_prompt(report['inspection'].get(str(n),{}))
            if message:
                alerts.append(dict(kind='review_missing_units',slide=n,check=message))
        from final_review import repeated_panels
        for rows in repeated_panels(report):
            if not rows[0][2]:
                alerts.append(dict(kind='review_commentary_run',slides=[n for n,_,_ in rows],
                    check='多页主图旁反复堆叠多段说明，段首加粗和镜像未改变读法。按问题重组并重验。固定对读走图文复用检查，普通回复不能结案。'))
        report['reader_test']=1
        # Preserve original renders. Cover only registered narrative text, so the
        # audience has to find the evidence without being primed by the answer.
        for n in report['body_pages']:
            page=report['inspection'].get(str(n))
            if not page or not (dst/f'{n:02}.png').is_file():
                continue
            with Image.open(dst/f'{n:02}.png') as full:
                mask=full.convert('RGB')
            draw=ImageDraw.Draw(mask)
            # Template titles may inherit all their geometry from a layout.
            draw.rectangle((0,0,mask.width,round(65*mask.height/540)-1),fill='white')
            for obj in page['objects']:
                if obj['role'] in ('header','heading','source','summary_label') and obj.get('box'):
                    x,y,w,h=obj['box']
                    if w>0 and h>0:
                        draw.rectangle((x*mask.width/960,y*mask.height/540,
                                        (x+w)*mask.width/960,(y+h)*mask.height/540),fill='white')
            mask.thumbnail((960,540))
            mask.save(dst/f'body-{n:02}.png')
    if edit_test:
        try:
            report['edit_roundtrip']=edit_roundtrip(file,report['review_pages'])
        except (ValueError,KeyError,TypeError,AttributeError,OSError,IndexError) as exc:
            problems.append(dict(kind='edit_roundtrip_failed',fix=str(exc)))
    if task:
        apply_task(task,file,pdf_path,report,count)
    if problems:
        report['status']='BLOCKED'
        if any(isinstance(x,dict) and x.get('kind')=='missing_planned_visual' for x in problems):
            content.update(status='REWORK',next='按 blocks 所列证据和实体页恢复指定关系，重导后复验')
    from review_story import source_audit,check_conclusions,source_alerts
    report['review_version']=3
    try:
        report['source_audit'],sources=source_audit(report,story,plan,specs,result)
        bound.update(sources)
        if not report.get('revision_scope'):
            from review_story import reconcile_checked_cells
            reconcile_checked_cells(alerts,report['source_audit'],result)
            alerts.extend(source_alerts(report,speaker_notes))
            disputed=check_conclusions(report,report['source_audit']['refs'])
            if disputed:
                problems.extend(disputed)
                report['status']='BLOCKED'
    except (ValueError,OSError,TypeError) as exc:
        report['source_audit']=dict(refs=[],claims={})
        problems.append(dict(kind='source_reference_invalid',fix=str(exc)))
        report['status']='BLOCKED'
    report['reader_review']=2
    report['grounded_review']=1
    report['page_review']='integrated'
    if (report['status']=='INCOMPLETE' and mode!='custom' and missing and
            all(isinstance(m,dict) and m.get('kind')=='strict_unfilled_required_field'
                and m.get('role') in ('presenter','date') and m.get('slide')==1 for m in missing)):
        report['status']='COVER_PENDING_REVIEW_REQUIRED'
    report['next_step']={'COVER_PENDING_REVIEW_REQUIRED':'仅封面待填。完成全部内容和视觉复盘后按工作稿结案。',
                         'BLOCKED':'查 blocks 和 content_review，按对象返工，重导重验',
                         'INCOMPLETE':'补 pending 并重验，保留待验范围',
                          'REVIEW_REQUIRED':'退出 3，待人工复核。看 read-through.txt 与实页，核原件并填 decisions.json。正式制作从原工作记录执行 run.py flow deliver。单独运行终审只供诊断。'}[report['status']]
    if geometry and geometry.get('draft_only'):
        report['next_step']='仅中间复查。最终对原始制作稿取消 --draft-from，全量重验。'
    from final_review import questions,reader_files
    if report.get('custom_roles') and result and not scope:
        # Arbitrary templates may use a sidebar or a vertical title. The full
        # rendered page is safer than assuming a blue-header mask.
        import shutil
        report['reader_test']=1
        report['reader_image_scope']='whole_custom_page'
        for n in report['body_pages']:
            shutil.copyfile(dst/f'{n:02}.png',dst/f'body-{n:02}.png')
    if report.get('independent_reader') and not questions(report) and report['status'] in ('REVIEW_REQUIRED','COVER_PENDING_REVIEW_REQUIRED'):
        # Custom layouts have no reliable mask geometry. Use whole pages and
        # do not invent author answers or assume the generic page coordinates.
        import shutil
        for key,row in report['inspection'].items():
            if int(key) in report['body_pages']:
                row['reader_prompt']='本页能支持什么判断？请指出可见依据及限制。'
                if mode=='custom':shutil.copyfile(dst/f'{int(key):02}.png',dst/f'body-{int(key):02}.png')
        if not questions(report):
            problems.append(dict(kind='reader_missing_body',fix='独立初读需要至少一页可见正文'))
            report.update(status='BLOCKED',next_step='请确认正文角色和复核范围')
    if (report.get('visual_pass') or report.get('independent_reader') or report.get('custom_roles')) and questions(report) and report['status'] in ('REVIEW_REQUIRED','COVER_PENDING_REVIEW_REQUIRED'):
        report['first_look']=True
        report['next_step']='先执行 reader/任务.txt，保留原始回答。发现误读先返工。'+report['next_step']
        print(report['next_step'])
    for alert in alerts:
        if alert.get('kind') in ('review_missing_units','review_commentary_run'):
            print(alert.get('slide',alert.get('slides')),alert['check'])
    if plan and not problems and report.get('originals'):
        shared=shared_source_views(specs,[int(k) for k in report['inspection']],plan.parent,dst,deck=file)
        if shared:report['shared_sources']=shared
    (dst/'read-through.txt').write_text(readout(report),encoding='utf8')
    report['artifacts']={f.name:fingerprint(f) for f in dst.iterdir()
                         if f.suffix=='.png' or f.name in ('strict.json','story.json','geometry.json','read-through.txt')}
    report['inputs']={k:dict(path=str(v.resolve()),sha256=fingerprint(v)) for k,v in (
        ('plan',plan),('contract',contract if mode!='custom' else None),('story',story),('geometry',geometry_file),('task',task))
        if v and v.is_file()}
    if report.get('first_look'):
        report['artifacts'].update(reader_files(report,dst))
    report['inputs'].update(bound)
    if task and 'template_map' in report['task']:
        meta=read(task)['template']
        report['inputs']['task_template']=dict(path=str((task.parent/meta['file']).resolve()),sha256=meta['sha256'])
    for n,j,digest in report.get('originals',[]):
        report['inputs'][f'image-{n}-{j}']=dict(path=str((plan.parent/specs[str(n)]['originals'][j-1]).resolve()),sha256=digest)
    dump(dst/'review.json',report)
    dump(dst/'decisions.json',dict(form(report),report=fingerprint(dst/'review.json')))
    print(json.dumps(dict(status=report['status'],next_step=report['next_step'],content=content,blocks=len(problems),pending=missing,
                          review=len(alerts),first=problems[:4],review_examples=alerts[:3]),ensure_ascii=False))
    return 1 if problems or content['status']=='REWORK' else 2 if report['status']=='INCOMPLETE' else 3


if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pptx',type=Path)
    ap.add_argument('out',type=Path)
    ap.add_argument('--mode',choices=['portable','paper','research','sample','custom'],required=True)
    choice=ap.add_mutually_exclusive_group(required=True)
    choice.add_argument('--wps',action='store_true')
    choice.add_argument('--pdf',type=Path)
    ap.add_argument('--draft-from',type=Path,help='Previous full WPS check folder. Intermediate check only, cannot close.')
    ap.add_argument('--edit-test',action='store_true',help='Edit and reopen visible text, cells and notes in memory')
    ap.add_argument('--preflight',action='store_true',help='Only inspect inputs before WPS, no export')
    refs=ap.add_mutually_exclusive_group()
    refs.add_argument('--reference',type=Path,help='Native review.json for comparison only')
    refs.add_argument('--approved-reference',type=Path,help='User-approved baseline with verifiable closure and file pair')
    ap.add_argument('--geometry',type=Path,help='Previously measured evidence for this exact PPTX with --pdf')
    ap.add_argument('--scope',type=Path,help='Custom revision only: JSON physical page numbers to objects and authorized changes')
    ap.add_argument('--contract',type=Path)
    ap.add_argument('--plan',type=Path)
    ap.add_argument('--require-task',action='store_true',help='Fail if the explicit or same-name task file is missing')
    ap.add_argument('--task',type=Path,help='User requirements, default <stem>.task.json when present')
    ap.add_argument('--story',type=Path,help='Independent source outline, default: <stem>.story.json')
    args=ap.parse_args()
    src=args.pptx
    dst=args.out
    if not src.is_file():ap.error('找不到演示文稿 '+str(src))
    from zipfile import BadZipFile
    try:
        with ZipFile(src) as package:
            ET.fromstring(package.read('ppt/presentation.xml'))
            presentation_slide_parts(package)
    except (OSError,BadZipFile,KeyError,ValueError,ET.ParseError,RuntimeError) as error:
        ap.error(f'无效或损坏的 PPTX {src}，请检查文件格式和可读性。{error}')
    contract=args.contract or src.with_suffix('.json')
    plan=args.plan or src.with_suffix('.plan.json')
    if args.wps and args.mode=='custom':
        ap.error('自带模板请用 --pdf 指向从本稿实际导出的 PDF。已有制作记录可用 run.py flow review 工作记录 新目录 --wps 自动导出。')
    task=args.task or src.with_suffix('.task.json')
    if args.require_task and not task.is_file():
        ap.error('本轮需要任务文件。请用 --task 指向原约定，或提供同名 .task.json')
    if args.task or task.exists():
        try:
            spec=task_spec(task)
            if spec.get('mode',args.mode)!=args.mode:ap.error('任务约定的 mode 与本次终审路径不一致')
        except (OSError,ValueError,TypeError) as exc:ap.error(str(exc))
    else:task=None
    story=args.story or src.with_suffix('.story.json')
    if args.story and (not story.is_file() or args.scope):
        ap.error('请指定已保存的完整提纲。明确局改的辅助复核不用 --story')
    if not story.is_file() or (args.mode=='custom' and not args.story):
        story=None
    for path in (src,plan,args.pdf,contract if args.mode!='custom' else None):
        if path and not path.is_file():
            ap.error('File not found: '+str(path))
    if args.mode!='custom':
        try:
            data=read(contract)
            if not isinstance(data,dict):raise ValueError('须为对象')
        except (ValueError,OSError) as exc:
            ap.error(f'请核对合同 {contract} 是否是同名的有效 JSON。{exc}')
        with ZipFile(src) as z:
            try:
                slide_parts=presentation_slide_parts(z)
                validate_schema(data,len(slide_parts))
                visible_body=[i for i,name in enumerate(slide_parts,1) if data['slides'][str(i)]['page_role']=='body'
                              and ET.fromstring(z.read(name)).get('show') not in ('false','0')]
            except ValueError as exc:
                ap.error(str(exc))
        expected=('portable' if data.get('template',{}).get('family')=='portable' else
                  'sample' if data['mode']=='sample' else 'paper' if data.get('scenario')=='single_paper' else 'research')
        if data['mode']=='revision' or expected!=args.mode:
            ap.error('Revisions use the scoped workflow. For new decks, the contract expects --mode '+expected)
    ref_path=args.reference or args.approved_reference
    try:
        scope=read(args.scope) if args.scope else None
        if ref_path:
            reference_inputs(ref_path,bool(args.approved_reference))
    except (ValueError,OSError,TypeError,KeyError,AttributeError) as exc:
        ap.error('参考报告或局改范围无效：'+str(exc))
    if args.scope and (not scope or args.mode!='custom' or not isinstance(scope,dict)):
        ap.error('--scope requires a nonempty custom revision map')
    if ref_path and args.mode=='custom':
        ap.error('Use a manual same-width comparison for custom templates')
    if args.geometry and (args.wps or args.mode=='custom'):
        ap.error('--geometry is for a native --pdf export')
    if (args.draft_from or args.preflight) and not args.wps:
        ap.error('Draft reuse and preflight require --wps mode')
    if args.wps:
        if not story and len(visible_body)>1:
            ap.error('多页正文先保存 .story.json 或使用 --story 指定原提纲，勿在成稿后倒填')
        try:
            issues=before_wps(data,plan,src)
        except (ValueError,OSError,KeyError,TypeError,AttributeError) as exc:
            ap.error(f'未启动 WPS。请核对页纲 {plan}、原件和输入文件格式。{exc}')
        if story:
            from review_story import require_story
            try:
                outline=read(story)
                require_story(outline,multiple=len(visible_body)>1)
                for warning in table_fact_warnings(src,visible_body,outline):
                    print(warning)
            except ValueError as err:
                ap.error(str(err))
        if issues:
            ap.error('未启动 WPS。请核对本轮页纲和原图，修正后重新生成。'+json.dumps(issues[:8],ensure_ascii=False))
    if args.preflight:
        if args.edit_test:ap.error('--edit-test 请用于正式验收，不能与 --preflight 同用')
        print('仅检查输入，尚未测量、渲染或验收')
        raise SystemExit(0)
    try:dst.mkdir(parents=True,exist_ok=False)
    except FileExistsError:ap.error(f'已有输出 {dst} 已保留，请给本次复核另取新目录名。')
    except OSError as exc:ap.error(f'无法新建输出 {dst}，请核对写入权限与空间。{exc}')
    from time import perf_counter
    start=perf_counter()
    if args.wps:
        try:src,pdf,geometry=calibrate(src,dst,contract,args.draft_from)
        except (ValueError,RuntimeError,ImportError,OSError) as exc:
            ap.error(f'WPS 实测或导出未完成，保留本次记录 {dst}。{exc} 修正原因后用新目录重试。已有同版 PDF 可用 --pdf 复核，未实测的项目另记。')
        if args.draft_from:
            geometry['draft_only']=True
            geometry['reused_pages']=read(dst/'geometry.json')['reused_pages']
            print('中间复查，禁止交付。复用框高页码',geometry['reused_pages'])
    else:
        pdf,geometry=args.pdf,None
    exported=perf_counter()
    try:
        status=audit(src,pdf,args.mode,dst,contract,plan,geometry,story,reference_path=ref_path,approved=bool(args.approved_reference),scope_path=args.scope,geometry_file=args.geometry,task=task,edit_test=args.edit_test)
    except (ValueError,OSError,ImportError,RuntimeError,KeyError,BadZipFile) as exc:
        ap.error(f'复核未完成，本次记录保留在 {dst}。{exc} 核实同一版演示稿、PDF 和对应参数后换新目录复核。')
    dump(dst/'timing.json',dict(wps_seconds=round(exported-start,3) if args.wps else None,
         checks_seconds=round(perf_counter()-exported,3),draft_only=bool(args.draft_from)))
    raise SystemExit(status)
