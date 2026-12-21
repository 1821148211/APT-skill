"""Review the real export against its source-first evidence and physical objects."""
import argparse
from decimal import Decimal, InvalidOperation
import math
import re
from pathlib import Path
import json
from collections import Counter
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import pymupdf
from finish_blue import read, in_text_frame, compact, focus_matches, focus_spans, fingerprint, presentation_slide_parts, NS
from strict_delivery import box_pt, CHART_NS
from template_guard import objects, object_identity


def nonempty(v):
    return isinstance(v,str) and bool(v.strip())


def alternatives(anchor):
    return anchor if isinstance(anchor,list) else [anchor]


def label_key(text):
    # Fold width and whitespace without flattening exponents or subscripts.
    return ''.join(chr(ord(c)-0xFEE0) if '！'<=c<='～' else c
                   for c in text.replace('−','-') if not c.isspace())


def check_arithmetic(item):
    import re
    from decimal import ROUND_HALF_UP, localcontext
    checks=item.get('checks',[])
    cells=item.get('cells',[])
    if not isinstance(checks,list):
        raise ValueError('checks must be a list')
    def number(text):
        text=text.strip().replace('−','-')
        if not re.fullmatch(r'[+-]?[0-9]{1,16}(?:[.][0-9]{1,12})?%?',text):
            raise ValueError('Expected a decimal display value')
        return Decimal(text.rstrip('%')),text.endswith('%')
    for c in checks:
        if not isinstance(c,dict) or set(c)!={'op','inputs','conditions','result','places'}:
            raise ValueError('Invalid checks fields')
        args,conditions,p=c['inputs'],c['conditions'],c['places']
        if not isinstance(args,list) or len(args)!=2 or not isinstance(conditions,list) or type(p)!=int or not 0<=p<=12:
            raise ValueError('Invalid inputs, conditions or precision')
        ids=args+[c['result']]+conditions
        if any(type(i)!=int or not 1<=i<=len(cells) for i in ids) or len(set(ids))!=len(ids):
            raise ValueError('Expected distinct 1-based cells')
        rows=[cells[i-1] for i in ids]
        if len({r[0] for r in rows})!=1:
            raise ValueError('Mixed conditions across rows')
        (a,u),(b,v),(out,w)=map(number,[r[2] for r in rows[:3]])
        with localcontext() as ctx:
            ctx.prec=100
            if c['op']=='pp' and u and v and not w and '百分点' in rows[2][1]:
                value=a-b
            elif c['op']=='relative' and u==v and w and b:
                value=(a-b)*100/b
            else:
                raise ValueError('Check operation, units or zero denominator')
            expected=value.quantize(Decimal(1).scaleb(-p),rounding=ROUND_HALF_UP)
            if expected!=out or out.as_tuple().exponent!=-p:
                raise ValueError(f'Expected {expected} at {rows[2][:2]}')


def validate_arrangement(item):
    panels=item.get('figures',[])
    if 'figure_axis' in item and (item['figure_axis'] not in ('x','y') or len(panels)<2
            or len({p['sha256'] for p in panels})!=len(panels)):
        raise ValueError('图序应按 x 或 y 指定，至少两张可区分的图')
    if 'figure_rows' not in item:return
    rows=item['figure_rows']
    if (item.get('figure_axis')!='y' or not isinstance(rows,list) or len(rows)!=len(panels)
            or any(not isinstance(row,list) or not row or not all(nonempty(v) for v in row) for row in rows)
            or len({len(row) for row in rows})!=1):
        raise ValueError('图旁读数按图自上而下逐行登记，每行从左到右填同样列数的完整字符串')

def shape_positions(shapes):
    """Use rendered object coordinates rather than creation order."""
    from hashlib import sha256
    pics=[];texts=[]
    for sh in shapes:
        x,y=(sh.left+sh.width/2)/12700,(sh.top+sh.height/2)/12700
        if sh.shape_type==13:
            pics.append((sha256(sh.image.blob).hexdigest(),x,y,sh.height/12700))
        elif sh.has_text_frame and sh.text.strip():
            texts.append((label_key(sh.text),x,y))
    return pics,texts

def placement_error(item,positions):
    axis=item.get('figure_axis')
    if not axis:return ''
    pics,texts=positions
    actual=[]
    for panel in item['figures']:
        hits=[p for p in pics if p[0]==panel['sha256']]
        if len(hits)!=1:return '指定图在本页缺失或重复'
        actual.append(hits[0])
    k=1 if axis=='x' else 2
    if any(a[k]>=b[k] for a,b in zip(actual,actual[1:])):return '图序错误，核对'+('左右' if axis=='x' else '上下')+'归属'
    for j,(row,(_,cx,cy,h)) in enumerate(zip(item.get('figure_rows',[]),actual),1):
        # Standalone right-hand readouts. Do not borrow a value from another row.
        wanted=list(map(label_key,row))
        found=[t for x,t in sorted((x,t) for t,x,y in texts if x>cx and abs(y-cy)<h/2 and t in wanted)]
        if found!=wanted:return f'第 {j} 行图旁读数缺失、换行错配或列序不符，预期 {row}'
    return ''

def require_story(data, *, multiple=False):
    if not isinstance(data,dict) or not all(nonempty(data.get(k)) for k in ('question','answer')):
        raise ValueError('请填写听众问题 question 和证据支持的回答 answer')
    items=data.get('evidence')
    if not isinstance(items,list) or not items:
        raise ValueError('请在选择版式前填写 evidence 证据列表')
    for i,item in enumerate(items,1):
        if not isinstance(item,dict) or not all(nonempty(item.get(k)) for k in ('source','point','link')):
            raise ValueError(f'证据 {i} 请填写 source、point 和 link，分别说明来源、判断和下一步推论')
        if not isinstance(item.get('keep'),list) or not item['keep'] or not all(
                alternatives(k) and all(nonempty(v) for v in alternatives(k)) for k in item['keep']):
            raise ValueError(f'证据 {i} 请在 keep 写正文可见短语，等价表达可用嵌套列表')
        if not isinstance(item.get('need',[]),list) or any(k not in ('picture','chart','table') for k in item.get('need',[])):
            raise ValueError(f'证据 {i} 的 need 仅接受 picture、chart、table，按需选择，无需对象时省略')
        facts=item.get('facts',[])
        if not isinstance(facts,list) or any(not nonempty(f) or not compact(f) for f in facts):
            raise ValueError(f'Item {i}: facts must be a list of visible phrases')
        from final_review import validate_visual
        validate_visual(item.get('visual',{}))
        panels=item.get('figures',[])
        if not isinstance(panels,list) or any(not isinstance(v,dict) or
                not isinstance(v.get('pixels'),list) or len(v['pixels'])!=2 or
                not all(type(z)==int and z>0 for z in v['pixels']) or
                not isinstance(v.get('sha256'),str) or len(v['sha256'])!=64 or
                not set(v['sha256'])<=set('0123456789abcdef') for v in panels):
            raise ValueError(f'Item {i}: 用 bind_figures 登记实际图幅和文件指纹')
        validate_arrangement(item)
        for key in ('cells','points'):
            triples=item.get(key,[])
            if not isinstance(triples,list):
                raise ValueError(f'Item {i}: {key} must be a list of triples')
            seen=set()
            for triple in triples:
                if not isinstance(triple,list) or len(triple)!=3 or not all(nonempty(v) for v in triple[:2]):
                    raise ValueError(f'Item {i}: give two labels and an expected value for {key}')
                val=triple[2]
                if (key=='cells' and not nonempty(val)) or (key=='points' and
                        (type(val) not in (int,float) or (isinstance(val,float) and not math.isfinite(val)))):
                    raise ValueError(f'Item {i}: cells require display text, points require a finite raw number')
                pair=tuple(map(label_key,triple[:2]))
                if pair in seen:
                    raise ValueError(f'Item {i}: duplicate {key} labels {pair}')
                seen.add(pair)
        if 'records' in item:
            from evidence_parts import bound_kind
            bound_kind(item['records'])
        if 'units' in item:
            from evidence_parts import UNIT_TYPES
            u=item['units']
            if not isinstance(u,dict) or not u or any(k not in UNIT_TYPES or type(v)!=int or v<1 for k,v in u.items()):
                raise ValueError(f'Item {i}: units 使用原生部件名和正整数')
        if 'ask' in item:
            if not nonempty(item['ask']) or not any(item.get(key) for key in ('facts','cells','points')):
                raise ValueError(f'Item {i}: ask 须有对应正文 facts、表格 cells 或图表 points，不能仅靠关键词')
            if not compact(item['ask']) or compact(item['ask'])==compact(item['point']):
                raise ValueError(f'Item {i}: ask 应是能从实页检验的具体追问，勿复制 point')
        if 'sample_basis' in item or 'sample_stat' in item:
            from visual_data import sample_points
            pts=sample_points(item.get('sample_basis'),item.get('sample_stat'))
            if not item.get('scale_group') or pts!=item.get('points'):
                raise ValueError('复核同组统计的原值、类别、计算式与样本量')
        check_arithmetic(item)
        if 'chart_side' in item and (not item.get('points') or item['chart_side'] not in ('left','right','top','bottom')):
            raise ValueError(f'证据 {i} chart_side 需 points 和双图方位 left、right、top 或 bottom')
        if 'table_side' in item and (not item.get('cells') or item['table_side'] not in ('left','right','top','bottom')):
            raise ValueError(f'证据 {i} table_side 需 cells 和双表方位 left、right、top 或 bottom')
        if 'scale_group' in item and (not nonempty(item['scale_group']) or not item.get('points')):
            raise ValueError(f'Item {i}: scale_group requires a group name and points')
    if multiple:
        require_question(items)
    return items


def require_question(items):
    if not any('ask' in item for item in items):
        raise ValueError('多页正文缺关键追问。在决定结论的 evidence 中写 ask 并绑定 facts、cells 或 points。见 evidence_review.md 关键追问')


def cached_values(node):
    """Read a complete flat cache. A missing point must never shift the next one."""
    count=int(node.find('c:ptCount',CHART_NS).get('val'))
    pts=node.findall('c:pt',CHART_NS)
    if count!=len(pts) or not count:
        raise ValueError('incomplete point cache')
    values=[None]*count
    for pt in pts:
        i=int(pt.get('idx'))
        v=pt.findtext('c:v',namespaces=CHART_NS)
        if not 0<=i<count or values[i] is not None or not nonempty(v):
            raise ValueError('missing or duplicate point')
        values[i]=v
    return values


def chart_entries(chart):
    root=ET.fromstring(chart.part.blob)
    plots=root.findall('c:chart/c:plotArea/*[c:ser]',CHART_NS)
    if len(plots)!=1:
        raise ValueError('expected one category plot')
    keys=None
    entries=[]
    for series in plots[0].findall('c:ser',CHART_NS):
        name=series.findtext('c:tx/c:v',namespaces=CHART_NS)
        if name is None:
            name,=cached_values(series.find('c:tx/c:strRef/c:strCache',CHART_NS))
        if series.find('c:xVal',CHART_NS) is not None:
            def coordinates(axis):
                cache=series.find('c:'+axis+'Val/c:numRef/c:numCache',CHART_NS)
                count=int(cache.find('c:ptCount',CHART_NS).get('val'))
                vals={}
                for pt in cache.findall('c:pt',CHART_NS):
                    idx=int(pt.get('idx'))
                    value=Decimal(pt.findtext('c:v',namespaces=CHART_NS) or 'NaN')
                    if idx in vals or idx<0 or idx>=count or not value.is_finite():
                        raise ValueError('invalid coordinate cache')
                    vals[idx]=value
                return count,vals
            nx,x=coordinates('x')
            ny,y=coordinates('y')
            if not nonempty(name) or nx!=ny or not y or not set(y)<=set(x):
                raise ValueError('inconsistent numeric axes')
            # Index alignment preserves a hole. Repeated x stays ambiguous for binding.
            for i,v in y.items():
                key=format(x[i],'f')
                if '.' in key:key=key.rstrip('0').rstrip('.')
                entries.append((name,'0' if key=='-0' else key,str(v)))
            continue
        labels=cached_values(series.find('c:cat/c:strRef/c:strCache',CHART_NS))
        values=cached_values(series.find('c:val/c:numRef/c:numCache',CHART_NS))
        if not nonempty(name) or len(labels)!=len(values) or (keys is not None and keys!=labels):
            raise ValueError('inconsistent category axes')
        keys=labels
        for category,v in zip(labels,values):
            if not Decimal(v).is_finite():
                raise ValueError('non-finite chart value')
            entries.append((name,category,v))
    return entries


def read_bindings(shapes,ids):
    """Only accept simple independent tables and flat cached category plots."""
    out={'cells':[],'points':[]}
    for shape in shapes:
        if shape.shape_id not in ids:
            continue
        if shape.has_table:
            if any(c.is_merge_origin or c.is_spanned for c in shape.table.iter_cells()):
                continue
            rows=[[c.text for c in row.cells] for row in shape.table.rows]
            entries=[(row[0],header,value) for row in rows[1:]
                     for header,value in zip(rows[0][1:],row[1:])]
            kind='cells'
        elif shape.has_chart:
            try:
                entries=chart_entries(shape.chart)
            except (AttributeError,KeyError,ValueError,TypeError,InvalidOperation,ET.ParseError):
                continue
            kind='points'
        else:
            continue
        index={}
        for left,top,value in entries:
            index.setdefault((label_key(left),label_key(top)),[]).append(value)
        out[kind].append((shape.shape_id,index))
    return out


def table_bounds(shapes):
    """Only two flat, unrotated native tables can form a directional pair."""
    tables=[s for s in shapes if s.has_table]
    if len(tables)!=2 or any(s.rotation or not s.width or not s.height for s in tables):
        return {}
    return {s.shape_id:(s.left,s.top,s.left+s.width,s.top+s.height) for s in tables}


def chart_on_side(page,side):
    return _on_side(page,side,'points')


def _on_side(page,side,key):
    """Choose by actual bounds only, never by expected values or XML order."""
    boxes=page.get('chart_boxes' if key=='points' else 'table_boxes',{})
    bindings=page.get('bindings',{}).get(key,[])
    if side not in ('left','right','top','bottom') or len(boxes)!=2 or len(bindings)!=2:
        return None
    if key=='cells' and set(boxes)!={i for i,_ in bindings}:
        return None
    axis=0 if side in ('left','right') else 1
    a,b=sorted(boxes,key=lambda i:boxes[i][axis])
    if boxes[a][axis+2]>boxes[b][axis]:
        return None
    # Diagonal panels are not a row or column.
    k=1-axis
    if max(boxes[a][k],boxes[b][k])>=min(boxes[a][k+2],boxes[b][k+2]):
        return None
    return a if side in ('left','top') else b


def binding_issues(item,page,matched=None):
    problems=[]
    for key in ('cells','points'):
        expected=item.get(key)
        if not expected:
            continue
        candidates=[]
        field='chart_side' if key=='points' else 'table_side'
        side=item.get(field)
        target=_on_side(page,side,key) if side else None
        if side and target is None:
            kind='原生分类图' if key=='points' else '未合并单元格的原生表'
            problems.append(dict(kind=key,reason=f'需两张可核{kind}，沿指定方向分开并排',**{field:side}))
            continue
        for ident,index in page.get('bindings',{}).get(key,[]):
            if side and ident!=target:continue
            wrong=[]
            for left,top,value in expected:
                actual=index.get((label_key(left),label_key(top)),[])
                if len(actual)==1 and actual[0] is not None:
                    if key=='cells' and label_key(actual[0])==label_key(value):
                        continue
                    if key=='points' and Decimal(str(actual[0]))==Decimal(str(value)):
                        continue
                wrong.append(dict(labels=[left,top],expected=value,observed=actual))
            candidates.append(dict(shape_id=ident,differences=wrong,
                                   has_labels=all(d['observed'] for d in wrong)))
        # One evidence item must be supported by one unambiguous object per kind.
        hits=[v for v in candidates if not v['differences']]
        named=[v for v in candidates if v['has_labels']]
        if len(hits)!=1 or len(named)!=1:
            problems.append(dict(kind=key,matching_objects=len(hits),
                                 objects_with_labels=len(named),candidates=candidates))
        elif matched is not None:
            matched[key]=hits[0]['shape_id']
    return problems


def inspect_export(folder, *, report=None, pptx=None, pdf=None, bindings=False):
    pptx=pptx or folder/'deck.pptx'
    pdf=pdf or folder/'deck.pdf'
    if report is None:
        report=read(folder/'review.json')
    custom=report['mode']=='custom'
    if custom and (not report.get('custom_roles') or report.get('revision_scope')):
        raise ValueError('自带模板需用 Page.on_template 登记主体对象及完整页纲后再核提纲')
    if report['mode'] not in ('paper','sample','research','portable','custom'):
        raise ValueError('本模式不支持提纲核对')
    if fingerprint(pptx)!=report['pptx'] or fingerprint(pdf)!=report['pdf']:
        raise ValueError('Changed deck or export. Run the delivery check again.')
    if report['blocks']:
        raise ValueError('Resolve the existing file/render blocks first.')
    first={'paper':3,'sample':1,'research':2,'portable':1,'custom':1}[report['mode']]
    pages={}
    if bindings or custom:
        from pptx import Presentation
        deck=Presentation(pptx)
    with ZipFile(pptx) as z,pymupdf.open(pdf) as doc:
        parts=presentation_slide_parts(z)
        shown=report['visible_pages']
        if len(shown)!=len(doc):
            raise ValueError('Export page count changed')
        for n,page in zip(shown,doc):
            if n not in report.get('body_pages',shown) or n<first or (n==len(parts) and report['mode'] not in ('sample','portable','custom')):
                continue
            if custom:
                pages[n]=template_evidence(deck,n,page,report['custom_roles'].get(str(n),{}),bindings)
                continue
            root=ET.fromstring(z.read(parts[n-1]))
            omit_lead=n in report.get('header_only_pages',[])
            top,bottom=(65 if omit_lead else 115),510
            counts=Counter()
            words=[]
            roles=Counter()
            frames=[]
            ids=set()
            narrative={}
            for node in objects(root):
                name=object_identity(node).get('name','')
                role=name.rsplit('_',1)[0]
                field={'研究阶段页眉':'title','空白起稿页面标题':'title','heading':'heading',
                       'independent_condition':'condition','summary_label':'summary'}.get(role)
                if field:
                    label=''.join(t.text or '' for t in node.findall('p:txBody/a:p/a:r/a:t',NS))
                    if label:
                        narrative.setdefault(field,[]).append(label)
                box=box_pt(node)
                if not box and node.tag.endswith('}graphicFrame'):
                    off=node.find('p:xfrm/a:off',NS)
                    size=node.find('p:xfrm/a:ext',NS)
                    if off is not None and size is not None:
                        box=tuple(int(el.get(k))/12700 for el,k in ((off,'x'),(off,'y'),(size,'cx'),(size,'cy')))
                if not box:
                    continue
                x,y,w,h=box
                if not omit_lead and 68<=y<=88 and node.find('p:txBody',NS) is not None:
                    top=max(top,y+h-2)
                if name.startswith('summary_label_') or (abs(y-462.1)<1 and w>870 and h>=45):
                    bottom=min(bottom,y)
                if y<(65 if omit_lead else 110):
                    continue
                if bindings and node.tag.endswith('}graphicFrame') and y<bottom and x>=0 and x+w<=961:
                    ids.add(int(object_identity(node).get('id')))
                if node.tag.endswith('}pic'):
                    counts['picture']+=1
                if node.find('.//a:tbl',NS) is not None:
                    counts['table']+=1
                if any(v.tag.endswith('}chart') for v in node.iter()):
                    counts['chart']+=1
                roles[role]+=1
                if node.find('p:txBody',NS) is not None:
                    raw=compact(''.join(t.text or '' for t in node.findall('p:txBody/a:p/a:r/a:t',NS)))
                    if raw:
                        from finish_blue import numeric_segments
                        segments=numeric_segments(node) or list(focus_spans(''.join(t.text or '' for t in node.findall('p:txBody/a:p/a:r/a:t',NS))))
                        frames.append((box,raw,[],segments))
            scale=540/page.rect.height
            for b in page.get_text('dict',flags=0)['blocks']:
                for line in b.get('lines',[]):
                    runs=[s for s in line['spans'] if top<=s['bbox'][1]*scale<bottom]
                    if not runs or max(s['size'] for s in runs)*scale<13.5:
                        continue
                    # Include smaller baseline runs such as the 2 in R².
                    row=compact(''.join(s['text'] for s in runs))
                    if row:
                        words.extend(focus_spans(''.join(s['text'] for s in runs)))
                    for span in runs:
                        left,up,right,down=[v*scale for v in span['bbox']]
                        for (x,y,w,h),_,seen,_ in frames:
                            if in_text_frame((x,y,w,h),(left,up,right,down),span['text']):
                                seen.append(span['text'])
            # Only rejoin wraps verified in one native text box. Never concatenate
            # numbers in different labels, columns, chart ticks or table cells.
            verified=[]
            for _,raw,seen,segments in frames:
                if raw in compact(''.join(seen)):
                    for value in segments or [raw]:
                        verified.append(value)
                        if value not in words:
                            words.append(value)
            hints=[]
            if not counts:
                if roles['dark_label']>=3 and roles['body']<=roles['dark_label']:
                    hints.append('核对每个阶段是否只重复标题，能否补上变量、条件或输出关系')
                if roles['result']>=4:
                    hints.append('核对多组读数是否需要尺度、计算依据、比较图或单独标出差值')
                if roles['pale_label']==3 and roles['body']==6:
                    hints.append('核对三行说明有无遗漏本可画出的实验设计、分支或判断条件')
            pages[n]=dict(narrative=narrative,words=words,verified_frames=verified,objects=dict(counts),review=hints)
            if bindings:
                shapes=deck.slides[n-1].shapes
                pages[n]['bindings']=read_bindings(shapes,ids)
                pages[n]['table_boxes']=table_bounds(shapes)
                charts=[s for s in shapes if s.shape_id in ids and s.has_chart]
                if len(charts)==2 and all(not s.rotation and s.width>0 and s.height>0 for s in charts):
                    pages[n]['chart_boxes']={s.shape_id:(s.left,s.top,s.left+s.width,s.top+s.height) for s in charts}
                positions=shape_positions(sh for sh in shapes if sh.top.pt>=110 and sh.top.pt<bottom
                    and sh.left.pt>=0 and (sh.left+sh.width)/12700<=961)
                pages[n]['positions']=positions
                pages[n]['images']=Counter(p[0] for p in positions[0])
    return report,pages


def _rendered_cell_labels(shape,lines):
    """A font change may split a label. Match one native cell on one PDF line."""
    import re
    if shape.rotation or not shape.has_table:return
    table=shape.table
    if any(c.is_merge_origin or c.is_spanned for c in table.iter_cells()):return
    widths=[int(c.width) for c in table.columns]
    heights=[int(r.height) for r in table.rows]
    if (not widths or not heights or min(widths+heights)<=0 or abs(sum(widths)-shape.width)>12700
            or abs(sum(heights)-shape.height)>12700):return
    y=shape.top.pt
    for row,height in zip(table.rows,heights):
        x=shape.left.pt
        bottom=y+height/12700
        for cell,width in zip(row.cells,widths):
            right=x+width/12700
            raw=cell.text.strip()
            if raw and len(raw.splitlines())==1 and not re.search(r'\d\s+\d',raw):
                for line in lines:
                    if len(line)<2:continue
                    parts=[text for (l,t,r,b),text in line
                           if x<=l<r<=right and y<=t<b<=bottom and text]
                    if len(parts)<2:continue
                    value=''.join(parts)
                    if (label_key(value)==label_key(raw) and not re.search(r'\d\s+\d',value)
                            and not any(a[-1].isdigit() and b[0].isdigit() for a,b in zip(parts,parts[1:]))):
                        yield compact(value)
                        break
            x=right
        y=bottom


def template_evidence(deck,n,page,roles,bindings):
    """Use actual template coordinates and attributed body objects only."""
    from finish_blue import numeric_segments
    if not roles:
        raise ValueError(f'第 {n} 页缺原生正文角色，按实页登记 Page.on_template 和需要保留的原对象')
    shapes=deck.slides[n-1].shapes
    live={str(s.shape_id):s for s in shapes}
    if set(roles)-set(live):
        raise ValueError(f'第 {n} 页登记了不存在的模板对象')
    scale_x=deck.slide_width.pt/page.rect.width
    scale_y=deck.slide_height.pt/page.rect.height
    lines=[]
    for block in page.get_text('dict',flags=0)['blocks']:
        for line in block.get('lines',[]):
            spans=[]
            for span in line['spans']:
                x0,y0,x1,y1=span['bbox']
                spans.append(((x0*scale_x,y0*scale_y,x1*scale_x,y1*scale_y),span['text']))
            lines.append(spans)
    narrative={}
    selected=[]
    words=[]
    verified=[]
    counts=Counter()
    charts=[]
    ids=set()
    for sid,role in roles.items():
        sh=live[sid]
        if role in ('heading','header','summary_label','source','header_rule'):
            if sh.has_text_frame and sh.text.strip():
                narrative.setdefault(role,[]).append(sh.text.strip())
            continue
        if role in ('divider','connector','leader','frame','shape','flow_arrow'):
            continue
        x,y,w,h=(p.pt for p in (sh.left,sh.top,sh.width,sh.height))
        if min(x,y)<-1 or w<=0 or h<=0 or x+w>deck.slide_width.pt+1 or y+h>deck.slide_height.pt+1:
            raise ValueError(f'第 {n} 页正文对象 {sid} 超出模板纸面，核对宽高与原件')
        selected.append(sh)
        ids.add(sh.shape_id)
        if sh.has_table:
            counts['table']+=1
            words.extend(_rendered_cell_labels(sh,lines))
        elif sh.has_chart:
            counts['chart']+=1
            charts.append(sh)
        elif sh.shape_type==13:counts['picture']+=1
        elif not sh.has_text_frame:continue
        # Do not manufacture a match across unrelated text frames or table rows.
        seen=[]
        for line in lines:
            snippets=[t for bounds,t in line if in_text_frame((x,y,w,h),bounds,t)]
            if snippets:
                seen.extend(snippets)
                words.extend(compact(t) for t in snippets if compact(t))
                if sh.has_text_frame:
                    words.append(compact(''.join(snippets)))
        if sh.has_text_frame:
            raw=compact(sh.text)
            if raw and raw in compact(''.join(seen)):
                segments=numeric_segments(sh._element) or list(focus_spans(sh.text))
                verified.extend(segments)
                words.extend(segments)
    row=dict(narrative=narrative,words=words,verified_frames=verified,objects=dict(counts),review=[])
    if bindings:
        row['bindings']=read_bindings(shapes,ids)
        row['table_boxes']=table_bounds(shapes)
        if len(charts)==2 and all(not s.rotation for s in charts):
            row['chart_boxes']={s.shape_id:(s.left,s.top,s.left+s.width,s.top+s.height) for s in charts}
        row['positions']=shape_positions(selected)
        row['images']=Counter(p[0] for p in row['positions'][0])
    return row


def contains(page,anchor):
    return any(focus_matches(term,page['words'],split_runs=False) for term in alternatives(anchor))


def chart_scale(chart):
    # Only explicit linear axes on simple, unstacked native bars are comparable here.
    root=ET.fromstring(chart.part.blob)
    area=root.find('c:chart/c:plotArea',CHART_NS)
    cat,=area.findall('c:catAx',CHART_NS)
    val,=area.findall('c:valAx',CHART_NS)
    plot,=area.findall('c:barChart',CHART_NS)
    def attr(node,path,key='val',default=None):
        elem=node.find(path,CHART_NS)
        return elem.get(key,default) if elem is not None else default
    if (attr(plot,'c:grouping')!='clustered' or attr(plot,'c:barDir') not in ('col','bar')
            or any(val.find(k,CHART_NS) is not None for k in ('c:scaling/c:logBase','c:dispUnits'))):
        raise ValueError('Use clustered bars with one linear axis')
    bounds=[float(attr(val,k)) for k in ('c:scaling/c:min','c:scaling/c:max','c:majorUnit')]
    if not all(map(math.isfinite,bounds)) or bounds[0]>=bounds[1] or bounds[2]<=0:
        raise ValueError('Invalid axis limits')
    labels=cached_values(plot.find('c:ser/c:cat/c:strRef/c:strCache',CHART_NS))
    return dict(axis=bounds,direction=attr(plot,'c:barDir'),
                orientation=[attr(a,'c:scaling/c:orientation',default='minMax') for a in (cat,val)],
                format=attr(val,'c:numFmt','formatCode'),categories=labels)


def check_scales(expected,rows,path):
    groups={}
    for item,row in zip(expected,rows):
        if 'scale_group' in item:
            groups.setdefault(item['scale_group'],[]).append((item,row))
    if not groups:
        return []
    from pptx import Presentation
    deck=Presentation(path)
    issues=[]
    for name,members in groups.items():
        charts={}
        stats_seen=[entry.get('sample_stat') for entry,r in members if 'sample_basis' in entry]
        if stats_seen and (len(members)!=2 or set(stats_seen)!={'均值','中位数'}):
            issues.append(dict(group=name,reason='同一组需均值和中位数各一张图'))
            continue
        for entry,r in members:
            if len(r['matched'])!=1:
                break
            n,=r['matched']
            key=r['bound_shapes'][n]['points']
            try:
                chart=next(s.chart for s in deck.slides[n-1].shapes if s.shape_id==key)
                info=chart_scale(chart)
                if 'sample_basis' in entry:
                    from visual_data import sample_points
                    pts=sample_points(entry['sample_basis'],entry.get('sample_stat'))
                    if info['categories']!=[t[1] for t in pts] or len(chart.series)!=1 or entry.get('points')!=pts:
                        break
                    if len(chart.series[0].values)!=len(pts) or not all(math.isclose(x,t[2],rel_tol=1e-14,abs_tol=0) for x,t in zip(chart.series[0].values,pts)):
                        break
                    info['categories']=entry['sample_basis']
                charts[f'{n}/{key}']=info
            except (ValueError,TypeError,AttributeError,StopIteration,ET.ParseError):
                break
        else:
            if len(charts)>=2 and all(v==next(iter(charts.values())) for v in charts.values()):
                continue
        issues.append(dict(group=name,items=[r['item'] for _,r in members],charts=charts))
    return issues


def table_runs(pages):
    runs=[]
    current=[]
    for n,page in list(pages.items())+[(None,{'objects':{}})]:
        if set(page['objects'])=={'table'}:
            current.append(n)
            continue
        if len(current)>=3:
            runs.append(dict(slides=current,check='连续查表。若要辨方向、找异常或比较两组，核对是否须跨页重算。若任务是核原数，可保留。'))
        current=[]
    return runs


def evaluate(story,folder,**export):
    expected=require_story(story)
    with_data=any(item.get('figures') or item.get('cells') or item.get('points') for item in expected)
    report,pages=inspect_export(folder,bindings=with_data,**export)
    if len(pages)>1:
        require_question(expected)
    rows=[]
    covered=set()
    for i,item in enumerate(expected,1):
        candidates=[]
        matches={}
        for n,page in pages.items():
            missing=[k for k in item['keep'] if not contains(page,k)]
            missing.extend(f for f in item.get('facts',[]) if not focus_matches(f,page.get('verified_frames',[]),split_runs=False))
            absent=list((Counter(item.get('need',[]))-Counter(page['objects'])).elements())
            missing_art=Counter(f['sha256'] for f in item.get('figures',[]))-page.get('images',Counter())
            absent.extend('绑定原图 '+k[:12] for k in missing_art.elements())
            if item.get('figure_axis') and not missing_art:
                error=placement_error(item,page['positions'])
                if error:absent.append(error)
            matches[n]={}
            conflicts=binding_issues(item,page,matches[n])
            candidates.append((len(missing)+len(absent)+len(conflicts),n,missing,absent,conflicts))
        if not candidates:
            raise ValueError('No visible body pages')
        score,best,missing,absent,conflicts=min(candidates)
        hits=[n for cost,n,_,_,_ in candidates if not cost]
        covered.update(hits)
        row=dict(item=i,source=item['source'],point=item['point'],link=item['link'],matched=hits)
        if item.get('facts'):
            row['facts']=item['facts']
            row['missing_facts']=[f for f in item['facts'] if f in missing]
        if item.get('cells') or item.get('points'):
            for field in ('chart_side','table_side'):
                if field in item:row[field]=item[field]
            row['bound_shapes']={n:matches[n] for n in hits}
            if item.get('cells'):
                bound={(label_key(r),label_key(h)) for r,h,_ in item['cells']}
                labels={r for r,_ in bound}
                for n in hits:
                    index=dict(pages[n]['bindings']['cells'])[matches[n]['cells']]
                    gaps=[[r,h,values] for (r,h),values in index.items()
                          if r in labels and h and (r,h) not in bound and any(values)]
                    if gaps:
                        row.setdefault('unbound_cells',{})[str(n)]=gaps
            row['binding_checks']={k:item[k] for k in ('cells','points') if item.get(k)}
            if conflicts:
                row['binding_issues']=conflicts
        if score:
            row.update(nearest=best,missing=missing,absent=absent,
                       elsewhere=[dict(anchor=k,pages=[n for n,p in pages.items() if (focus_matches(k,p.get('verified_frames',[]),split_runs=False)
                                    if k in item.get('facts',[]) else contains(p,k))])
                                  for k in missing])
        rows.append(row)
    # A single table can answer multiple questions. Remove a reported gap only
    # if the same page, same shape and same row/column were independently bound.
    coverage={}
    for row in rows:
        for n,matched in row.get('bound_shapes',{}).items():
            if 'cells' in matched:
                coverage.setdefault((n,matched['cells']),set()).update(
                    (label_key(a),label_key(b)) for a,b,_ in row['binding_checks']['cells'])
    for row in rows:
        for key,gaps in list(row.get('unbound_cells',{}).items()):
            hits=coverage[(int(key),row['bound_shapes'][int(key)]['cells'])]
            filtered=[v for v in gaps if tuple(v[:2]) not in hits]
            if filtered:row['unbound_cells'][key]=filtered
            else:del row['unbound_cells'][key]
    missed=[r['item'] for r in rows if not r['matched']]
    extra=sorted(set(pages)-covered)
    for n,page in pages.items():
        for kind,obj in [('cells','table'),('points','chart')]:
            bound={row['bound_shapes'][n][kind] for row in rows
                   if kind in row.get('bound_shapes',{}).get(n,{})}
            if len(bound)<page['objects'].get(obj,0):
                page['review'].append(f'尚有原生对象未按 {kind} 核对。若涉及关键判断，逐项复核归属。')
    scales=check_scales(expected,rows,export.get('pptx') or folder/'deck.pptx')
    return dict(status='REWORK' if missed or extra or scales else 'MANUAL_REVIEW',pptx=report['pptx'],pdf=report['pdf'],
                scale_issues=scales,layout_review=table_runs(pages),
                file_status=report['status'],pending=report['pending'],question=story['question'],
                answer=story['answer'],unmatched=missed,unmapped_pages=extra,evidence=rows,
                read_through=[dict(slide=n,**p['narrative'],
                                   items=[r['item'] for r in rows if n in r['matched']],
                                   links=[r['link'] for r in rows if n in r['matched']])
                              for n,p in pages.items()],
                pages={n:dict(objects=v['objects'],review=v['review']) for n,v in pages.items()})



# File identity, page and optional verbatim anchors are verifiable. Meaning is not.
STRONG = re.compile(r'完全(?:消除|抑制|避免|解决)|最佳(?!处理组)|最优|首次(?!充电|放电|循环|测量|采样)|已证明|必然导致|显著(?:提高|降低|优于)|普遍适用|全部成立')
LIMIT = re.compile(r'(?:没有|缺乏|尚无|无)(?:直接|充分)?证据(?:支持|证明)|不(?:能|支持|是|成立|足|意味着)|未(?:能|必|完全|证实)|并非|无法|仅限|仅在|只在|得不到|不宜|不应|仍有|应删除|需限定|尚无|不能排除|冲突|不成$|未$')

def claim_cues(lines):
    out=set()
    for line in lines:
        for clause in re.split('[。!?;]',compact(line)):
            for m in STRONG.finditer(clause):
                left=clause[max(0,m.start()-12):m.start()]
                if not LIMIT.search(left+clause[m.end():m.end()+18]) and not re.search('原文称|作者称|摘要称|是否|却称|却写成|作者认为|摘要声称|(?:作者|论文|原文)(?:结论|主张|观点)[:：]|未见|未实现|难以|未能|不足以|并不|没有|不一定|未有|尚难|未达|未必|[未不]$',left):
                    out.add(m.group())
    return sorted(out)


def lookup_cell(tables, pair, where):
    """Require unique first-column label and column title in a rectangular data row."""
    if not isinstance(pair,list) or len(pair)!=2 or not all(nonempty(s) for s in pair):
        raise ValueError(f'{where} 请用 [行名,列名] 指定唯一单元格')
    identity=lambda t:t.strip()
    r,c=map(identity,pair)
    found=[]
    for table in tables:
        if not table:continue
        indices=[i for i,h in enumerate(table[0]) if i and identity(h)==c]
        for row in table[1:]:
            if row and identity(row[0])==r:
                for i in indices:
                    if len(row)!=len(table[0]):raise ValueError(f'{where} 数据行与表头列数不符')
                    found.append(row[i])
    if len(found)!=1 or not nonempty(found[0]):
        raise ValueError(f'{where} 未找到唯一非空单元格 {pair}，请核对行列、重名及缺测')
    return found[0]

def validate_row_keys(ref):
    """Map table labels to explicit source conditions. Never guess which duplicate was intended."""
    spec=ref.get('csv_rate',ref.get('csv_cell'))
    keys=ref['csv_rows']
    if not isinstance(spec,list) or not spec or not isinstance(keys,dict) or not keys:
        raise ValueError('csv_rows 应随 csv_cell 或 csv_rate 登记非空的行名与条件')
    labels=alternatives(spec[0])
    if not all(nonempty(v) for v in labels) or set(labels)!=set(keys):
        raise ValueError('csv_rows 的行名须与本条登记的行一一对应')
    seen=set()
    for label,conditions in keys.items():
        if (not isinstance(conditions,dict) or not conditions or
                any(not nonempty(k) or not nonempty(v) for k,v in conditions.items())):
            raise ValueError(f'{label} 需非空的列名与原文条件')
        names={k.strip() for k in conditions}
        pair=frozenset((k.strip(),v.strip()) for k,v in conditions.items())
        if len(names)!=len(conditions) or pair in seen:
            raise ValueError('csv_rows 条件重复，请核对分组')
        seen.add(pair)


def conditional_cell(table,keys,label,col,where):
    if not table or not nonempty(col) or not nonempty(label) or label not in keys:
        raise ValueError(f'{where} 未找到表头、行名或读数列')
    headers=[v.strip() for v in table[0]]
    if any(len(r)!=len(headers) for r in table[1:] if r):
        raise ValueError(f'{where} 数据行与表头列数不符')
    def index(title):
        if headers.count(title.strip())!=1:
            raise ValueError(f'{where} 未找到唯一列 {title}')
        return headers.index(title.strip())
    target=index(col)
    rules={index(k):v.strip() for k,v in keys[label].items()}
    if target in rules:
        raise ValueError(f'{where} 不能用待核读数 {col} 筛选来源行')
    match=lambda r,rule:all(r[i].strip()==v for i,v in rule.items())
    rows=[r for r in table[1:] if r and match(r,rules)]
    if len(rows)!=1 or not nonempty(rows[0][target]):
        raise ValueError(f'{where} {label} {keys[label]} 未找到唯一非空读数 {col}')
    for other,terms in keys.items():
        if other!=label and match(rows[0],{index(k):v.strip() for k,v in terms.items()}):
            raise ValueError(f'{where} {label} 与 {other} 指向同一来源行，请核对比较条件')
    return rows[0][target]


def source_value(path,ref,cache):
    if path.suffix.lower() not in ('.csv','.tsv'):
        raise ValueError('表格核数仅接受 UTF-8 的 CSV 或 TSV')
    if path not in cache:
        import csv
        try:
            with path.open(encoding='utf-8-sig',newline='') as f:
                cache[path]=list(csv.reader(f,delimiter=',' if path.suffix.lower()=='.csv' else '\t',strict=True))
        except (csv.Error,UnicodeError) as e:raise ValueError(f'{path.name} 请核对 UTF-8 编码和分隔符') from e
    if 'csv_rows' in ref:
        return conditional_cell(cache[path],ref['csv_rows'],*ref['csv_cell'],path.name)
    return lookup_cell([cache[path]],ref['csv_cell'],path.name)

def direct_value_check(ref,path,cache,pages,report):
    source=source_value(path,ref,cache)
    dest=ref.get('slide_cell',ref['csv_cell'])
    tables=[ob['cell_rows'] for n in set(pages)
            for ob in report['inspection'][str(n)].get('objects',[]) if ob.get('cell_rows')]
    value=lookup_cell(tables,dest,f'实页 {pages}')
    # Do not strip internal spaces, superscripts or units from a reading.
    norm=lambda x:x.strip().replace('−','-')
    if norm(source)!=norm(value):
        raise ValueError(f'{path.name} {ref["csv_cell"]} 原值 {source!r} 与实页 {pages} {dest} 的 {value!r} 不一致。核对象、符号及单位；换算值按计算依据复核。')
    return dict(source_cell=ref['csv_cell'],slide_cell=dest,value=value)



def all_count(count):
    if count>10:return str(count)
    return f'(?:{count}|{"零一二三四五六七八九十"[count]})'


def verify_decisions(spec,tables,rate_col,results,path,cache,conditions=None):
    """Check explicit all-of cutoffs, using the raw fraction rather than its rounded label."""
    import operator
    from fractions import Fraction
    if not isinstance(spec,dict) or (set(spec)-{'fail'})!={'limits','columns','result','pass'}:
        raise ValueError('decision 须注明 limits、columns、result 和 pass')
    label,cols,result,success=(spec[k] for k in ('limits','columns','result','pass'))
    if (not all(nonempty(x) for x in (label,result,success)) or not isinstance(cols,list)
            or not all(nonempty(c) for c in cols) or len(set(cols))!=len(cols)
            or rate_col not in cols or result in cols or label in [r['row'] for r in results]):
        raise ValueError('decision 需填写独立的门槛行、结果列、通过原词及包含占比列的指标列表')
    failure=spec.get('fail')
    if 'fail' in spec and (not nonempty(failure) or failure.strip()==success.strip()):
        raise ValueError('decision.fail 请填写有别于通过词的统一未通过原词')
    rows=[label]+[r['row'] for r in results]
    candidates=[t for t in tables if t and set(cols+[result])<=set(t[0][1:])
                and set(rows)<={line[0] for line in t[1:] if line}]
    if len(candidates)!=1:raise ValueError('门槛、数据与结果应在同一张唯一的原生表内')
    cell=lambda r,c:lookup_cell(candidates,[r,c],'门槛核验').strip()
    ops={'≥':operator.ge,'>=':operator.ge,'>':operator.gt,'≤':operator.le,'<=':operator.le,'<':operator.lt}
    number=r'([+-]?\d{1,20}(?:\.\d{1,10})?)\s*([^\d\s<>≤≥=+-]*)'
    limits={}
    for col in cols:
        limit=cell(label,col).replace('％','%').replace('−','-')
        match=re.fullmatch(r'(>=|<=|[><≥≤])\s*'+number,limit)
        if not match:raise ValueError(f'{col} 门槛需一个比较符和带对应单位的数值')
        op,value,unit=match.groups()
        limits[col]=ops[op],Fraction(value),unit
    for record in results:
        row=record['row']
        failed=[]
        for col in cols:
            compare,cutoff,unit=limits[col]
            if col==rate_col:
                if unit!='%':raise ValueError(f'{col} 门槛须使用百分数')
                value=Fraction(100*int(record['numerator']),int(record['denominator']))
            else:
                raw=source_value(path,dict(conditions or {},csv_cell=[row,col]),cache).strip().replace('−','-')
                match=re.fullmatch(number,raw)
                if not match or raw!=cell(row,col).replace('−','-') or match[2]!=unit:
                    raise ValueError(f'{row} {col} 原值、显示数或单位与阈值口径不符')
                value=Fraction(match[1])
            if not compare(value,cutoff):failed.append(col)
        verdict=cell(row,result)
        if failed and failure is not None and verdict!=failure.strip():
            raise ValueError(f'{row} 未通过，{result} 应为“{failure}”，实页为“{verdict}”')
        if failed and verdict!=success.strip() and failure is None and re.fullmatch(
                r'(?:已|均|全部|全部均|各项均|'+all_count(len(cols))+r'项均?)?(?:达标|通过|合格|符合要求|满足要求|入选|准入)',verdict):
            raise ValueError(f'{row} 有未达标项，{result} 却写为“{verdict}”。请统一通过标记并写清未过项')
        if (verdict==success.strip()) != (not failed):
            reason='、'.join(failed)+' 未达标' if failed else '所有条件都满足'
            raise ValueError(f'{row} {reason}，{result} 写为“{verdict}”。请按原值复核边界，勿用舍入值代判')
        record['passed']=not failed
        record['failed_columns']=failed
        record['verdict']=verdict
    return dict(columns=cols,limits=label,result=result,success=success,
                other_rows=[r[0] for r in candidates[0][1:] if r and r[0] not in rows and r[0].strip()])

def verify_rate(ref,path,cache,pages,report):
    """A proportion of cases, not a percentage change or a weighted average."""
    from decimal import ROUND_HALF_UP,localcontext
    if (set(ref)-{'decision','csv_rows'})!={'file','locator','csv_rate'}:
        raise ValueError('csv_rate 单独登记，不与原值或引文定位混用')
    spec=ref['csv_rate']
    if not isinstance(spec,list) or len(spec)!=4 or not all(nonempty(v) for v in spec[1:]):
        raise ValueError('csv_rate 需 [行名或列表, 分子列, 分母列, 实页百分比列]')
    rows,num,den,dest=spec
    if isinstance(rows,str):rows=[rows]
    if (not isinstance(rows,list) or not rows or not all(nonempty(v) for v in rows)
            or len({v.strip() for v in rows})!=len(rows) or num.strip()==den.strip()):
        raise ValueError('行名需唯一，分子和分母须为不同列')
    tables=[o['cell_rows'] for n in set(pages) for o in report['inspection'][str(n)].get('objects',[])
            if o.get('cell_rows')]
    conditions={'csv_rows':ref['csv_rows']} if 'csv_rows' in ref else {}
    results=[]
    for row in rows:
        a,b=[source_value(path,dict(conditions,csv_cell=[row,key]),cache).strip() for key in (num,den)]
        if not all(re.fullmatch(r'[0-9]{1,20}',v) for v in (a,b)) or not (0<=int(a)<=int(b) and int(b)>0):
            raise ValueError(f'{path.name} {row} 核对计数 {num}={a}、{den}={b}，分母须为正整数且不小于分子')
        shown=lookup_cell(tables,[row,dest],f'实页 {pages}').strip().replace('％','%')
        display=re.fullmatch(r'(?:(\d{1,20}) *[/÷] *(\d{1,20}) *[=≈] *)?(\d{1,3}(?:\.\d{1,10})?) *%',shown)
        if not display:
            raise ValueError(f'{row} {dest} 须为带 % 的百分比，或 分子 / 分母 = 百分比')
        if display[1] is not None and (int(display[1]),int(display[2]))!=(int(a),int(b)):
            raise ValueError(f'{row} {dest} 算式与原件 {a}/{b} 不一致')
        actual=Decimal(display[3])
        with localcontext() as ctx:
            ctx.prec=60
            expected=(Decimal(a)*100/Decimal(b)).quantize(Decimal(1).scaleb(actual.as_tuple().exponent),rounding=ROUND_HALF_UP)
        if actual!=expected:
            raise ValueError(f'{path.name} {row} {num}/{den} = {a}/{b}，应为 {expected}%，实页 {pages} {dest} 为 {shown}')
        record=dict(row=row,numerator=a,denominator=b,display=shown)
        if '=' in shown and actual.as_integer_ratio()[0]*int(b)!=100*int(a)*actual.as_integer_ratio()[1]:
            record['rounded_equality']=True
        results.append(record)
    checked=dict(columns=[num,den,dest],rates=results)
    if 'decision' in ref:
        checked['decision']=verify_decisions(ref['decision'],tables,dest,results,path,cache,conditions)
    return checked

def check_conclusions(report,links):
    # Check prominent conclusions separately from tables quoting the authors.
    problems=[]
    for n in report['body_pages']:
        page=report['inspection'][str(n)]
        words=[o.get('text','') for o in page.get('objects',[])
               if o.get('role') in ('heading','summary_label','body','short_body') and o.get('text')]
        if not words and (not page.get('objects') or report.get('mode')=='custom'):words=page.get('lines',[])
        statements=[s for text in words for s in re.findall(r'[^。！？!?]+(?:[。！？!?]|$)',text) if not s.strip().endswith(('？','?'))]
        claims=set(claim_cues(statements)) & {'完全消除','完全抑制','完全避免','完全解决','必然导致','普遍适用','全部成立'}
        if not claims:continue
        refs=[r for r in links if n in r['slides']]
        if not refs:
            problems.append(dict(slide=n,kind='unsupported_absolute_claim',terms=sorted(claims),
                fix='结论含绝对表述，未绑定原件。请核对结果，给出可追踪的原件，或改为实际测得的范围。'))
        else:
            conflicts=sorted({p for r in refs for p in r.get('direct_conflict',{}) if claims.intersection(r['direct_conflict'][p])})
            if conflicts:
                problems.append(dict(slide=n,kind='opposing_source_context',terms=sorted(claims),source_pages=conflicts,
                    fix='来源出现针对同一措辞的反向表述。核对象和条件，区分作者原话与结论，并在实页写明适用范围或限制。'))
    return problems

def expand_refs(refs):
    """Group homogeneous, verbatim rows without losing per-cell diagnostics."""
    for ref in refs:
        if isinstance(ref,dict) and 'csv_rows' in ref:validate_row_keys(ref)
        pair=ref.get('csv_cell') if isinstance(ref,dict) else None
        if isinstance(pair,list) and len(pair)==2 and any(isinstance(x,list) for x in pair):
            if 'slide_cell' in ref:
                raise ValueError('实页改名时请单项提供 csv_cell 和 slide_cell')
            rows,cols=[x if isinstance(x,list) else [x] for x in pair]
            if any(not group or not all(nonempty(s) for s in group) or len(set(group))!=len(group)
                   for group in (rows,cols)):
                raise ValueError('csv_cell 行名和列名需非空且不重复')
            for row in rows:
                for col in cols:yield dict(ref,csv_cell=[row,col])
        else:yield ref


def early_table_check(item,pages,keys,folder,cache):
    """Check the same table in memory. Only reject if every candidate fails."""
    refs=item.get('source_refs',[])
    if not isinstance(refs,list):raise ValueError('source_refs 应为数组')
    refs=[r for r in refs if isinstance(r,dict) and ('csv_cell' in r or 'csv_rate' in r)]
    if not refs:return
    failures=[]
    for key in keys:
        tables=[o for o in pages[key]['objects'] if o.get('cell_rows')]
        if item.get('cells'):
            for_filter=[]
            for o in tables:
                try:
                    if all(label_key(lookup_cell([o['cell_rows']],[r,c],'正文表'))==label_key(v)
                           for r,c,v in item['cells']):
                        for_filter.append(o)
                except ValueError:continue
            tables=for_filter
        report=dict(inspection={key:dict(objects=tables)})
        try:
            for ref in expand_refs(refs):
                if not nonempty(ref.get('file')) or not nonempty(ref.get('locator')):
                    raise ValueError('表格来源需 file 和 locator')
                path=(folder/ref['file']).resolve()
                if 'csv_rate' in ref:verify_rate(ref,path,cache,[int(key)],report)
                else:direct_value_check(ref,path,cache,[int(key)],report)
            return
        except (ValueError,OSError) as exc:
            failures.append(f'第 {key} 页 {exc}')
    raise ValueError(' / '.join(failures[:3]))


def source_coverage(report,links):
    """Count unique targets. Binding a file does not verify a reading."""
    pages={}
    for key,page in report['inspection'].items():
        n=int(key)
        if n not in report['body_pages'] and page.get('role')!='opening':continue
        refs=[x for x in links if n in x['slides']]
        data=[x for x in refs if x.get('rates')]
        explicit={tuple(r['slide_cell']) for r in refs if 'slide_cell' in r}
        derived={(r['row'],x['columns'][2]) for x in data for r in x['rates']}
        unverified=[]
        for obj in page.get('objects',[]):
            table=obj.get('cell_rows')
            if not table:continue
            for row in table[1:]:
                if not row:continue
                for col,v in zip(table[0][1:],row[1:]):
                    if (row[0],col) not in explicit|derived and re.search(r'\d\s*[%％]',v):
                        unverified.append([row[0],col])
        pages[key]=dict(unverified_percent=unverified,files=len({x['input'] for x in refs}),
                        quotes=sum(x['checked']=='quote' for x in refs),
                        direct=len(explicit),
                        rates=len(derived),
                        decisions=len({(r['row'],x['decision']['result']) for x in data
                                       if 'decision' in x for r in x['rates']}),
                        tables=sum(bool(o.get('cell_rows')) for o in page.get('objects',[])))
    return pages


def reconcile_checked_cells(alerts,audit,result):
    """Remove only direct CSV matches from unbound-cell prompts. Preserve raw detections."""
    verified=set()
    for ref in audit['refs']:
        if ref.get('checked')!='cell' or 'table_id' not in ref or len(ref['slides'])!=1:
            continue
        row,col=ref['slide_cell']
        verified.add((ref['slides'][0],ref['table_id'],label_key(row),label_key(col),ref['value']))
    if not verified or not result:return
    items={row['item']:row for row in result['evidence']}
    remaining=[]
    for alert in alerts:
        if alert.get('kind')=='review_unbound_cells':
            n=alert['slide']
            shapes=items[alert['item']].get('bound_shapes',{})
            sid=shapes.get(n,shapes.get(str(n),{})).get('cells')
            gaps=[g for g in alert['cells'] if len(g[2])!=1 or (n,sid,g[0],g[1],g[2][0]) not in verified]
            if not gaps:continue
            alert=dict(alert,cells=gaps)
        remaining.append(alert)
    alerts[:]=remaining


def source_alerts(report,speaker_notes):
    """Collect review prompts. Text can describe a different cohort or a quotation."""
    info=report['source_audit']
    for key in info['coverage']:
        page=report['inspection'][key]
        n=int(key)
        links=[x for x in info['refs'] if n in x['slides'] and x.get('rates')]
        gaps=[]
        for x in links:
            dec=x.get('decision')
            if dec and dec['other_rows']:
                gaps.append(dict(column=dec['result'],rows=dec['other_rows']))
        if gaps:
            yield dict(kind='review_source_rows',slide=n,omitted=gaps,
                       check='表内这些行未列入本次准入判断。补齐参评行，或说明为何是汇总、参照等非参评行。')
        lines=[(o['role'],o['text']) for o in page.get('objects',[])
               if o.get('text') and o['role'] not in ('source','picture','chart','table')]
        if report['mode']=='custom':
            lines=[('实页',s) for s in page.get('lines',[])]
        lines.extend((f'备注第{i}行',s) for i,s in enumerate(speaker_notes.get(n,[]),1))
        findings=[]
        for where,text in lines:
            for piece in re.findall(r'[^。！？!?；;\n]+[。！？!?；;]?',text):
                sentence=compact(piece)
                if sentence.endswith('?'):continue
                if where.startswith('备注') and (cues:=claim_cues([sentence])):
                    if set(cues)&{'完全消除','完全抑制','完全避免','完全解决','普遍适用','必然导致','全部成立'}:
                        findings.append(dict(location=where,text=piece,review='备注强断言需核原件与适用范围'))
                for link in links:
                    for reading in link['rates']:
                        if why:=reading_conflict(sentence,reading,link):
                            findings.append(dict(location=where,text=piece,row=reading['row'],review=why))
        if findings:
            yield dict(kind='review_source_claim',slide=n,findings=findings,
                       check='核查所列文字、备注与同页原表。若对象和条件相同，纠正矛盾并重验。引述、假设或不同口径须说明依据。')


def reading_conflict(text,row,link):
    name=re.escape(compact(row['row']))
    col=re.escape(compact(link['columns'][2]))
    # Only compare explicit local assertions. Never infer a verdict from a nearby number.
    for m in re.finditer(r'(?<![a-zA-Z0-9])'+name+r'(?:的)?'+col+r'(?:为|是|达|=|:)(\d{1,3}(?:\.\d{1,10})?)%',text):
        shown=Decimal(m[1])
        from decimal import localcontext,ROUND_HALF_UP
        with localcontext() as ctx:
            ctx.prec=60
            correct=(Decimal(row['numerator'])*100/Decimal(row['denominator'])).quantize(
                Decimal(1).scaleb(shown.as_tuple().exponent),rounding=ROUND_HALF_UP)
        if shown!=correct:
            return f'{link["columns"][2]} 按 {row["numerator"]}/{row["denominator"]} 应为 {correct}%'
    if 'passed' not in row:return
    word=re.escape(compact(link['decision']['success']))
    count=len(link['decision']['columns'])
    number=all_count(count)
    positive=r'(?:'+word+'|'+number+r'项(?:均|全部)?达标|(?:同时)?满足'+number+r'项(?:[\u4e00-\u9fff]{0,6})?(?:要求|条件))'
    claim=re.search(r'(?<![a-zA-Z0-9])'+name+r'(?:方案|流程)?(未达标|未通过|不达标|'+positive+r')',text)
    if claim and bool(re.fullmatch(positive,claim[1]))!=row['passed']:
        return '原表所列条件均满足' if row['passed'] else '按原表未满足 ' + '、'.join(row['failed_columns'])


def quote_matches(quote,lines):
    """Match a literal single line without NFKC folding or creating new numbers."""
    import unicodedata
    def literal(s):
        return ' '.join(unicodedata.normalize('NFC',s).replace('−','-').split())
    key=literal(quote)
    left=r'(?<![\d.±﹣–+-])(?<!\d,)(?<!\d[eE])' if key[0].isdigit() else ''
    if re.match(r'[±+–-](?:\d|\.\d)',key):left=r'(?<![\d.±–+-])(?<!\d[eE])'
    right=r'(?!\d|[.,]\d|[eE][+-]?\d)' if key[-1].isdigit() else ''
    if key[-1].isascii() and key[-1].isalpha():right=r'(?![a-zA-Z0-9²³⁰¹⁴-⁹₀-₉])'
    pattern=re.compile(left+re.escape(key)+right)
    for line in lines:
        line=literal(line)
        for hit in pattern.finditer(line):
            if key[0].isdigit() and re.search(r'[±–+-]\s+$',line[:hit.start()]):continue
            return True
    return False


def source_audit(report,story,plan,specs,result):
    """Only read explicitly referenced local files. Never infer support from string equality."""
    files,cache,links={}, {}, []
    tabular={}
    risks={k:flags for k,p in report['inspection'].items()
           if (int(k) in report['body_pages'] or p['role']=='opening')
           and (flags:=claim_cues(p.get('lines',[])))}
    targets=[]
    if story and result:
        outline=read(story)
        if outline.get('source_refs') or (report['mode']!='custom' and any(isinstance(p,dict) and p.get('source_refs') for p in (specs or {}).values())):
            raise ValueError('原生稿的 source_refs 需放在 story 的具体 evidence 项内。放在顶层或页纲中无法判定对应实页')
        for item,row in zip(outline['evidence'],result['evidence']):
            targets.append((story.parent,row['matched'],item.get('source_refs',[]),row.get('bound_shapes',{})))
    if report['mode']=='custom' and plan is not None:
        targets.extend((plan.parent,[int(k)],specs.get(k,{}).get('source_refs',[]),{}) for k in report['inspection'])
    for base,pages,refs,shapes in targets:
        # A second table on the same slide must not supply missing evidence.
        table_report=report
        if refs and shapes:
            inspection={}
            for n in pages:
                sid=shapes.get(n,shapes.get(str(n),{})).get('cells')
                objects=[o for o in report['inspection'][str(n)].get('objects',[])
                         if sid is None or o.get('id')==sid]
                inspection[str(n)]=dict(objects=objects)
            table_report=dict(inspection=inspection)
        if not isinstance(refs,list):raise ValueError('source_refs 应为数组')
        for ref in expand_refs(refs):
            if (not isinstance(ref,dict) or set(ref)-{'file','page','locator','quote','csv_cell','slide_cell','csv_rate','decision','csv_rows'} or
                    not nonempty(ref.get('file')) or not nonempty(ref.get('locator'))):
                raise ValueError('source_refs 需 file、locator，PDF 另给 page，可附 quote')
            path=(base/ref['file']).resolve()
            if not path.is_file():raise ValueError(f'来源文件不存在 {path.name}')
            if path not in cache:
                key='source-'+str(len(cache)+1)
                files[key]=dict(path=str(path),sha256=fingerprint(path))
                texts=None
                if path.suffix.lower()=='.pdf':
                    try:
                        with pymupdf.open(path) as pdf:
                            if pdf.needs_pass:raise ValueError('请提供可读 PDF')
                            # Keep separate PDF lines for exact quotation matching, avoiding
                            # invented values made by concatenating unrelated cells.
                            texts=[page.get_text().splitlines() for page in pdf]
                    except (RuntimeError,pymupdf.FileDataError) as e:
                        raise ValueError(f'无法读取来源 {path.name}') from e
                cache[path]=key,texts
            key,texts=cache[path]
            if texts is None and 'page' in ref:
                raise ValueError(f'{path.name} 不是 PDF，不能按页码定位。请用 locator 指明实际位置')
            if 'decision' in ref and 'csv_rate' not in ref:
                raise ValueError('decision 与 csv_rate 同条登记')
            if 'csv_rate' in ref:
                links.append(dict(input=key,slides=pages,page=None,locator=ref['locator'],checked='rate',
                                  check_context=[],**verify_rate(ref,path,tabular,pages,table_report)))
                if 'csv_rows' in ref:links[-1]['csv_rows']=ref['csv_rows']
                continue
            if 'slide_cell' in ref and 'csv_cell' not in ref:
                raise ValueError('slide_cell 需对应 csv_cell')
            if 'csv_cell' in ref and not (isinstance(ref['csv_cell'],list) and len(ref['csv_cell'])==2):
                raise ValueError('csv_cell 需指定行名和列名')
            if 'csv_cell' in ref and ('page' in ref or 'quote' in ref):
                raise ValueError('csv_cell 不与 PDF 定位混用')
            page=ref.get('page')
            anchor=ref.get('quote')
            if texts is not None and (type(page)!=int or not 1<=page<=len(texts)):
                raise ValueError(f'{path.name} 请给出实际 PDF 页码 1–{len(texts)}')
            if 'quote' in ref and (not nonempty(anchor) or texts is None or not texts[page-1] or
                    not quote_matches(anchor,texts[page-1])):
                raise ValueError(f'{path.name} 第{page}页未定位原句，核对同一行的空格、符号和上下标。扫描件省略 quote，人工看图')
            cues={cue for n in pages for cue in risks.get(str(n),[])}
            for n in pages:
                cues.update(claim_cues([o['text'] for o in report['inspection'][str(n)].get('objects',[])
                                       if o.get('role') in ('heading','body','short_body','summary_label') and o.get('text')]))
            opposing=[]
            conflict={}
            for i,lines in enumerate(texts or [],1):
                if not cues:break
                text=compact(''.join(lines))
                if any(LIMIT.search(text[max(0,m.start()-20):m.end()+28])
                       for cue in cues for m in re.finditer(re.escape(cue),text)):
                    opposing.append(i)
                    for cue in cues:
                        # Require direct wording in a single sentence, not a generic limitation nearby.
                        pattern=(r'(?:不支持|无法证明|未能证实|并非|不是|不能证明)[^。!?；;]{0,9}'+re.escape(cue)+
                                 '|'+re.escape(cue)+r'[^。!?；;]{0,18}(?:得不到[^。!?；;]{0,12}支持|应删除|不成立|缺乏证据)')
                        if re.search(pattern,text):conflict.setdefault(i,[]).append(cue)
            links.append(dict(input=key,slides=pages,page=page,locator=ref['locator'],
                              checked='quote' if anchor else 'page' if texts is not None else 'file',
                              check_context=opposing))
            if conflict:links[-1]['direct_conflict']={i:sorted(v) for i,v in conflict.items()}
            if 'csv_cell' in ref:
                links[-1].update(checked='cell',**direct_value_check(ref,path,tabular,pages,table_report))
                if 'csv_rows' in ref:links[-1]['csv_rows']=ref['csv_rows']
                if len(pages)==1:
                    n=pages[0]
                    sid=shapes.get(n,shapes.get(str(n),{})).get('cells')
                    if sid is not None:
                        links[-1]['table_id']=sid
    return dict(refs=links,claims=risks,coverage=source_coverage(report,links)),files



def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('story',type=Path)
    ap.add_argument('folder',type=Path,help='directory with deck.pptx, deck.pdf and review.json')
    ap.add_argument('out',type=Path)
    args=ap.parse_args()
    result=evaluate(read(args.story),args.folder)
    result['story_sha256']=fingerprint(args.story)
    with args.out.open('x',encoding='utf8') as f:
        json.dump(result,f,ensure_ascii=False,indent=2)
    print(json.dumps({k:result[k] for k in ('status','file_status','unmatched','unmapped_pages','pending','scale_issues','layout_review')},ensure_ascii=False))
    if result['status']=='REWORK':
        raise SystemExit(1)


if __name__=='__main__':
    main()

