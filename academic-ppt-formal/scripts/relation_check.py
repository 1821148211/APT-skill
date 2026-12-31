"""Read back saved relations. Keep chart data, native links and source panels auditable."""
import hashlib, json
from pathlib import Path
from io import BytesIO
from openpyxl import load_workbook

def _hash(blob):return hashlib.sha256(blob).hexdigest()

def _formula(frame):
    def symbol(run):
        shift=int(next(iter(run._r.xpath('./a:rPr/@baseline')),0))
        if not shift:return run.text
        src,dst=('0123456789+−-', '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁻') if shift>0 else ('0123456789+−-','₀₁₂₃₄₅₆₇₈₉₊₋₋')
        return run.text.translate(str.maketrans(src,dst))
    return ''.join(symbol(r) for para in frame.paragraphs for r in para.runs).strip()

def _graphic(a):
    # Track connector direction, paths and group contents without relying on shape names.
    from lxml import etree
    return _hash(etree.tostring(a._element,method='c14n',exclusive=True))

def _interval_columns(chart,count):
    """studio.interval_plot uses the last two worksheet columns for error lengths."""
    root=chart._chartSpace
    prefix='.//c:lineChart/c:ser/c:errBars'
    if not root.xpath(prefix):return None
    def check(ok):
        if not ok:raise ValueError('区间图误差方向、工作表引用或区间数据不匹配')
    path='.//c:lineChart/c:ser'
    check(len(root.xpath(prefix))==len(root.xpath(path))==1)
    for tag,value in [('errDir','y'),('errBarType','both'),('errValType','cust')]:
        check(root.xpath(prefix+'/c:'+tag+'/@val')==[value])
    end=count+1
    refs=root.xpath(path+'/c:cat//c:f/text()')
    check(refs==[f'Sheet1!$A$2:$A${end}'])
    check(root.xpath(path+'/c:val//c:f/text()')==[f'Sheet1!$B$2:$B${end}'])
    check(root.xpath(path+'/c:tx//c:f/text()')==['Sheet1!$B$1'])
    data=[]
    for sign,col in [('plus','C'),('minus','D')]:
        p=prefix+'/c:'+sign+'/c:numRef'
        check(root.xpath(p+'/c:f/text()')==[f'Sheet1!${col}$2:${col}${end}'])
        check(root.xpath(p+'/c:numCache/c:ptCount/@val')==[str(count)])
        check(root.xpath(p+'/c:numCache/c:pt/@idx')==list(map(str,range(count))))
        values=list(map(float,root.xpath(p+'/c:numCache/c:pt/c:v/text()')))
        import math
        check(len(values)==count and all(math.isfinite(x) and x>=0 for x in values))
        data.append(values)
    return data


def check_curve(chart,rows,axes,pins):
    """Check actual axes, data, missing point locations and attention markers."""
    from composition import _point_indices,_xy_value
    def check(test):
        if not test:raise ValueError('趋势图的刻度、引用、缺测位置、选点或读数已改变')
    raw=chart._chartSpace
    check(raw.xpath('.//c:dispBlanksAs/@val')==['gap'])
    series=raw.xpath('.//c:scatterChart/c:ser')
    check(len(series)==len(rows)==len(chart.series))
    marks=_point_indices(rows,pins)
    for ax,spec in zip([chart.category_axis,chart.value_axis],axes):
        check(ax.has_title and [ax.axis_title.text_frame.text,ax.minimum_scale,ax.maximum_scale,ax.major_unit]==list(spec))
        check(not ax.reverse_order)
    start=1
    for (name,points),ser,read in zip(rows.items(),series,chart.series):
        check(read.name==name and ser.xpath('./c:smooth/@val')==['0'])
        check(ser.xpath('./c:tx/c:strRef/c:f/text()')==['Sheet1!$B$%d'%start])
        n=len(points)
        for j,(field,col) in enumerate([('xVal','A'),('yVal','B')]):
            ref=f'./c:{field}/c:numRef'
            check(ser.xpath(ref+'/c:f/text()')==['Sheet1!$%s$%d:$%s$%d'%(col,start+1,col,start+n)])
            path=ref+'/c:numCache'
            check(ser.xpath(path+'/c:ptCount/@val')==[str(n)])
            check(ser.xpath(path+'/c:pt/@idx')==[str(i) for i,t in enumerate(points) if t[j] is not None])
            check(list(map(float,ser.xpath(path+'/c:pt/c:v/text()')))==[_xy_value(t[j]) for t in points if t[j] is not None])
        check(sorted(map(int,ser.xpath('./c:dPt/c:idx/@val')))==marks.get(name,[]))
        check(ser.xpath('./c:dPt/c:marker/c:size/@val')==['12']*len(marks.get(name,[])))
        start+=n+2


def verify_curves(slide,need):
    for record in need.get('trajectories',[]):
        rows={name:list(zip(record['x'],record['series'][name])) for name in record['order']}
        grid=record['all_rows']
        values=record['focus']
        cells=grid if record['table'] else [grid[0],*[grid[record['x'].index(v)+1] for v in values]]
        def matches(table):
            return [[c.text for c in row.cells] for row in table.rows]==cells
        if not any(matches(a.table) for a in slide.shapes if a.has_table):
            raise ValueError('缺少与趋势数据同源的读数表')
        if record['table']:continue
        pins={name:[x for x,y in points if x in values and y is not None] for name,points in rows.items()}
        pins=record.get('pins',pins)
        for a in slide.shapes:
            if not a.has_chart or not a.chart._chartSpace.xpath('.//c:scatterChart'):continue
            try:check_curve(a.chart,rows,record['axes'],{k:v for k,v in pins.items() if v})
            except ValueError:continue
            break
        else:raise ValueError('未找到与数据、选点和轴定义匹配的趋势图')

def objects(slide,workbook=False,custom=False):
    result={}
    for a in slide.shapes:
        if a.top is None or (a.top.pt<66 and int(a.shape_type)!=9):continue
        k=str(a.shape_id)
        data=dict(name=a.name,kind=int(a.shape_type))
        if a.has_text_frame:
            data['text']=a.text.replace('\v','').strip()
            if custom and a._element.xpath('./p:txBody//a:rPr/@baseline'):
                data['formula']=_formula(a.text_frame)
        if a.has_chart:
            series=[[s.name,*s.values] for s in a.chart.series]
            xy=a.chart._chartSpace.xpath('.//c:scatterChart/c:ser')
            if xy:
                # XY workbooks stack independent series vertically, each with its own x values.
                xs=[[float(v) for v in ser.xpath('./c:xVal/c:numRef/c:numCache/c:pt/c:v/text()')] for ser in xy]
                data.update(series=series,x_values=xs)
            else:
                categories=[str(c.label) for c in a.chart.plots[0].categories]
                data.update(series=series,categories=categories)
                intervals=_interval_columns(a.chart,len(categories))
                if intervals is not None:data['intervals']=intervals
            if workbook:
                book=load_workbook(BytesIO(a.chart.part.chart_workbook.xlsx_part.blob),read_only=True)
                try:
                    if xy:
                        def xy_rows():
                            for i,(x,row) in enumerate(zip(xs,series)):
                                if len(x)!=len(row)-1:raise ValueError(f'图表 {k} 的横纵坐标点数不同')
                                if i:yield None,None
                                yield None,row[0]
                                yield from zip(x,row[1:])
                        from itertools import zip_longest
                        mismatch=len(xs)!=len(series) or any(cell!=point for cell,point in zip_longest(book.active.values,xy_rows()))
                    else:
                        cells=list(book.active.values)
                        expected=series
                        if intervals is not None:
                            # Require both real, matching headers and the original column order.
                            first=cells[0] if cells else ()
                            if (book.active.title!='Sheet1' or len(first)!=4 or not isinstance(first[2],str)
                                or not first[2].endswith('上界减估计值') or not first[2].removesuffix('上界减估计值')
                                or first[3]!=first[2].removesuffix('上界减估计值')+'估计值减下界'):
                                raise ValueError(f'区间图 {k} 的工作簿表头或引用不符')
                            expected=series+[[first[2],*intervals[0]],[first[3],*intervals[1]]]
                        mismatch=([str(r[0]) for r in cells[1:]]!=categories or
                                  [list(row) for row in list(zip(*cells))[1:]]!=expected)
                    if mismatch:raise ValueError(f'图表 {k} 的工作簿和图上数值不同')
                finally:book.close()
        if a.has_table:data['cells']=[c.text for c in a.table.iter_cells()]
        if int(a.shape_type)==13:data['image']=_hash(a.image.blob)
        if int(a.shape_type)==9:
            data['ends']=a._element.xpath('.//a:stCxn/@id | .//a:endCxn/@id')
            data['arrow']=a._element.xpath('.//a:tailEnd/@type')
        if int(a.shape_type)==6:data['members']=[s.name for s in a.shapes]
        data['box']=[round(t.pt,2) for t in (a.left,a.top,a.width,a.height)]
        if custom and (int(a.shape_type) in (6,9,5) or (int(a.shape_type)==1 and not data.get('text'))):
            data['graphic']=_graphic(a)
        result[k]=data
    return result

def expected(parts,variant):
    need=dict(edges=[],panels=[],comparisons=[],texts=[],regions=0,zooms=0)
    for i,b in enumerate(parts):
        d=b.data
        if b.kind=='native':
            if 'trajectory' in d:
                need.setdefault('trajectories',[]).append(dict(d['trajectory'],table=i==variant))
            need.setdefault('native',[]).extend(d['facts'].values())
            need['edges'].extend(d['edges'])
            for art in d['panels']:
                need['panels'].append(art.digest if hasattr(art,'digest') else _hash(Path(art).read_bytes()))
        if b.kind=='flow':
            cols=[[a] if isinstance(a,str) else a for a in d['columns']]
            if i==variant:
                count=max(map(len,cols))
                cols=[[a[j%len(a)] for j in range(count)] for a in cols]
            for a,c in zip(cols,cols[1:]):
                for j in range(max(len(a),len(c))):
                    need['edges'].append([a[j%len(a)],c[j%len(c)]])
        if b.kind=='network':
            for group in ('inputs','outputs'):
                for row in d[group]:
                    a,t,c=row[:3]
                    need['edges'].extend([[a,t],[t,c],[c,d['shared']] if group=='inputs' else [d['shared'],a]])
            need['texts'].extend(d['features'])
        if b.kind=='figures':
            for item in d['items']:
                need['texts'].append(item[0])
                if len(item)>2 and item[2]:need['texts'].append(item[2])
                need['panels'].append(item[1].digest if hasattr(item[1],'digest') else _hash(Path(item[1]).read_bytes()))
                need['regions']+=int(len(item)>3)
        if b.kind=='focus':need['zooms']+=len(d['regions'])
        if b.kind=='rows':
            need['texts'].extend(d['fields'])
            for row in d['records']:need['texts'].extend(map(str,row))
        if b.kind=='compare':
            need['texts'].extend(d['notes'])
            for j,m in enumerate(d['metrics'],1):
                need['texts'].append(m[0])
                need['comparisons'].append(dict(table=i==variant,cats=[r[0] for r in d['records']],
                  series=[[model,*[r[j][k] for r in d['records']]] for k,model in enumerate(d['models'])],digits=d['digits']))
    return need

def validate_expected(shapes,need):
    from collections import Counter
    for sid,(purpose,style) in need.get('purposes',{}).items():
        if not shapes.get(sid,{}).get('name','').startswith(style+'_'):
            raise ValueError(f'对象 {sid} 的 {purpose} 与实际题签不一致')
    pairs=[]; texts=[]; pictures=[]
    for obj in shapes.values():
        if obj.get('ends'):
            pairs.append(tuple(shapes[t]['text'] for t in obj['ends']))
        if 'text' in obj:texts.append(obj['text'].replace('\n',''))
        texts.extend(obj.get('cells',[]))
        if 'image' in obj:pictures.append(obj['image'])
    if need.get('native') or need.get('outline'):
        import re
        def clean(text):return ''.join(str(text).split())
        visible=set()
        for obj in shapes.values():
            if obj['name'].startswith(('source_','heading_','lead_')):continue
            visible.update(clean(t) for t in obj.get('cells',[]))
            raw=clean(obj.get('text',''))
            if raw:
                visible.add(raw)
                # Never split decimals, qualifiers, commas, fragments or formulas.
                if obj['name'].startswith(('body_','short_body_','local_result_')):
                    visible.update(q for q in re.split(r'(?<=[。！？])',raw)
                                   if len(q)>=5 and q.endswith(('。','！','？')))
            if need.get('native') and obj.get('formula'):visible.add(clean(obj['formula']))
        for value in need.get('native',()):
            if not clean(value) or clean(value) not in visible:raise ValueError('正文缺少原生证据 '+value)
        for ref in need.get('outline',()):
            for value in ref['evidence']:
                if not clean(value) or clean(value) not in visible:
                    raise ValueError(f"提纲 {ref['topic']} 缺少正文证据：{value}")
    expected,actual=Counter(map(tuple,need['edges'])),Counter(pairs)
    if actual!=expected:
        diff='，'.join(f'{name} {list(d.elements())}' for name,d in
                      [('缺少',expected-actual),('多出',actual-expected)] if d)
        tip='。在 native 的 edges 中按实际含义声明每条连接的起止文字，核对绘制与声明' if need.get('native') else ''
        raise ValueError('成稿分支端点与输入关系不一致，'+diff+tip)
    if Counter(need['panels'])-Counter(pictures):raise ValueError('缺少来源图块')
    for t in need['texts']:
        if t.replace('\n','') not in texts:raise ValueError('缺少对应项 '+t)
    for cmp in need['comparisons']:
        if cmp['table']:
            n=cmp['digits']
            cats=[['对象',*[s[0] for s in cmp['series']],'差值']]
            for label,a,b in zip(cmp['cats'],*[s[1:] for s in cmp['series']]):
                from decimal import Decimal
                cats.append([label,f'{a:.{n}f}',f'{b:.{n}f}',f'{Decimal(str(b))-Decimal(str(a)):+.{n}f}'])
            if not any(o.get('cells')==sum(cats,[]) for o in shapes.values()):raise ValueError('对照表缺少对象或读数')
        elif not any(o.get('series')==cmp['series'] and o.get('categories')==cmp['cats'] for o in shapes.values()):
            raise ValueError('图表的类别或系列与原始比较不一致')

def capture(slide,s,fact,priority,require):
    shapes=objects(slide,custom=bool(require.get('native')))
    _anchored_lines(slide,require.get('divider_groups'),shapes)
    verify_curves(slide,require)
    validate_expected(shapes,require)
    return dict(title=s['title'],claim=s['claim'],source=s['source'],series=s['series'],fixed=s['fixed'],
                anchor=s['condition'],priority=priority,fact=fact,kinds=[b.kind for b in s['parts']],objects=shapes,required=require)

def _anchored_lines(slide,groups,objects):
    """Hash a registered divider relative to its groups. Preserve absolute boxes in the stored plan."""
    if not groups:return
    from copy import deepcopy
    from evidence_parts import divider_center
    from lxml import etree
    lookup={a.shape_id:a for a in slide.shapes}
    for key,g in groups.items():
        a=lookup[int(key)]
        axis=g['axis']
        if (a.name!='auto_divider_'+key or int(a.shape_type)!=9 or axis not in ('x','y')
                or a.rotation or (a.width if axis=='x' else a.height) or not g['before'] or not g['after']
                or a.shape_id in g['before']+g['after'] or set(g['before']) & set(g['after'])):
            raise ValueError(f'{key} 分隔线身份或分组不符')
        center=divider_center(lookup,a,g)
        actual=a.left if axis=='x' else a.top
        if abs(actual-center)>1:raise ValueError(f'{key} 分隔线未跟随两组内容居中')
        # Encode the declared axis and membership in place of its absolute offset.
        # This copy never reaches the presentation. Every other XML attribute stays bound.
        xml=deepcopy(a._element)
        off,=xml.xpath('./p:spPr/a:xfrm/a:off')
        off.set(axis,json.dumps(g,sort_keys=True,separators=(',',':')))
        objects[key]['graphic']=_hash(etree.tostring(xml,method='c14n',exclusive=True))


def verify(slide,record):
    current=objects(slide,True,bool(record['required'].get('native')))
    groups=record['required'].get('divider_groups',{})
    try:_anchored_lines(slide,groups,current)
    except (ValueError,KeyError,TypeError,AttributeError) as exc:return [f'分隔关系错误 {exc}']
    verify_curves(slide,record["required"])
    validate_expected(current,record["required"])
    errors=[]
    for key,expected in record['objects'].items():
        obj=current.get(key)
        if not obj:
            errors.append('缺少对象 '+key)
            continue
        for field in expected:
            if field!='box' and expected[field]!=obj.get(field):errors.append(f'{key} {field} 与制作依据不符')
        indices=[0,2] if obj.get('text') and not obj['name'].startswith(('dark_','pale_')) else range(4)
        if key in groups:
            # Its moving coordinate was checked above to one native unit (1/12700 pt).
            indices=(1,2,3) if groups[key]['axis']=='x' else (0,2,3)
        if any(abs(expected['box'][j]-obj['box'][j])>2 for j in indices):errors.append(f'{key} 对应位置已变')
        if obj.get('ends') and (len(obj['ends'])!=2 or obj['arrow']!=['triangle']):errors.append(f'{key} 连接缺失')
    return errors
