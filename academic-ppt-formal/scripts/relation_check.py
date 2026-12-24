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
        src,dst=('0123456789+−-', '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁻') if shift>0 else ('0123456789','₀₁₂₃₄₅₆₇₈₉')
        return run.text.translate(str.maketrans(src,dst))
    return ''.join(symbol(r) for para in frame.paragraphs for r in para.runs).strip()

def _graphic(a):
    # Track connector direction, paths and group contents without relying on shape names.
    from lxml import etree
    return _hash(etree.tostring(a._element,method='c14n',exclusive=True))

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
            categories=[str(c.label) for c in a.chart.plots[0].categories]
            data.update(series=series,categories=categories)
            if workbook:
                book=load_workbook(BytesIO(a.chart.part.chart_workbook.xlsx_part.blob),read_only=True)
                cells=list(book.active.values)
                if [str(r[0]) for r in cells[1:]]!=categories or [list(row) for row in list(zip(*cells))[1:]]!=series:
                    raise ValueError(f'图表 {k} 的工作簿和图上数值不同')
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
    def chemical(v):
        return ''.join(v.split())
    if need.get('native'):
        seen={chemical(v) for a in shapes.values() if not a['name'].startswith(('source_','heading_','lead_'))
              for v in [a.get('text',''),a.get('formula',''),*a.get('cells',[])]}
        for v in need['native']:
            if not chemical(v) or chemical(v) not in seen:raise ValueError('正文缺少原生证据 '+v)
    if need.get('outline'):
        def clean(v):return chemical(str(v)) if need.get('native') else ''.join(str(v).split())
        native=set()
        for obj in shapes.values():
            if obj['name'].startswith('source_'):continue
            native.update(clean(v) for v in [obj.get('text',''),*obj.get('cells',[])])
            if need.get('native') and obj.get('formula'):native.add(clean(obj['formula']))
        for ref in need['outline']:
            for text in ref['evidence']:
                if clean(text) not in native:
                    raise ValueError(f"提纲 {ref['topic']} 缺少正文证据：{text}")
    if Counter(pairs)!=Counter(map(tuple,need['edges'])):raise ValueError(f'成稿分支端点与输入关系不一致，缺少 {Counter(map(tuple,need["edges"]))-Counter(pairs)}')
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
    validate_expected(shapes,require)
    return dict(title=s['title'],claim=s['claim'],source=s['source'],series=s['series'],fixed=s['fixed'],
                anchor=s['condition'],priority=priority,fact=fact,kinds=[b.kind for b in s['parts']],objects=shapes,required=require)

def topology(record):
    shapes=record['objects']
    edges=[]; parts={}
    for k,v in shapes.items():
        kind=v['kind']
        if v.get('ends'):
            u,w=[shapes[t] for t in v['ends']]
            edges.append((v['ends'][0],v['ends'][1],'横' if abs(u['box'][0]-w['box'][0])>abs(u['box'][1]-w['box'][1]) else '纵'))
        if kind in (3,13,19,6):parts.setdefault(str(kind),[]).append(v['box'])
    layout=[]
    for k,a in sorted(parts.items()):
        layout.append((k,len(a),len({round((y+h/2)/45) for x,y,w,h in a})))
    labels=[a for a in shapes.values() if a['name'].startswith('pale_label_')]
    ids={}
    edges=[(ids.setdefault(a,len(ids)),ids.setdefault(b,len(ids)),c) for a,b,c in edges]
    if 'native' in record['kinds']:
        from collections import Counter
        layout.append(sorted(Counter(v['kind'] for v in shapes.values() if 'graphic' in v).items()))
    return json.dumps([sorted(edges),layout,sum(v['name'].startswith('dark_label_') for v in shapes.values()),len(labels),len({round(a['box'][1]/24) for a in labels})],ensure_ascii=False)

def verify(slide,record):
    current=objects(slide,True,bool(record['required'].get('native')))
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
        if any(abs(expected['box'][j]-obj['box'][j])>2 for j in indices):errors.append(f'{key} 对应位置已变')
        if obj.get('ends') and (len(obj['ends'])!=2 or obj['arrow']!=['triangle']):errors.append(f'{key} 连接缺失')
    return errors
