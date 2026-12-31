"""Resolve scientific relations and page roles once, before rendering."""
from pathlib import Path

# Structure, required fields, optional fields, group count.
GRAMMAR = {
    'stages': ('flow', (), ('image','handoff'), (2,4)),
    'targets': ('locate', ('image',), (), (2,3)),
    'groups': ('parallel', (), ('common',), (2,3)),
    'compose': ('parallel', (), (), None),
    'measurements': ('rows', (), (), (2,3)),
    'comparison': ('rows', ('condition',), ('emphasis',), (2,3)),
    'readings': ('focus', ('image','caption','metric','notes'), (), (2,2)),
    'chart': ('focus', ('condition',), ('digits','reference','emphasis'), None),
    'matrix': ('focus', (), ('emphasis',), None),
    'figure': ('focus', ('caption',), ('interpretation',), None),
    'sequence': ('focus', ('series','axes'), ('shared_axes',), None),
}

def resolve(e):
    d=e['content']
    keys=set(d)&GRAMMAR.keys()
    if len(keys)!=1:
        raise ValueError('每项 content 给一种完整证据关系，见 references/native_story.md')
    k=keys.pop()
    role,required,optional,count=GRAMMAR[k]
    extra=set(d)-{*required,*optional,k,'condition','summary'}
    if extra:raise ValueError(f'{k} 不接受 {sorted(extra)}，不可丢弃证据或指定画布参数')
    for field in (k,*required):
        if not d.get(field):raise ValueError(f'{k} 缺 {field}')
    v=d[k]
    if count:
        lo,hi=count
        if not isinstance(v,list) or not lo<=len(v)<=hi:raise ValueError(f'{k} 需要 {lo}–{hi} 组')
    if k=='compose':
        leaves=list(regions(v))
        if len(leaves)<2:raise ValueError('单组用原有关系')
        bars=[a for a,_ in leaves if 'bars' in a]
        if len(bars)>1 or bool(bars)!=bool(e.get('points')):raise ValueError('一组柱图对应一份 points')
        if bars:
            from visual_data import category_data
            category_data(e['points'])
        if 'rows' in v:role='rows'
        elif sum('image' in a or 'bars' in a for a,_ in leaves)==1:role='focus'
    if k=='groups' and d.get('common') and len(v)!=2:raise ValueError('共享双栏用两组')
    if k=='measurements':
        if any(not isinstance(row,list) or len(row)!=5 for row in v):raise ValueError('测量项需对象、工况、图、量名和读数')
        double=isinstance(v[0][-2],list)
        for row in v:
            metric,value=row[-2:]
            if double:
                if metric!=v[0][-2] or len(metric)!=2 or not isinstance(value,list) or len(value)!=2:
                    raise ValueError('双指标须同量同序并有两项读数，不可比时分开讲')
            elif not all(isinstance(s,str) and s.strip() for s in (metric,value)):
                raise ValueError('单指标须写明量名和读数，不能混用双指标')
    if k=='matrix' and (len(v)<2 or len(v[0])<2 or any(len(row)!=len(v[0]) for row in v)):
        raise ValueError('矩阵需完整列头、行名与等长各行')
    if k=='chart':
        from visual_data import category_data
        if v!='bars':raise ValueError('chart 仅用于分类柱图，连续曲线用 sequence')
        category_data(e.get('points',[]))
    if k=='sequence' and 'shared_axes' in d:
        if type(d['shared_axes'])!=bool:raise ValueError('shared_axes 为布尔值')
        if d['shared_axes']:
            if len(d['series']) not in (2,3):raise ValueError('共轴对照需两至三组')
            role='parallel'
    if k=='sequence' and v not in ('trend','scatter'):raise ValueError('sequence 用 trend 或 scatter')
    if k=='stages' and bool(d.get('image'))==bool(d.get('handoff')):
        raise ValueError('流程交接给过程图或传递说明之一')
    if k=='groups' and d.get('common'):role='shared'
    return k,role

def art(base,name):
    if isinstance(name,str):return (base/name,base/name,None)
    return base/name['image'],base/name['original'],name['panel']

def pictures(k,d):
    v=d[k]
    if k=='compose':return [a['image'] for a,_ in regions(v) if 'image' in a]
    if k=='groups':return [r[1] for r in v]
    if k=='measurements':return [r[2] for r in v]
    if k=='figure':return [v]
    return [d['image']] if 'image' in d else []

def measurement_layout(kind, values, role, ratios):
    # Narrow panels lose almost half their available height in stacked rows.
    if kind=='measurements' and len(values)==2 and max(ratios)<1.65 and values[0][-2]==values[1][-2]:
        return 'parallel'
    return role

def regions(node,box=(0,0,892,375)):
    """Partition a common reading area. No absolute coordinates in author input."""
    from math import isfinite
    if not isinstance(node,dict):raise ValueError('分区须为对象')
    fields={'cols':{'weights'},'rows':{'weights'},'image':{'title','finding','note','highlight','frame'},
            'bars':{'digits'},'notes':set(),'process':set(),'facts':set()}
    keys=fields.keys() & node.keys()
    if len(keys)!=1:raise ValueError('每个局部给一个分区方向或一种部件')
    k=keys.pop()
    v=node[k]
    if not v or set(node)-fields[k]-{k}:raise ValueError('检查分区字段 '+k)
    if k not in ('cols','rows'):
        if k=='image':
            if (node.get('highlight')) and not node.get('note'):raise ValueError('强调需配说明')
        elif k=='bars':
            if not isinstance(v,str):raise ValueError('bars 写量名与单位')
        elif not isinstance(v,list) or not 2<=len(v)<=4 or any(len(r)!=2 for r in v):
            raise ValueError(k+' 用两至四对文字')
        yield node,box
        return
    i=int(k=='rows')
    weights=node.get('weights',[1]*len(v))
    if len(v)<2 or len(weights)!=len(v) or not all(type(t) in (int,float) and isfinite(t) and t>0 for t in weights):
        raise ValueError('检查分区数量与正权重是否对应，每层至少两区')
    gap=16 if i else 20
    area=list(box)
    available=box[i+2]-gap*(len(v)-1)
    for child,t in zip(v,weights):
        area[i+2]=available*t/sum(weights)
        if min(area[2:])<=0:raise ValueError('局部过小，调整证据组合或权重')
        yield from regions(child,tuple(area))
        area[i]+=area[i+2]+gap
