"""为本地论文、报告和补充材料建立图表位置索引。只给回查线索，不代替原文。"""
from pathlib import Path
import argparse
import json
import re
from hashlib import sha256
from unicodedata import normalize


CAP=re.compile(
    r'^(?:(?:supplementary|supporting|extended\s+data|appendix|supp\.?)\s*)?'
    r'(?:fig(?:ure)?\.?|tab(?:le)?\.?|scheme|(?:补充|附)?[图表])\s*'
    r'(?:[A-Z附]\s*)?(?:\d+(?:[.\-–]\d+)*|[IVX]+)(?=[\s|.。、:,：\-–—)a-z\u4e00-\u9fff]|$)',re.I)
COMPARISON=re.compile(r'\b(?:compar\w*|baseline\w*|benchmark\w*|ablation\w*|control\w*|'
    r'competing|previous\w*|published|versus|vs\.?|trade[- ]?off\w*|state.of.the.art|sensitivity|'
    r'failure\w*|limitation\w*|adverse|uncertaint\w*|negative\s+results?)\b|'
    r'基线|对照|对比|比较|消融|权衡|负结果|失效|适用范围|敏感性|不确定|已有研究',re.I)


def clean(s):
    return ' '.join(normalize('NFKC',s).replace('\u00ad','').split())


def expression(term):
    q=clean(term)
    if not q:raise ValueError('检索词不能为空')
    # Preserve case for unit prefixes. Prevent matching 5 inside 15 or 0.5.
    before=r'(?<![\d.+\-−])' if q[0].isdigit() else ''
    after=r'(?!\d|\.\d)' if q[-1].isdigit() else ''
    token=r'\s*'.join(re.escape(k) for k in q.split())
    return re.compile(before+token+after)


def nearby(page,terms):
    """Locate the densest group of query terms in display space. Never infer table membership."""
    import pymupdf as pdf
    from collections import Counter
    import math
    raw=[];angles=Counter()
    for block in page.get_text('dict',flags=0)['blocks']:
        for line in block.get('lines',[]):
            s=clean(''.join(span['text'] for span in line['spans']))
            if not s:continue
            words={w for w,pattern in terms.items() if pattern.search(s)}
            raw.append((pdf.Rect(line['bbox']),s,words))
            if words:
                dx,dy=line.get('dir',(1,0))
                if max(abs(dx),abs(dy))>.998:
                    angles[round(-math.degrees(math.atan2(dy,dx))/90)*90%360]+=len(words)
    prior=page.rotation
    rotation=angles.most_common(1)[0][0] if angles else prior
    try:
        if rotation!=prior:page.set_rotation(rotation)
        canvas,transform=page.rect,page.rotation_matrix
    finally:
        if page.rotation!=prior:page.set_rotation(prior)
    lines=[((box*transform)&canvas,s,words) for box,s,words in raw]
    lines=[v for v in lines if not v[0].is_empty]
    anchors=[v for v in lines if v[2]]
    if not anchors:return None
    def center(v):return (v[0].y0+v[0].y1)/2
    from bisect import bisect_left,bisect_right
    anchors.sort(key=center)
    axis=list(map(center,anchors))
    def group(a):
        y=center(a)
        band=min(canvas.height*.03,max(4,a[0].height*.94))
        local=anchors[bisect_left(axis,y-band):bisect_right(axis,y+band)]
        words=set().union(*(v[2] for v in local))
        return (len(words),len(a[2]),-len(local),-y),local,words
    _,local,words=max(map(group,anchors),key=lambda group:group[0])
    bounds=(min(v[0].y0 for v in local),max(v[0].y1 for v in local))
    y=(bounds[0]+bounds[1])/2
    height=min(canvas.height,canvas.width*.46)
    top=max(0,min(canvas.height-height,y-height/2))
    # When the nearest PDF baseline is a few points away, do not slice through it.
    for delta in [0,-2,2,-4,4,-6,6,-8,8,-10,10]:
        t=top+delta
        if 0<=t<=canvas.height-height and not any(
            a[0].y0<edge<a[0].y1 for a in lines for edge in (t,t+height)):
            top=t
            break
    # Keep adjacent baselines separate even when a merged cell is centred between two numbers.
    near=sorted((v for v in lines if bounds[0]-16<=center(v)<=bounds[1]+16),
                key=lambda v:(center(v),v[0].x0))
    rows=[]
    for v in near:
        if not rows or abs(center(v)-rows[-1][0])>min(3,v[0].height*.32):
            rows.append((center(v),[]))
        rows[-1][1].append(v)
    return dict(words=[w for w in terms if w in words],bounds=list(bounds),
                clip=[0,top,canvas.width,top+height],display_rotation=rotation,original_rotation=prior,
                lines=[dict(y=round(h,1),text=' | '.join(v[1] for v in sorted(row,key=lambda v:v[0].x0))) for h,row in rows])


def proof(report,file,limit=14):
    """Write a local reading aid with full-page and contextual renders. Do not package it."""
    import pymupdf as pdf
    items=[(n,d,r) for n,d in enumerate(report['documents'],1) for r in d['matches']]
    if not items:raise ValueError('未命中可读取的原页，未写定位册。换检索词或查看扫描页。')
    take=sorted(items,key=lambda x:(-len((x[2].get('near') or {}).get('words',[])),-len(x[2]['hits']),x[0],x[2]['page']))[:limit]
    ink=(.09,.18,.27);color=(0,.38,.37);grey=(.26,.35,.4)
    def label(p,x,y,s,sz=15,col=ink,limit=1325):
        def width(t):
            return sum(pdf.get_text_length(piece,fontname='helv' if piece.isascii() else 'china-s',fontsize=sz)
                       for piece in re.findall(r'[\x20-\x7e]+|[^\x20-\x7e]+',t))
        if x+width(s)>limit:
            s=s[:80]
            while s and x+width(s+'...')>limit:s=s[:-1]
            s+='...'
        for part in re.findall(r'[\x20-\x7e]+|[^\x20-\x7e]+',s):
            face='helv' if part.isascii() else 'china-s'
            p.insert_text((x,y),part,fontname=face,fontsize=sz,color=col)
            x+=pdf.get_text_length(part,fontname=face,fontsize=sz)
    def copyview(p,src,area,x,y,mw,mh):
        k=min(mw/area.width,mh/area.height)
        target=pdf.Rect(x,y,x+k*area.width,y+k*area.height)
        pix=src.get_pixmap(clip=area,matrix=pdf.Matrix(2.1*k,2.1*k),alpha=False)
        p.insert_image(target,stream=pix.tobytes('png'))
        return target,k
    with pdf.open() as out:
        for i,(num,d,r) in enumerate(take,1):
            raw=Path(d['file']).read_bytes()
            if sha256(raw).hexdigest()!=d['sha256']:raise ValueError('索引后原件发生变化，重新检索')
            with pdf.open(stream=raw,filetype='pdf') as doc:
                page=doc[r['page']-1]
                p=out.new_page(width=1360,height=775)
                label(p,32,38,'原文核查',20,color)
                label(p,154,37,f"PDF {num}   /   p. {r['page']}   /   SHA-256 {d['sha256'][:16]}",16,grey)
                label(p,570,38,Path(d['file']).name,15,limit=1182)
                label(p,1210,37,f'{i:02}    /    {len(take):02}',16,grey)
                p.draw_line((32,57),(1328,57),color=(.72,.8,.82))
                group=r.get('near')
                if group and group['display_rotation']!=page.rotation:
                    page.set_rotation(group['display_rotation'])
                    label(p,705,98,'按命中文字方向转正',14,grey)
                whole,z=copyview(p,page,page.rect,32,79,420,621)
                p.draw_rect(whole,color=(.70,.76,.77),width=.6)
                if group:
                    zone=pdf.Rect(group['clip'])
                    label(p,492,99,'原页相邻区域',22,ink)
                    label(p,997,98,f"邻近命中 {len(group['words'])} / {len(report['query'])} 项",16,color)
                    target,k=copyview(p,page,zone,492,128,836,395)
                    p.draw_rect(target,color=(.81,.85,.87),width=.5)
                    p.draw_line((whole.x1+6,whole.y0+zone.y0*z),(whole.x1+6,whole.y0+zone.y1*z),color=color,width=4)
                    y0,y1=group['bounds']
                    p.draw_line((target.x0-6,target.y0+(y0-zone.y0)*k),(target.x0-6,target.y0+(y1-zone.y0)*k),color=color,width=4)
                else:
                    label(p,492,143,'仅在拼接的页文本中命中，请查左侧整页和原文件。',18)
                words=group['words'] if group else []
                for j,(title,values) in enumerate([
                    ('邻近区域出现',words),('仅在该页其他位置检出',[q for q in r['hits'] if q not in words]),
                    ('本页文本未检出',[q for q in report['query'] if q not in r['hits']])]):
                    y=565+47*j
                    p.draw_line((492,y-27),(1328,y-27),color=(.85,.89,.9))
                    label(p,492,y,title,17,color if j==0 else grey)
                    value='  /  '.join(values) or '—'
                    label(p,715,y,value,19,ink)
                p.draw_line((32,719),(1328,719),color=(.72,.8,.82))
                label(p,32,750,'绿色线标示放大区和命中高度。该区域可能跨栏、跨组或共享表头，须核对原图。图片与扫描页可能漏检。仅供查阅。',14,grey)
        data=out.tobytes(garbage=3,deflate=True)
    if file is None:return data
    with Path(file).open('xb') as dest:dest.write(data)

def inspect_pdf(path,terms,*,regions=False):
    import pymupdf as pdf
    raw=path.read_bytes()
    item=dict(file=str(path),sha256=sha256(raw).hexdigest(),pages=0,thin_text=[],matches=[])
    with pdf.open(stream=raw,filetype='pdf') as doc:
        if not doc.is_pdf or doc.needs_pass:raise ValueError(f'须用可读取的 PDF 副本 {path}')
        item['pages']=len(doc)
        for i,p in enumerate(doc,1):
            blocks=[clean(b[4]) for b in p.get_text('blocks') if b[6]==0 and b[4].strip()]
            page=' '.join(blocks)
            if len(page)<70:item['thin_text'].append(i)
            caps=[]
            for k,b in enumerate(blocks):
                m=CAP.match(b)
                if not m:continue
                title=b
                if k+1<len(blocks) and len(title)<65 and not CAP.match(blocks[k+1]):
                    title+=' '+blocks[k+1]
                title=title[:176].strip()
                if title in [t['text'] for t in caps]:continue
                caps.append(dict(text=title,comparison=bool(COMPARISON.search(title)),
                                 table=bool(re.search(r'tab|表',m.group(),re.I))))
            hits={}
            for word,pattern in terms.items():
                match=pattern.search(page)
                if match:
                    hits[word]=page[max(0,match.start()-58):match.end()+76]
            if hits or (not terms and caps):
                entry=dict(page=i,captions=caps,hits=hits)
                if hits and (regions or len(terms)>1):entry['near']=nearby(p,terms)
                item['matches'].append(entry)
    return item


def locate(files,query=(),*,regions=False):
    terms={word:expression(word) for word in query}
    docs=[inspect_pdf(Path(p),terms,regions=regions) for p in files]
    return dict(query=list(terms),documents=docs,
        limits='仅按可提取文字定位，可能命中正文引用或遗漏合并单元、跨页、图片、公式。页号是 PDF 实体序号。'
               '同页出现不说明同一行或同一实验。须查看原页、轴、图例、表头、脚注和原始条件。')


def summary(report,limit=14):
    ordered=[]
    query=report['query']
    for i,d in enumerate(report['documents'],1):
        print(f"[{i}] {d['file']}    {d['pages']} 页")
        if d['thin_text']:
            print('  这些页可提取文字很少，先看整页图',d['thin_text'][:28],
                  '等' if len(d['thin_text'])>28 else '')
        for row in d['matches']:
            page=row['page']
            if query:
                title=next((c['text'][:92] for c in row['captions'] if c['table']),'')
                near=row.get('near')
                if near:
                    group=' / '.join(near['words'])
                    lines='\n'.join(f"  y={line['y']:.1f}  {line['text'][:140]}" for line in near['lines'][:7])
                    ordered.append(((-len(near['words']),-len(row['hits']),i,page),f'[{i}] 第 {page} 页  {title}\n  邻近命中 {group}，下列是物理行位置。先核列头和分组。\n'+lines))
                    continue
                snippets=[f'  {q} …{s}…' for q,s in row['hits'].items()]
                ordered.append(((0,-len(snippets),i,page),f'[{i}] 第 {page} 页  {title}\n'+'\n'.join(snippets)))
            else:
                for c in row['captions']:
                    priority=0 if c['comparison'] else 1 if c['table'] else 2
                    label=('比较线索','表','图')[priority]
                    ordered.append(((priority,i,page),f"[{i}] 第 {page} 页  {label}  {c['text'][:112]}"))
    if not ordered:
        print('未命中。换用原文术语或图表中的数值，扫描件直接查原页。')
    for _,line in sorted(ordered,key=lambda z:z[0])[:limit]:print(line)
    if len(ordered)>limit:print('另有',len(ordered)-limit,'处。增大 --limit 或用 --out 写全量索引。')
    print(report['limits'])


def main(argv=None):
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pdf',type=Path,nargs='+')
    ap.add_argument('--find','-q',action='append',default=[],help='按原文大小写，可重复。命中更多词的页排在前面。')
    ap.add_argument('--limit',type=int,default=14,help='终端最多列出多少处')
    ap.add_argument('--out',type=Path,help='另存全量索引，不覆盖已有文件')
    ap.add_argument('--proof',type=Path,help='配合 -q 生成只供回查的原页与邻近行 PDF，按邻近词数优先，保留原列。')
    args=ap.parse_args(argv)
    if args.proof and not args.find:ap.error('--proof 需要至少一个 -q 检索词')
    if args.proof and args.proof.suffix.lower()!='.pdf':ap.error('--proof 输出文件请用 .pdf')
    if args.proof and args.proof.exists():ap.error('定位册已存在，换一个文件名')
    if args.out and args.proof and args.out.resolve()==args.proof.resolve():ap.error('索引与定位册必须分别命名')
    if args.limit<1:ap.error('数量须为正数')
    try:
        if args.out and (args.out.exists() or args.out.is_symlink()):
            raise ValueError('索引已经存在，请换新文件名')
        report=locate(args.pdf,args.find,regions=bool(args.proof))
        payload=[]
        if args.proof:
            payload.append((args.proof,proof(report,None,args.limit)))
        if args.out:
            payload.append((args.out,json.dumps(report,ensure_ascii=False,indent=2).encode('utf8')))
        if payload:
            from run import write_outputs
            write_outputs(payload)
        if args.proof:print('另存原页与邻近行定位册',args.proof)
        summary(report,args.limit)
    except (OSError,ValueError,RuntimeError,ImportError) as exc:
        ap.error(f'核对 PDF 路径、可读性和输出文件名。{exc}')
    return 0


# The same routes support a short paper scan and manual selection on non-PDF material.
ROUTES={
 'effects':('一个过程与并列后果','核事件、发生位置及每条结果。只有原文支持同一方向才分支，其他限制另列。','studio.path_effects','studio.flow','studio.Sketch'),
 'focus':('一图多处','先看总图再逐处比。只有多个局部难辨且上下分离时才用 focus_stack，否则单点用 zoom_pair、已清楚用 shared_evidence。','research_layout.focus_stack','research_layout.zoom_pair','studio.shared_evidence'),
 'aligned':('共用横轴','核对同一自变量、方向和位置后，用共轴折线说明转折或台阶。定量判断回到原图。','diagrams.aligned_traces','studio.annotated'),
 'sketch':('定义或局部变化','先核原句。固定参照物和坐标，用 Sketch 复制后只改目标部位；一个结构有多个读数时用 annotated。注明示意和来源。','studio.Sketch','studio.annotated','studio.evidence_band'),
 'dense':('多项逐行核对','每行保留对象、局部差异和对应解释。按最长项分行高，同画布小图等大。','studio.correspondence','studio.shared_evidence'),
 'background':('背景与缺口','在同一对象上比较已有做法能看到什么、遗漏什么，落到需要的证据。','studio.evidence_band','studio.correspondence'),
 'strategy':('研究思路','先找共享材料、条件和目标。并行问题共用主图，各自产出分开。只有真实依赖才连线。','studio.shared_evidence','studio.flow'),
 'mechanism':('机制解释','分开观察、假说和判别证据。共同变化只支持关联，指出替代解释与未做的对照。','studio.shared_evidence','evidence_parts.mechanism_pair'),
 'contribution':('创新与边界','按同一参照逐行对照已有局限、具体改动和新增能力。没有先例核验只称贡献。','studio.correspondence','studio.matched_evidence'),
 'match':('同一对象有多幅图和读数','先核对象名、方向、尺度和统计范围。图中个例与总体结果分开标注。对不齐就取消配对。',
          'studio.matched_evidence','research_layout.column_readings'),
 'compare':('基准、分组、消融或反向比较','固定参照与单位，先看总体再找反向子组。阶段与对象不要互换。精确查值用表，趋势用共轴图。',
            'visual_data.contrast','studio.Page.table','evidence_parts.paired_bars'),
 'detail':('全貌、局部、尺度或异常','留总图定位，保留尺度和图例，局部大到能判读。只需指认时直接框选。',
           'research_layout.zoom_pair','studio.locate_region'),
 'process':('步骤、模块或输入输出','沿实际传递画分支和汇合，旁边另排操作或验证。并列实验不接箭头。',
            'studio.flow','studio.linked_sections','studio.stages'),
 'test':('一个解释对应多种检验','主证据跨组保留，验证与对照按同一观察量排列。区分预测和实测，保留不支持解释的结果。',
         'studio.linked_sections','studio.evidence_band','evidence_parts.mechanism_pair'),
 'state':('条件交叉或对象轮换','固定对象所在行列，状态与数值分开。缺测不能当零。','evidence_parts.category_grid','evidence_parts.comparison_matrix'),
 'uncertainty':('范围、误差或阈值','区分标准差、置信区间和样本范围。不同口径不要共用误差棒。','evidence_parts.interval_plot','evidence_parts.threshold_plot'),
 'text':('原句、定义、案例或公式','保留适用前提，原句旁放解释和例外，符号对回各项定义。','evidence_parts.note_rows','research_layout.equation_reading')
}

def visual_decision(caption):
    """Return a provisional relation and the supporting excerpt. Never infer crops."""
    rules=[
      ('aligned',r'kink|change.point|转折点|折点|拐点|突变点',r'slope|step\b|plateau|斜率|台阶|平台','哪两条关系在同一位置同时变化？优先对齐横轴，避免切成两个互不相连的局部。'),
      ('focus',r'during|before|after|状态|之前|之后|过程中|处理前后|加载前后',r'reverse|opposite|before.+after|反向|逆向|相反|之前.+之后|前后','同一对象在两个状态中哪里变化？先核是否同位置、同尺度，再决定是否需局部放大。'),
      ('focus',r'insets?|magnif|enlarg|局部|放大',r'\([a-z]\).+\([a-z]\)|regions|areas|区域|两处','不同选区是否都需要总图定位？只保留能改变判断的细节。'),
      ('process',r'feedback|returned to|反馈|回流',r'test|experiment|validat|验证|实验','哪项验证返回上游？核对回流对象再画箭头。'),
      ('sketch',r'schematic|illustration|示意',r'surface|interface|layers?|表面|界面|分层','反应或变化发生在哪里？原有结构清楚时保留原图，只标作用位置。')]
    found=[]
    for route,a,b,question in rules:
        u,v=(re.search(k,caption,re.I) for k in (a,b))
        if u and v:
            if route in ('focus','aligned') and re.search(r'不同(?:样本|试样|对象|尺度|横轴|时间基准)|不可(?:直接)?比|different (?:specimens|samples|subjects|scales|time bases|x.axes)|not (?:directly )?comparable',caption,re.I):
                continue
            spans=sorted((max(0,m.start()-28),min(len(caption),m.end()+40)) for m in (u,v))
            (l,r),(a,b)=spans
            excerpt=caption[l:max(r,b)] if a<=r else caption[l:r]+' … '+caption[a:b]
            if not any(t[0]==route for t in found):found.append((route,question,excerpt))
    return found

def scan_paper(path,focus=None):
    """Find caption candidates and their independent mentions. Never join studies by adjacency."""
    import pymupdf
    ref=re.compile(r'(?<![A-Za-z])(fig(?:ure)?\.?|tab(?:le)?\.?|图|表)\s*([sS]?\d+(?:[.\-]\d+)*)(?!\d)',re.I)
    def key(m):
        return ('表' if m[1].lower().startswith(('t','表')) else '图')+m[2].upper()
    entries={}
    citations=[]
    anchors={}
    def tags(t):
        words=re.findall(r"(?<![A-Za-z0-9])[A-Za-z][A-Za-z0-9_+-]{2,}|[\u4e00-\u9fff]{2,10}",t)
        return {v for v in words if (sum(c.isupper() for c in v)>=2 or
                any(c.isdigit() for c in v) or ord(v[0])>255) and v not in {'RGB','PDF','平均值','方法','模型','结果','对照','实验'}}
    with pymupdf.open(path) as doc:
        for n,page in enumerate(doc,1):
            blocks=[clean(b[4]) for b in page.get_text('blocks') if b[6]==0]
            for idx,t in enumerate(blocks):
                m=ref.match(t)
                if m and re.match(r'\s*[:.、。]|\s+[A-Z\u4e00-\u9fff]|^[\u4e00-\u9fff]',t[m.end():]):
                    label=key(m)
                    entries.setdefault(label,[]).append((n,t[:1800]))
                    region=blocks[idx+1:idx+13] if label.startswith('表') else blocks[:idx][::-1][:6]
                    local=[]
                    for part in region:
                        if CAP.match(part) or len(part)>320 and not re.search(r'\d[.]\d+.*\d[.]\d+',part):break
                        local.append(part)
                    anchors[(label,n)]=tags(" ".join(local))
                    continue
                keys=list(dict.fromkeys(key(k) for k in ref.finditer(t)))
                if keys:citations.append((n,keys,t))
    for label,items in entries.items():
        refs=[(n,ks,t) for n,ks,t in citations if label in ks]
        if focus and not any(focus.casefold() in t.casefold() for t in [label]+[t for n,t in items]+[t for n,ks,t in refs]):continue
        for n,caption in items:
            other=sorted({k for _,ks,_ in refs for k in ks if k!=label and k in entries})
            text=caption.lower()
            if re.search(r'uncertaint|confidence interval|error bar|误差棒|置信区间',text):task='uncertainty'
            elif re.search(r'pipeline|workflow|architecture|network structure|framework|flowchart|流程|架构|网络结构',text):task='process'
            elif re.search(r'cross-validation|confusion matri|split[s ]|division of|混淆矩阵|划分',text):task='state'
            elif label.startswith('表'):task='compare'
            elif re.search(r'visual|qualitative|示例|可视化|图像',text):task='match'
            elif re.search(r'zoom|detail|localiz|magnif|局部|放大',text):task='detail'
            elif COMPARISON.search(caption):task='compare'
            else:task=None
            decision=visual_decision(caption) if label.startswith('图') and len(items)==1 else []
            if decision and task is None:task=decision[0][0]
            overlaps=[]
            for (target,pg),names in anchors.items():
                if target[0]==label[0]:continue
                common=anchors[label,n]&names
                if len(common)>=2:overlaps.append((len(common),target,pg,sorted(common)))
            links=[f"{k}(p{pg}) 共现 {', '.join(names[:5])}" for _,k,pg,names in sorted(overlaps,reverse=True)[:2]]
            yield dict(decision=decision,shared=links,label=label,page=n,title=caption,mentions=sorted(set(k for k,_,_ in refs)),
                       related=other,route=task,ambiguous=len(items)>1)


PROSE={
 'sketch':r'\b(?:intercept|radius|radii|slope|angle|contours?|boundar(?:y|ies)|polygon[s]?|cross.section|schematic|missing objects|parallel to|perpendicular to)\b|截距|半径|夹角|轮廓|边界|剖面|漏标|平行于|垂直于',
 'background':r'\b(?:limited by|difficult to|remains? (?:a |an )?challenge|cannot|unable to|lack of|insufficient)\b|仍难|尚缺|受限于|难以|缺乏',
 'strategy':r'\b(?:to address|in order to|to this end|to investigate|to examine|(?:divided|split) into|(?:sets?|samples?|groups?) (?:are|were) (?:split|divided)|(?:two|three|four) (?:tasks|stages|experiments)|we (?:designed|evaluated|tested|compared|varied))\b|为了解决|为此|为了验证|针对上述|分为.{1,5}(?:组|阶段|步骤)|划分为',
 'mechanism':r'\b(?:hypothes\w+|attributed to|may (?:be|result|explain)|because|main reason|due to|could explain)\b|推测|可能由于|归因于|原因在于|假设',
 'contribution':r'\b(?:we (?:propose|present|introduce|develop|construct|built|release)\w*|our contributions?|unlike previous|novel\b)\b|本文提出|本研究构建|主要贡献|首次提出'
}

def prose_candidates(path,focus=None):
    """Surface sentences for inspection, not judgments about causality or originality."""
    import pymupdf
    with pymupdf.open(path) as doc:
        for n,page in enumerate(doc,1):
            for block in page.get_text('blocks'):
                if block[6] or CAP.match(clean(block[4])):continue
                text=clean(re.sub(r'(?<=[a-z])-\s*\n(?=[a-z])','',block[4]))
                if focus and focus.lower() not in text.lower():continue
                for sent in re.split(r'(?<=[!?。！？])\s*|(?<=\.)\s+(?=[A-Z])',text):
                    if len(sent)<14 or sent.startswith('['):continue
                    for name,pat in PROSE.items():
                        m=re.search(pat,sent,re.I)
                        if m:
                            if name=='sketch' and len(sent)>166:
                                hits=list(re.finditer(pat,sent,re.I))
                                m=max(hits,key=lambda h:sum(h.start()<=k.start()<h.start()+145 for k in hits))
                            start=max(0,m.start()-(20 if name=='sketch' else 58))
                            yield name,n,('…' if start else '')+sent[start:start+166]+('…' if len(sent)>start+166 else '')

def show_prose(path,focus=None,task=None):
    picks={}
    for key,n,s in prose_candidates(path,focus):
        if task and task!=key:continue
        signal=bool(re.search(r'Fig(?:ure)?[. ]|Table |图\s*\d|表\s*\d',s,re.I))
        strong=bool(re.search(r'main reason|we (?:conclude|hypothes|propos|test|present)|attributed to|limited by|to this end|主要原因|本研究|归因于',s,re.I))
        score=2*signal+2*strong+int(bool(re.search('\\d',s)))
        if key=='sketch':
            score+=4*len(set(re.findall(PROSE[key],s.lower()))-{'schematic'})
        if key=='sketch' and re.search(r'\b(?:parallel|circle|intercept|radius|polygon|missing objects|defined|perpendicular)\b|平行|垂直|定义|漏标',s,re.I):
            score+=5
        if key=='strategy' and re.search(r'\b(?:divided|split|designed|compared|varied|tested|stages|experiments|tasks)\b|分为|划分|对照',s,re.I):
            score+=4
        bucket=picks.setdefault(key,{})
        if n not in bucket or score>bucket[n][0]:bucket[n]=(score,s)
    if picks:print('正文候选，仅供回查。前后文可能限定对象、否定结论或转述他人。')
    for key in PROSE:
        if key not in picks:continue
        parts=sorted(picks[key].items(),key=lambda v:-v[1][0])
        print(key,' · '.join(ROUTES[key]))
        for n,(_,t) in (parts[:5] if task else parts[:1]):print(f'  p{n} {t}')
        if len(parts)>1:print('  相关页',sorted(picks[key]))
    if task and not picks:print('未识别明确句式，请查原文上下文。',*ROUTES[task])

def design_scan(path,focus=None):
    import pymupdf
    from reading import show,proposals
    best={}
    with pymupdf.open(path) as doc:
        for n,page in enumerate(doc,1):
            for b in page.get_text('blocks'):
                if b[6] or CAP.match(clean(b[4])) or len(b[4])<60 or (focus and focus.casefold() not in b[4].casefold()):continue
                for row in proposals(b[4]):
                    key=tuple(a[0] for a in row['items'])
                    best.setdefault(key,(n,row['quote']))
    for key in sorted(best,key=len,reverse=True)[:3]:
        n,quote=best[key]
        print('正文关系候选 p',n)
        show(quote,1)
    show_prose(path,focus)
    rows=list(scan_paper(path,focus))
    print('PDF 实体页。以下是图注和正文引用候选，须回看实图。共引不等于可合并，方向、样本与统计范围由制作者确认。')
    used=[]
    for row in rows:
        route=row['route']
        if route and route not in used:used.append(route)
        related=' 同段提到 '+','.join(row['related']) if row['related'] else ''
        print(f"p{row['page']} {row['title'][:92]}  引用页{row['mentions']}{related}  {route or '查看原图判别'}"+(' 编号重复，核版本' if row['ambiguous'] else ''))

        for route,question,excerpt in row['decision']:
            if route not in used:used.append(route)
            print('  待核',route,question,'依据片段',re.sub(r'[\x00-\x1f]',' ',excerpt))
        if len(row['decision'])>1:
            print('  组合前核实次要关系是否承接主图的输出。若是，主图保留并在下方交代用途；否则按问题拆开。')
        if row['shared']:
            print('  查 match，核对邻近标签：'+' / '.join(row['shared']))
    if not rows:print('未定位可用图注。查看原页或扫描图，按证据关系运行 design --task。')
    for k in used:print(k,' · '.join(ROUTES[k]))
    print('若同一方法同时有样例和结果表，查 match。其他材料运行 design --task 选关系，或 design --api 查具体参数。')


if __name__=='__main__':
    raise SystemExit(main())


