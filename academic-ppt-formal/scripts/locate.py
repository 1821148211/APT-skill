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


# Explicit lookup only. Captions do not select a layout.
# The same table serves readers and the design command.
ROUTES={key:(purpose,*names.split()) for key,purpose,names in re.findall(
    r'^\|([a-z_]+)\|([^|\n]+)\|([^|\n]+)\|$',
    (Path(__file__).resolve().parents[1]/'references/native_workflow.md').read_text('utf8'),re.M)}

def _caption_blocks(page,ref):
    """Recover two side-by-side captions merged into a single PDF block; leave ambiguous text intact."""
    import pymupdf
    text=page.get_textpage(flags=pymupdf.TEXTFLAGS_BLOCKS)
    words=None
    for block in text.extractBLOCKS():
        if block[6]!=0:continue
        original=clean(block[4])
        if ref.match(original) and len(list(ref.finditer(original)))>1:
            if words is None:words=text.extractWORDS()
            parts=_caption_columns([a for a in words if a[5]==block[5]],ref)
            if parts:
                yield from parts
                continue
        yield original


def _caption_columns(words,ref):
    """Require two headings at one height, independent repeated margins and no crossing glyphs."""
    from itertools import groupby
    starts=[]
    for _,line in groupby(words,key=lambda a:a[6]):
        row=list(line)
        raw=' '.join(v[4] for v in row)
        label=ref.match(raw)
        if label and re.match(r'\s*[:.、。]',raw[label.end():]):
            starts.append((row[0][0],row[0][1],label[0]))
    if len(starts)!=2:return
    (x,y,a),(u,v,b)=sorted(starts)
    if a==b or u-x<65 or abs(y-v)>2 or min(w[1] for w in words)<min(y,v)-2:return
    left=[w for w in words if w[0]<u-1]
    right=[w for w in words if w[0]>=u-1]
    if not left or not right or max(w[2] for w in left)>u+.5:return
    result=[]
    for col,margin in ((left,x),(right,u)):
        if not any(abs(w[0]-margin)<1 and w[1]>max(y,v)+4 for w in col):return
        result.append(clean(' '.join(w[4] for w in col)))
    if all(ref.match(t) for t in result):return result


def scan_paper(path,focus=None):
    """Find caption candidates and their independent mentions. Never join studies by adjacency."""
    import pymupdf
    ref=re.compile(r'(?<![A-Za-z])(fig(?:ure)?\.?|tab(?:le)?\.?|图|表)\s*([sS]?\d+(?:[.\-]\d+)*)(?!\d)',re.I)
    def key(m):
        return ('表' if m[1].lower().startswith(('t','表')) else '图')+m[2].upper()
    entries={}
    citations=[]
    with pymupdf.open(path) as doc:
        for n,page in enumerate(doc,1):
            blocks=_caption_blocks(page,ref)
            for t in blocks:
                m=ref.match(t)
                if m and re.match(r'\s*[:.、。]|\s+[A-Z\u4e00-\u9fff]|^[\u4e00-\u9fff]',t[m.end():]):
                    label=key(m)
                    entries.setdefault(label,[]).append((n,t[:1800]))
                    continue
                keys=list(dict.fromkeys(key(k) for k in ref.finditer(t)))
                if keys:citations.append((n,keys,t))
    for label,items in entries.items():
        refs=[(n,ks,t) for n,ks,t in citations if label in ks]
        if focus and not any(focus.casefold() in t.casefold() for t in [label]+[t for n,t in items]+[t for n,ks,t in refs]):continue
        for n,caption in items:
            other=sorted({k for _,ks,_ in refs for k in ks if k!=label and k in entries})
            yield dict(label=label,page=n,title=caption,mentions=sorted(set(k for k,_,_ in refs)),
                       related=other,ambiguous=len(items)>1,route=None,decision=[],shared=[])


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
                            start=max(0,m.start()-58)
                            yield name,n,('…' if start else '')+sent[start:start+166]+('…' if len(sent)>start+166 else '')

def show_prose(path,focus=None,task=None):
    seen=set()
    for key,n,s in prose_candidates(path,focus):
        if (task and key!=task) or (key,n) in seen:continue
        print(f'{key} p{n} {s}')
        seen.add((key,n))
    if not seen:print('未匹配到原句，请查原文。')


def design_scan(path,focus=None):
    rows=list(scan_paper(path,focus))
    for row in rows:
        print(f"p{row['page']} {row['title'][:120]}  引用页{row['mentions']}",
              '编号重复，核对原页' if row['ambiguous'] else '')
    if not rows:print('未定位图注，请查看原页。')


if __name__=='__main__':
    raise SystemExit(main())
