"""Freeze a rendered draft and check that the delivered deck is the reviewed one."""
import argparse,json,shutil
from pathlib import Path
from file_records import digest

def read(p):
    return json.loads(p.read_text('utf-8-sig'))

def snapshot(folder,deck):
    report=read(folder/'report.json')
    if report['delivery']['status']!='READY' or report['delivery']['errors'] or report['alerts']:
        raise ValueError('先解决技术验收错误')
    if digest(deck)!=report['sha256'] or not report.get('pdf_sha256'):
        raise ValueError('演示稿与渲染报告不一致')
    pdf=folder/Path(report['file']).with_suffix('.pdf').name
    if digest(pdf)!=report['pdf_sha256']:raise ValueError('渲染 PDF 已变化')
    return {'sha256':digest(deck),'pages':{f'{i:02}.png':digest(folder/f'{i:02}.png') for i in range(1,report['pages']+1)}}

def check(folder):
    record=read(folder/'version.json')
    if digest(folder/'deck.pptx')!=record['sha256'] or any(digest(folder/'images'/n)!=h for n,h in record['pages'].items()):
        raise ValueError('审阅副本发生变化，重新冻结')
    if record.get('roles') and digest(folder/'roles.md')!=record['roles']:
        raise ValueError('题签职责清单发生变化')
    if record.get('attention') and digest(folder/'attention.md')!=record['attention']:
        raise ValueError('构图提示发生变化')
    return record

def feedback(root):
    """Keep original reviewer findings, without a second hand-written issue list."""
    import re
    issues={}
    for prefix,name in [('A','first.md'),('B','findings.md')]:
        lines=(root/name).read_text('utf-8-sig').splitlines()
        marked=[line.strip() for line in lines if line.strip()]
        if marked in (['!无'],['！无']):continue
        if not marked:raise ValueError(name+' 缺评审的逐项定位，请原评审标记 !页码 类型 问题，确无问题写 !无')
        for i,line in enumerate(marked,1):
            m=re.fullmatch(r'[!！]([1-9]\d*)\s+(图源|构图|文字|顺序|标注)\s+(.+)',line)
            if not m:raise ValueError(name+' 无效问题行 '+line)
            issues[prefix+str(i)]=[int(m[1]),m[2],m[3]]
    return issues

def evidence(slide):
    from hashlib import sha256
    from PIL import Image
    from io import BytesIO
    images=[];layout=[];words=[];marks=[]
    for a in slide.shapes:
        if a.top is None or a.top.pt>509:continue
        if a.has_text_frame and a.text.strip():words.append(''.join(a.text.split()))
        if a.has_table:words.extend(c.text for c in a.table.iter_cells())
        kind=int(a.shape_type)
        if kind==13:
            try:
                with Image.open(BytesIO(a.image.blob)) as im:
                    ident=sha256(im.convert('RGB').tobytes()).hexdigest()
            except OSError:
                ident=a.image.sha1
            images.append((ident,tuple(round(x,4) for x in (a.crop_left,a.crop_top,a.crop_right,a.crop_bottom))))
        if a.top.pt<105 or a.top.pt>509:continue
        # Ignore object IDs, colors, automatic text height and minor fitting shifts.
        shape=a._element.xpath('./p:spPr/a:prstGeom/@prst')
        box=(kind,str(shape),*(round(v.pt/12) for v in (a.left,a.top,a.width)),0 if kind==17 else round(a.height.pt/12))
        layout.append(box)
        if kind in (1,5,9,6):marks.append((box,round(a.left.pt),round(a.top.pt),round(a.width.pt),round(a.height.pt)))
    return {'图源':sorted(images),'构图':sorted(layout),'文字':words,'标注':sorted(marks)}

def match_pages(before,after):
    from difflib import SequenceMatcher
    def score(a,b):
        x,y=a['文字'],b['文字']
        return (bool(x and y and x[0]==y[0]),SequenceMatcher(None,''.join(x),''.join(y),autojunk=False).ratio())
    return {n:max(after,key=lambda m:score(item,after[m])) for n,item in before.items()}

def local_frame(old,new,a,b,i,j,problem):
    """For text overflow compare the identified frame, even if only the copy changed."""
    import re
    from PIL import Image,ImageChops
    from template_guard import PROFILE
    if not re.search('溢出|越出|越界|超出|截断|挤出',problem):return None
    def clean(t):return ''.join(t.split())
    quote=re.search('「([^」]+)」',problem)
    summary=PROFILE['paper_opening']['native_objects']['paper_summary']
    strip=re.search('灰色?条|灰底|结论条',problem)
    if not quote and not strip:return None
    def match(shape):
        if not shape.has_text_frame:return False
        if strip:
            return shape.name==summary or shape.name.startswith('summary_label')
        return quote and clean(quote[1]) in clean(shape.text)
    source=[x for x in a.slides[i-1].shapes if match(x)]
    if len(source)!=1:return ''
    x=source[0]
    targets=[y for y in b.slides[j-1].shapes if y.has_text_frame and y.name==x.name]
    if len(targets)!=1:return ''
    y=targets[0]
    if (x._element.xml==y._element.xml or not y.text.strip() or y.width<=0 or y.height<=0
            or y._element.xpath('./p:nvSpPr/p:cNvPr/@hidden') in (['1'],['true'])):return ''
    if not (0<=y.left<b.slide_width and 0<=y.top<b.slide_height):return ''
    with Image.open(old/'images'/f'{i:02}.png') as p, Image.open(new/'images'/f'{j:02}.png') as q:
        if p.size!=q.size:return ''
        def crop(im,doc,obj):
            u,v=im.width/doc.slide_width,im.height/doc.slide_height
            return im.crop(tuple(round(z) for z in (obj.left*u,obj.top*v,
                            (obj.left+obj.width)*u,(obj.top+obj.height)*v))).convert('RGB')
        left,right=crop(p,a,x),crop(q,b,y)
        if left.size!=right.size:left=left.resize(right.size)
        if not ImageChops.difference(left,right).getbbox():return ''
    return clean(y.text)

def compare(old,new,issues):
    from pptx import Presentation
    a,b=(Presentation(p/'deck.pptx') for p in (old,new))
    def pages(doc):
        return {n:evidence(s) for n,s in enumerate(doc.slides,1)}
    before,after=pages(a),pages(b)
    mapping=match_pages(before,after)
    results={}
    for code,(n,kind,problem) in issues.items():
        if n not in before:raise ValueError(f'{code} 首稿没有第{n}页')
        m=mapping[n]
        changed=(any((k-n)*(v-m)<0 for k,v in mapping.items()) if kind=='顺序'
                 else before[n][kind]!=after[m][kind])
        same_title=any(v['文字'][:1]==before[n]['文字'][:1] for v in after.values())
        results[code]=dict(original=n,current=m,kind=kind,problem=problem,changed=changed,same_title=same_title)
        if kind=='构图':
            parts=[p.strip() for p in problem.split('；') if p.strip()]
            frames=[local_frame(old,new,a,b,n,m,p) for p in parts]
            if any(t is not None for t in frames):
                results[code]['frames']=frames
                results[code]['layout_changed']=changed
                results[code]['changed']=all(changed if t is None else bool(t) for t in frames)
    return results

def alternative(old,new,row,why):
    """Check an explicit, localized correction. Never infer resolution from a page hash."""
    import re
    from pptx import Presentation
    from PIL import Image,ImageChops
    from deck_review import cover_fields
    mode=why.split()[0]
    problem=row['problem']
    # Physical defects cannot be discharged by a caption or source attribution.
    routes={
        '填位':('构图',r'占位|空白栏|空栏'),
        '公式':('标注',r'公式|下标|上标|算式'),
        '释图':('标注',r'指代|定义|对应|区分|含义|代表'),
        '归因':('图源',r'正文|出处|来源|归属'),
        '迁移':('顺序',r'移到|移至|移入|前移|后移|提前|挪到'),
        '衔接':('顺序',r'过渡|衔接|引回|转回|承接|承上启下'),
    }
    if mode not in routes:return False
    kind,hint=routes[mode]
    if row['kind']!=kind or not re.search(hint,problem):return False
    if re.search('裁剪|裁图|重裁|裁去|裁掉|遮挡|错位|端点|引线|就近标|图中标|放大|溢出|重排',problem):return False
    i,j=row['original'],row['current']
    a,b=Presentation(old/'deck.pptx'),Presentation(new/'deck.pptx')
    def clean(x):return ''.join(x.split())
    def entries(doc,n):
        if not 1<=n<=len(doc.slides):return []
        return [(s,clean(s.text)) for s in doc.slides[n-1].shapes if s.has_text_frame
                and s.text.strip() and s.width>0 and s.height>0 and s.left>=0 and s.top>=0
                and s.left+s.width<=doc.slide_width+12700 and s.top<doc.slide_height
                and s._element.xpath('./p:nvSpPr/p:cNvPr/@hidden') not in (['1'],['true'])]
    def delta(p,q,quote):
        hits=[s for s,t in entries(b,q) if quote in t]
        if len(hits)!=1 or any(quote in t for _,t in entries(a,p)):return None
        s=hits[0]
        with Image.open(old/'images'/f'{p:02}.png') as x, Image.open(new/'images'/f'{q:02}.png') as y:
            if x.size!=y.size:return None
            u,v=y.width/b.slide_width,y.height/b.slide_height
            box=tuple(round(t) for t in (s.left*u,s.top*v,(s.left+s.width)*u,(s.top+s.height)*v))
            if ImageChops.difference(x.crop(box).convert('RGB'),y.crop(box).convert('RGB')).getbbox():return s
    def related(t):
        return any(x in clean(problem).replace('_','') for x in re.findall(r'(?=([\wμ]{2}))',t))
    quotes=[clean(t) for t in re.findall('「([^」]+)」',why)]
    if not quotes or any(len(t)<4 for t in quotes):return False
    if mode=='填位':
        if i!=1 or j!=1:return False
        fields=cover_fields(a.slides[0]) & cover_fields(b.slides[0])
        empty={s.name for s in a.slides[0].shapes if s.name in fields and not s.text.strip()}
        return all((s:=delta(i,j,t)) is not None and s.name in empty for t in quotes)
    if mode in ('迁移','衔接'):
        dest=re.search(r'第(\d+)页「',why)
        if not dest or len(quotes)!=3 or clean(why[dest.end():].split('」')[0])!=quotes[2]:return False
        k=int(dest[1])
        if k==j or not 1<=k<=len(b.slides):return False
        from_text,to_text,there=quotes
        if not any(from_text in t for _,t in entries(a,i)) or not related(there):return False
        if mode=='迁移':
            requested=re.search(r'(?:移到|移至|移入)第?(\d+)页',problem)
            if requested and int(requested[1])!=k:return False
            return (related(from_text) and not any(from_text in t for _,t in entries(b,j))
                    and delta(i,j,to_text) is not None and any(there in t for _,t in entries(b,k)))
        if k!=j+1 or i>=len(a.slides):return False
        return (any(to_text in t for _,t in entries(b,j)) and
                (s:=delta(i+1,k,there)) is not None and s.top<.25*b.slide_height)
    if not all(related(t) for t in quotes):return False
    hits=[delta(i,j,t) for t in quotes]
    if any(s is None for s in hits):return False
    if mode=='公式':
        return all(re.search('[=≈∝≤≥]',t) and s.top<.92*b.slide_height for s,t in zip(hits,quotes))
    if not evidence(b.slides[j-1])['图源']:return False
    if mode=='释图' and re.search('分别|各组|两支|多组|不同样品',problem):
        # A collective name alone does not distinguish the members.
        if not any(re.search(r'分别|对应|[（(].+?[）)].+[（(].+?[）)]',t) for t in quotes):return False
    if mode=='归因':
        return (len(hits)>=2 and any(s.top<.2*b.slide_height for s in hits)
                and any(s.top>=.2*b.slide_height and re.search('正文|原文|文献|作者|出处',t)
                        for s,t in zip(hits,quotes)))
    return (any(s.top>=.2*b.slide_height and s.top<.92*b.slide_height for s in hits)
            and all(re.search('对应|表示|分别|代表|区分|为|比|[（(]|即|指',t) for t in quotes))

def text_change(old,new,problem,reason):
    """Check quoted edits or an issue term actually added/removed, ignoring reordering."""
    import re
    def changed(q):
        return any(q in s for s in old)!=any(q in s for s in new)
    quotes=[''.join(q.split()) for q in re.findall('「([^」]+)」',reason)]
    if quotes:return any(len(q)>=2 and changed(q) for q in quotes)
    return any(term in problem and changed(term) for term in re.findall(r'(?=(\w\w))',reason))

def close_issues(folder,state,lines):
    import re
    issues=feedback(folder.parent)
    lock=folder.parent/'review-baseline.json'
    if lock.is_file():
        baseline=read(lock)
        if baseline['issues']!=issues or baseline['sha256']!=state.get('before',state['sha256']):
            raise ValueError('首次送审稿或原评审问题发生变化，不能丢弃待解决项')
    if state.get('feedback')!=issues and (issues or state.get('feedback')):
        raise ValueError('原评审问题未随修订稿冻结或发生变化，请用 --previous 指向首稿')
    if not issues:return
    origin=folder.parent/state['origin']
    if check(origin)['sha256']!=state['before']:raise ValueError('首次送审稿不匹配')
    results=compare(origin,folder,issues)
    from pptx import Presentation
    before,after=(Presentation(p/'deck.pptx').slides for p in (origin,folder))
    errors=[]
    for key,row in results.items():
        replies=[l for l in lines if l.split()[:1]==[key]]
        m=re.fullmatch(r'\S+\s+(已改|误报|已删|已合并)\s+(\d+)\s+(.+)',replies[0]) if len(replies)==1 else None
        msg=f"{key} 首稿第{row['original']}页 {row['problem']}"
        if not m:errors.append(msg+' 缺逐项复核');continue
        action,target,why=m.groups()
        target=int(target)
        parts=[p.strip() for p in row['problem'].split('；') if p.strip()]
        reasons=[r.strip() for r in why.split('；')] if len(parts)>1 else [why.strip()]
        if not parts or not why.strip():
            errors.append(msg+' 缺复核内容')
            continue
        if len(parts)>1 and (len(reasons)!=len(parts) or len(set(reasons))!=len(parts) or not all(x.strip() for x in reasons)):
            errors.append(msg+' 需按原意见逐点说明实图证据，未解决部分退回')
            continue
        if action=='已删':
            if target or row['same_title'] or len(state['pages'])>=len(check(origin)['pages']):
                errors.append(msg+' 仍能找到原主题或未减页，请核对删除记录')
            continue
        if f'{target:02}.png' not in state['pages']:errors.append(msg+' 修订页不存在');continue
        if action in ('误报','已合并'):
            visible=evidence(after[target-1])['文字']
            if not all(any(''.join(q.split()) and ''.join(q.split()) in v
                           for q in re.findall('「([^」]+)」',r) for v in visible) for r in reasons):
                errors.append(msg+' 需引用当前页可核对的原文')
                continue
        if action=='误报':
            original=evidence(before[row['original']-1])['文字']
            if target!=row['current'] or not all('依据' in r and any(
                    len(q)>=2 and any(q in t for t in original) and any(q in t for t in visible)
                    for q in (''.join(x.split()) for x in re.findall('「([^」]+)」',r))) for r in reasons):
                errors.append(msg+' 需原评审指出对应页并引用反证依据')
            continue
        if action=='已合并':
            if row['same_title'] or '「' not in why or '」' not in why:
                errors.append(msg+' 需原评审核对原主题已合并并引用去向')
            continue
        if target!=row['current']:
            errors.append(msg+f" 主题匹配到第{row['current']}页，请核对是否改错页")
            continue
        for idx,(problem,reason) in enumerate(zip(parts,reasons)):
            frame=row['frames'][idx] if 'frames' in row else None
            if frame is not None:
                quotes=[''.join(t.split()) for t in re.findall('「([^」]+)」',reason)]
                if not any(len(t)>=4 and t in frame for t in quotes):
                    errors.append(msg+' 原文本框未见局部修订或缺少该框引文，需核对边界与留白')
                if re.search('主体|主次|重心|重排|图幅',problem) and (not row['layout_changed'] or not re.search('主体|主次|重心|重排|图幅',reason)):
                    errors.append(msg+' 缺整页构图变化或相应的主次说明，局部修正不能替代主体重排')
                continue
            if not row.get('layout_changed',row['changed']) or reason.split()[0] in ('填位','公式','释图','归因','迁移','衔接'):
                if not alternative(origin,folder,dict(row,problem=problem),reason):
                    errors.append(msg+' 对应的'+row['kind']+'未变或替代证据不符，需原评审核对或退回')
                    break
            elif row['kind']=='文字':
                old=evidence(before[row['original']-1])['文字']
                new=evidence(after[target-1])['文字']
                if not text_change(old,new,problem,reason):
                    errors.append(msg+' 需指出该处实际增删或替换的文字')
                    break
    if errors:raise ValueError('\n'.join(errors))

def freeze(qa,folder,previous=None):
    from package_release import check_review_source
    check_review_source(__file__)
    deck=qa/Path(read(qa/'report.json')['file']).name
    state=snapshot(qa,deck)
    from proof import layout_for
    plans=layout_for(deck,[])
    roles=[]
    for n,v in plans.items():
        record=v.get('research',{})
        for sid,(purpose,kind) in record.get('required',{}).get('purposes',{}).items():
            text=record['objects'][sid]['text']
            title=' '.join(text.split())
            roles.append(f'第{n}页  {title}  {purpose} → {kind}')
    if previous:
        if previous.resolve().parent!=folder.resolve().parent:raise ValueError('首稿和修订稿放在同一评审目录下')
        old=check(previous)
        if old.get('origin'):
            previous=previous.parent/old['origin']
            old=check(previous)
        state['origin']=previous.name
        state['feedback']=feedback(folder.parent)
        lock=folder.parent/'review-baseline.json'
        baseline=dict(sha256=old['sha256'],issues=state['feedback'])
        if lock.exists() and read(lock)!=baseline:
            raise ValueError('首稿或原评审问题发生变化，复用首次送审记录')
        state['before']=old['sha256']
        state['changed']=[n for n in sorted(old['pages'].keys()|state['pages'].keys()) if old['pages'].get(n)!=state['pages'].get(n)]
        print('按实体页码比较，增删页需再按主题核对',state['changed'])
        if not state['changed']:print('画面未变，不能将备注修改当作构图修改。')
    folder.mkdir(parents=True,exist_ok=False)
    (folder/'images').mkdir()
    plan=qa/'review-plan.json'
    if plan.exists():
        review=read(plan)
        if review.get('sha256')!=state['sha256']:raise ValueError('复核提示与实稿不匹配')
        from deck_review import visual_errors
        watch=dict(review.get('layout_watch',{}))
        visual_errors(deck,review.get('pages',{}),watch=watch)
        cues=[f"第{'、'.join(map(str,ids))}页  {kind}" for kind,ids in watch.items()]
        if cues:
            (folder/'attention.md').write_text('\n'.join(cues),'utf8')
            state['attention']=digest(folder/'attention.md')
            print('对证时复看',*cues,sep='\n')
    if roles:
        (folder/'roles.md').write_text('\n'.join(roles),'utf8')
        state['roles']=digest(folder/'roles.md')
    shutil.copyfile(deck,folder/'deck.pptx')
    for n in state['pages']:shutil.copyfile(qa/n,folder/'images'/n)
    if previous:
        results=compare(previous,folder,state['feedback'])
        for key,row in results.items():
            print(key,row['original'],'→',row['current'],row['kind'],'有变化，需看图' if row['changed'] else '原类未变，核实替代证据或退回',row['problem'])
        if not lock.exists():
            with lock.open('x',encoding='utf8') as f:json.dump(baseline,f,ensure_ascii=False,indent=2)
        (folder/'compare.json').write_text(json.dumps(results,ensure_ascii=False,indent=2),'utf8')
    (folder/'version.json').write_text(json.dumps(state,indent=2),'utf8')
    print('给盲读者的目录', (folder/'images').resolve(),'版本',check(folder)['sha256'])

def review_evidence(folder,lines,deck):
    import re
    from pptx import Presentation
    def clean(text):
        return ''.join(text.split())
    def words(shapes):
        for a in shapes:
            if a.has_text_frame:yield clean(a.text)
            if a.has_table:
                for cell in a.table.iter_cells():yield clean(cell.text)
            if int(a.shape_type)==6:yield from words(a.shapes)
    for name in ('first.md','findings.md'):
        file=folder.parent/name
        if not file.is_file() or not file.read_text('utf-8-sig').strip():
            raise ValueError('缺整稿复核记录 '+str(file))
    slides=Presentation(deck).slides
    seen=set()
    for title in ('主线','画面','表达'):
        text=' '.join(line.strip() for line in lines if line.strip().startswith(title))
        ids={int(n) for n in re.findall(r'第\s*(\d+)\s*页',text)}
        if not ids or min(ids)<1 or max(ids)>len(slides):
            raise ValueError(title+'复核需要实际页码和具体读图结果，如第6页')
        seen.update(ids)
        if title=='画面' and (folder/'roles.md').is_file():
            roles=(folder/'roles.md').read_text('utf8').splitlines()
            quotes=re.findall('「([^」]+)」',text)
            if not any(line.startswith(f'第{n}页  ') and clean(q)==clean(line.split('  ',2)[1])
                       for n in ids for line in roles for q in quotes):
                raise ValueError('画面复核请引用该页实际题签「原文」并核对它的职责')
        if title=='表达':
            quotes=re.findall('「([^」]+)」',text)
            if not any(len(clean(q))>=4 and clean(q) in v for n in ids for v in words(slides[n-1].shapes) for q in quotes):
                raise ValueError('表达复核请用「」引用所列页面的可编辑原句')
    if len(slides)>1 and len(seen)<2:raise ValueError('整稿复核需涉及相互关联的不同页面')

def verify(folder,final,deck):
    from package_release import check_review_source
    check_review_source(__file__)
    state=check(folder)
    result=snapshot(final,deck)
    if result['sha256']!=state['sha256'] or result['pages']!=state['pages']:
        raise ValueError('终检文件或画面与复核版本不一致，重查变化页')
    note=(folder/'verdict.md').read_text('utf-8-sig').strip()
    lines=note.splitlines()
    if len(lines)<2 or lines[0].strip() not in ('PASS '+state['sha256'],'SELF '+state['sha256']):
        raise ValueError('复核未完成或版本不符')
    close_issues(folder,state,lines[1:])
    review_evidence(folder,lines[1:],deck)
    print('核对的是版本与结论记录，非自动质量评分',lines[0])

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    sub=parser.add_subparsers(dest='action',required=True)
    for method,fields in [(freeze,'qa folder'),(verify,'folder final deck')]:
        cmd=sub.add_parser(method.__name__)
        for name in fields.split():cmd.add_argument(name,type=Path)
        if method==freeze:cmd.add_argument('--previous',type=Path)
    args=vars(parser.parse_args())
    globals()[args.pop('action')](**args)
