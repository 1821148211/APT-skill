"""Freeze the actual images, keep the independent reading and export only that revision."""
import argparse, json, os, re, shutil
from pathlib import Path
from file_records import digest, load as read, dump, checked, record
from package_release import check_review_source

def identity():
    return os.environ.get('CODEX_THREAD_ID') or ''

def deck_for(qa):
    report=read(qa/'report.json')
    name=Path(report['file']).name
    if report.get('source_path'):return Path(report['source_path'])
    return qa/name if (qa/name).is_file() else qa.parent/name

def snapshot(qa,deck):
    report=read(qa/'report.json')
    if report.get('technical')!={'status':'READY','errors':[]} or report['alerts']:
        raise ValueError('技术检查未完成或有未解决问题')
    if digest(deck)!=report['sha256'] or digest(qa/deck.with_suffix('.pdf').name)!=report['pdf_sha256']:
        raise ValueError('实稿、报告与渲染 PDF 不一致')
    if report['images']!={f'{i:02}.png':digest(qa/f'{i:02}.png') for i in range(1,report['pages']+1)}:
        raise ValueError('放映画面与渲染记录不一致')
    from zipfile import ZipFile
    from xml.etree import ElementTree as ET
    from delivery_preflight import presentation_slide_parts
    with ZipFile(deck) as package:
        parts=presentation_slide_parts(package)
        hidden={n for n,p in enumerate(parts,1) if ET.fromstring(package.read(p)).get('show') in ('0','false')}
    if len(parts)!=report['pages'] or hidden!=set(map(int,report['hidden'])):
        raise ValueError('初检的页数或隐藏状态与实稿不符')
    visible={f'{i:02}.png' for i in range(1,report['pages']+1) if i not in hidden}
    if set(report['screen'])!=visible:raise ValueError('投影图与放映页码不符')
    if report.get('review_sha256') and digest(qa/'review-plan.json')!=report['review_sha256']:
        raise ValueError('复核提示与初检不符')
    if report['screen']!={p.name:digest(p) for p in (qa/'screen').glob('*.png')}:
        raise ValueError('缩图已变')
    layout=deck.with_suffix('.layout.json')
    stamp=digest(layout) if layout.is_file() else None
    if stamp!=report.get('layout_sha256'):raise ValueError('布局与初检不符')
    return dict(sha256=report['sha256'],pages=report['images'],screen=report['screen'],
                report=digest(qa/'report.json'),layout=stamp)

def check(folder):
    state=read(folder/'version.json')
    if digest(folder/'deck.pptx')!=state['sha256']:raise ValueError('冻结稿已变')
    for key,sub in [('pages','images'),('screen','screen')]:
        if state[key]!={p.name:digest(p) for p in (folder/sub).glob('*.png')}:
            raise ValueError('评审画面已变')
    for k in ('roles','attention','compare'):
        if k in state and digest(folder/(k+('.json' if k=='compare' else '.md')))!=state[k]:
            raise ValueError('复核附件已变')
    return state

def point_marks(chart):
    """Locate explicitly marked XY observations. Ignore colour, text, ids and values."""
    from pptx.oxml.ns import qn
    for j,series in enumerate(chart._chartSpace.xpath('.//c:scatterChart/c:ser')):
        def samples(tag):
            return {pt.get('idx') for branch in series.iter(qn(tag)) for pt in branch.iter(qn('c:pt'))
                    if pt.findtext(qn('c:v'))}
        available=samples('c:xVal') & samples('c:yVal')
        for obj in series.findall(qn('c:dPt')):
            idx=obj.find(qn('c:idx'))
            marker=obj.find(qn('c:marker'))
            if marker is None or idx is None or idx.get('val') not in available:continue
            symbol=marker.find(qn('c:symbol'))
            if symbol is None or symbol.get('val') in (None,'none'):continue
            yield j,idx.get('val'),symbol.get('val')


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
        if a.has_chart:
            pins=sorted(set(point_marks(a.chart)))
            if pins:marks.append((box,tuple(pins)))
        if kind in (1,5,9,6):marks.append((box,round(a.left.pt),round(a.top.pt),round(a.width.pt),round(a.height.pt)))
    summary=' '.join(a.text for a in slide.shapes if a.has_text_frame and a.name.startswith('summary_label_'))
    return {'图源':sorted(images),'构图':sorted(layout),'文字':words,'标注':sorted(marks),'收束':summary}

def match_pages(before,after):
    from difflib import SequenceMatcher
    # Equality of the first visible string was the primary sort key.
    # Keep insertion order for ties and the complete search for renamed pages.
    exact={}
    for m,row in after.items():
        words=row['文字']
        if words:exact.setdefault(words[0],[]).append(m)
    result={}
    for n,row in before.items():
        words=row['文字']
        matches=exact.get(words[0]) if words else None
        if matches and len(matches)==1:
            result[n]=matches[0]
            continue
        text=''.join(words)
        def similarity(m):
            return SequenceMatcher(None,text,''.join(after[m]['文字']),autojunk=False).ratio()
        result[n]=max(matches or after,key=similarity)
    return result


def diff(previous,folder,old,state):
    from pptx import Presentation
    def items(path):
        return {n:evidence(s) for n,s in enumerate(Presentation(path/'deck.pptx').slides,1)}
    before,after=items(previous),items(folder)
    mapping=match_pages(before,after)
    prior={i:row['收束'] for i,row in before.items() if row['收束'] and row['收束']!=after[mapping[i]]['收束']}
    return dict(previous_summary=prior,affected=[n for n in sorted(old['pages'].keys()|state['pages'].keys())
                          if old['pages'].get(n)!=state['pages'].get(n)],
                by_topic={i:dict(now=j,changes=[k for k in before[i] if before[i][k]!=after[j][k]],
                              image_changed=old['pages'][f'{i:02}.png']!=state['pages'][f'{j:02}.png'])
                          for i,j in mapping.items()})

def freeze(qa,folder,sources,previous=None):
    check_review_source(__file__)
    deck=deck_for(qa)
    state=snapshot(qa,deck)
    from proof import layout_for
    plans=layout_for(deck,[])
    full=[p['research']['required'] for p in plans.values() if p.get('research')]
    if any(v.get('trial') for v in full):raise ValueError('请使用正式稿，局部试排不能定稿')
    state.update(author=identity(),sources=[record(p,'原始材料') for p in sources])
    review=read(qa/'review-plan.json')
    if review['sha256']!=state['sha256']:raise ValueError('复核提示与实稿不匹配')
    if any(v.get('fact') and not plans.get(n,{}).get('research') for n,v in review.get('pages',{}).items()):
        raise ValueError('缺少整稿的布局记录，请找回同版 .layout.json')
    if not state['sources'] or {s for p in full for s in p.get('sources',[])}-{v['sha256'] for v in state['sources']}:
        raise ValueError('请提供本稿所依据的原始材料，不能只传提纲')
    if previous:
        old=check(previous)
        prior=decision(previous,old)
        state.update(previous=record(previous/'decision.json'),prior=prior['issues'])
        state['authors']=sorted((set(old.get('authors',[]))|{old.get('author',''),state['author']})-{''})
        state['prior_identity']=prior.get('independent_context',False)
    folder.mkdir(parents=True,exist_ok=False)
    for key,sub in [('pages','images'),('screen','screen')]:
        (folder/sub).mkdir()
        for name in state[key]:shutil.copyfile((qa if key=='pages' else qa/sub)/name,folder/sub/name)
    shutil.copyfile(deck,folder/'deck.pptx')
    if previous:
        changes=diff(previous,folder,old,state)
        dump(folder/'compare.json',changes)
        state['compare']=digest(folder/'compare.json')
        print('按原位置变化的页',changes['affected'],'调序或拆合时按主题核实。')
    from pptx import Presentation
    from reading import first_read,readback
    doc=Presentation(folder/'deck.pptx')
    roles=[]
    for n,v in plans.items():
        rec=v.get('research',{})
        titles={str(a.shape_id):a.text for a in doc.slides[int(n)-1].shapes if a.has_text_frame}
        for sid,(purpose,kind) in v.get('purposes',rec.get('required',{}).get('purposes',{})).items():
            title=titles.get(sid) or f'对象{sid}'
            roles.append(f"第{n}页 对象{sid} {title} {purpose} → {kind}")
    cues=[f"第{'、'.join(map(str,ids))}页 {kind}" for kind,ids in review.get('layout_watch',{}).items()]
    cues.extend(review.get('wording_watch',[]))
    if previous:
        for i,summary in changes['previous_summary'].items():
            j=changes['by_topic'][i]['now']
            cues.append(f'原第{i}页 → 按主题匹配到第{j}页。对照原收束「{summary}」核实关键比较是否仍能直接读出。')
    # Reopen the frozen deck even for older QA records. Never rely on an author's notes.
    cues.extend(readback(first_read(doc,plans)))
    report=read(qa/'report.json')
    for key in ('render_watch','style_watch'):
        cues.extend(f"第{row['slide']}页 {row['message']}" for row in report.get(key,[]))
    for row in report.get('content_review',[]):
        values=dict.fromkeys(v for item in row['candidates'] for v in item['unmatched'])
        cues.append(f"第{row['page']}页 备注读数未在可编辑正文找到，回原图核实 "+'、'.join(values))
    for key,lines in [('roles',roles),('attention',cues)]:
        if lines:
            path=folder/(key+'.md')
            path.write_text('\n'.join(lines),'utf8')
            state[key]=digest(path)
    dump(folder/'version.json',state)
    check(folder)
    print('复核变动、旧问题与关联页' if previous else '交独立评审先看 screen 再逐页看 images，盲读后再给原件和复核提示',folder.resolve())

AXES=('科学','完整','逻辑','视觉')
def parse(text,state):
    axes=set()
    issues=[]
    checked_pages=set()
    for line in text.splitlines():
        if not line.strip():continue
        parts=line.strip().split(maxsplit=3)
        if len(parts)!=4:raise ValueError('每项用 维度 通过或退回 页码 具体依据')
        axis,status,number,detail=parts
        if axis not in (*AXES,'复核') or status not in ('通过','退回'):
            raise ValueError('核对维度与判断 '+line)
        if not number.isdecimal() or int(number)<1:raise ValueError('使用实体页码')
        n=int(number)
        if axis=='复核':
            if n not in {v['page'] for v in state.get('prior',[])}:raise ValueError('复核按上轮问题页码')
            checked_pages.add(n)
        elif n>len(state['pages']):raise ValueError('超出当前稿页码')
        else:axes.add(axis)
        if status=='退回' and axis!='复核':
            issues.append(dict(page=n,axis=axis,detail=detail))
    if axes!=set(AXES):raise ValueError('缺少独立判断 '+str(set(AXES)-axes))
    if any(re.match(r'^复核\s+退回',s.strip()) for s in text.splitlines()) and not issues:raise ValueError('请在对应维度退回未解决项')
    if {v['page'] for v in state.get('prior',[])}-checked_pages:
        raise ValueError('上轮退回页尚未复核。未解决时在对应维度退回。')
    return issues

def reviewer(state):
    who=identity()
    if who and who in (state['author'],*state.get('authors',())):raise ValueError('制作者不能代评，请由独立评审直接运行')
    return who

def blind(folder,note):
    state=check(folder)
    who=reviewer(state)
    if 'previous' in state:raise ValueError('修订只复核实际变化与旧问题')
    text=note.read_text('utf-8-sig').strip()
    if not text:raise ValueError('未记录画面读出的依据')
    dump(folder/'blind.json',dict(version=digest(folder/'version.json'),reviewer=who,text=text))
    print('下一步对照用户要求、原件和样式表核实画面。复核提示',*[k+'.md' for k in ('attention','roles') if k in state])

def history(folder,state):
    if 'previous' in state:
        prior=checked(state['previous'],'前次退回与评语').parent
        if prior.resolve()==folder.resolve():raise ValueError('版本循环')
        old=decision(prior,check(prior))
        if state['prior']!=old['issues']:raise ValueError('与上轮意见不符')
        return old['reviewer']
    first=read(folder/'blind.json')
    if not first['text'] or first['version']!=digest(folder/'version.json'):
        raise ValueError('盲读与版本不匹配')
    return first['reviewer']

def judge(folder,note):
    state=check(folder)
    who=reviewer(state)
    prior=history(folder,state)
    if who!=prior:
        if 'previous' not in state:raise ValueError('由盲读评审继续对证')
        print('接续复核，保留前次意见和原评审记录。')
    for source in state['sources']:checked(source,'原始材料')
    text=note.read_text('utf-8-sig').strip()
    issues=parse(text,state)
    verified=bool(state['author'] and who and state.get('prior_identity',True))
    dump(folder/'decision.json',dict(version=digest(folder/'version.json'),reviewer=who,
         blind=None if 'previous' in state else digest(folder/'blind.json'),
         independent_context=verified,text=text,issues=issues))
    print('退回' if issues else '页面审定',issues)
    if not verified:print('宿主未提供独立上下文标识，需披露独立性未核实。')

def decision(folder,state):
    if not (folder/'decision.json').is_file():raise ValueError('未收到本版评审裁决')
    d=read(folder/'decision.json')
    prior=history(folder,state)
    if (d['version']!=digest(folder/'version.json')
        or d['independent_context']!=bool(state['author'] and d['reviewer'] and state.get('prior_identity',True))
        or (d['reviewer'] and d['reviewer'] in (state['author'],*state.get('authors',())))
        or ('previous' not in state and (d['reviewer']!=prior or d['blind']!=digest(folder/'blind.json')))
        or d['issues']!=parse(d['text'],state)):
        raise ValueError('评审记录与版本不符')
    return d

def verify(folder,qa,deck):
    check_review_source(__file__)
    state=check(folder)
    d=decision(folder,state)
    if d['issues']:raise ValueError('原评审已退回，请返工并按 --previous 复核')
    for item in state['sources']:checked(item,'原件')
    actual=snapshot(qa,deck)
    if actual['sha256']==state['sha256']:
        if any(state[k]!=v for k,v in actual.items()):raise ValueError('与冻结的技术记录不一致')
    else:
        notes=read(qa.parent/'notes-check.json')
        if (notes['source']!=state['sha256'] or notes['result']!=actual['sha256']
              or notes['changed_images'] or actual['pages']!=state['pages'] or actual['screen']!=state['screen']):
            raise ValueError('备注副本不是同版页面，复核变动')
    if not d['independent_context']:print('独立上下文标识未核实，交付时注明')
    if read(qa/'report.json').get('content_review'):
        print('交付前核对备注中的新增读数',qa/'notes-review.json')
    return actual

def deliver(folder,qa,out):
    deck=deck_for(qa)
    state=verify(folder,qa,deck)
    if out.suffix.lower()!='.pptx':raise ValueError('交付应为 PPTX')
    import hashlib
    data=deck.read_bytes()
    if hashlib.sha256(data).hexdigest()!=state['sha256']:raise ValueError('稿件已变')
    with out.open('xb') as f:f.write(data)
    print('已导出',out,state['sha256'])

if __name__=='__main__':
    check_review_source(__file__)
    p=argparse.ArgumentParser(description=__doc__)
    sub=p.add_subparsers(required=True)
    f=sub.add_parser('freeze')
    f.add_argument('qa',type=Path)
    f.add_argument('folder',type=Path)
    f.add_argument('--source',action='append',required=True,type=Path,dest='sources')
    f.add_argument('--previous',type=Path)
    f.set_defaults(fn=freeze)
    for fn in (blind,judge,deliver):
        cmd=sub.add_parser(fn.__name__)
        cmd.add_argument('folder',type=Path)
        if fn==deliver:
            cmd.add_argument('qa',type=Path)
            cmd.add_argument('out',type=Path)
        else:cmd.add_argument('note',type=Path)
        cmd.set_defaults(fn=fn)
    opts=vars(p.parse_args())
    try:opts.pop('fn')(**opts)
    except (OSError,KeyError,ValueError) as exc:p.error(str(exc))
