"""Scope, template and revision checks used by the production workflow."""
from __future__ import annotations
import json
from pathlib import Path
import re
from zipfile import ZipFile

from production import digest

def load(path):
    return json.loads(Path(path).read_text('utf-8-sig'))

def record(path, label='文件'):
    p=Path(path).expanduser().resolve()
    if not p.is_file():
        raise ValueError(f'{label}不存在或不可读 {p}')
    return dict(path=str(p),sha256=digest(p))

def checked(item, label='文件'):
    if not isinstance(item,dict) or not item.get('path') or not item.get('sha256'):
        raise ValueError(f'缺少{label}的本次记录')
    p=Path(item['path'])
    if not p.is_file() or digest(p)!=item['sha256']:
        raise ValueError(f'{label}丢失或已变化，不能沿用旧核验 {p}')
    return p

def request_hash(text):
    from hashlib import sha256
    return sha256(text.replace('\r\n','\n').strip().encode('utf8')).hexdigest()

_WHOLE=re.compile(r'(?:全[稿篇套面]|整[个份套本稿体]).{0,12}(?:改版|重做|润色|重制|重构|改稿|设计|优化|修改|排版|改写)|'
                  r'(?:改版|润色|优化|改写|排版|修改).{0,5}(?:全稿|整稿|所有页面|所有幻灯片|全套)|逐页(?:优化|改写|重[做制排构])|'
                  r'(?:重新|系统|深度)(?:优化|改版|排版|设计)|重[做制构排]|'
                  r'\b(?:redesign|rebuild|rework|entire|throughout|all slides|whole deck)\b',re.I)
_LIMIT=re.compile(r'只(?:需|要|改|动|修|调|替|把|将|对|在|做|限|处理)|仅|限于|其[余他].{0,10}(?:不动|不改|保持)|'
                  r'不要[动改].{0,6}(?:其[余他]|别处)|\bonly\b|\bjust\b|\bnothing else\b',re.I)
_TARGET=re.compile(r'第?\s*[\d一二三四五六七八九十百零〇两]+\s*[页张处]|'
                   r'封面|封底|页[眉脚码]|标题|图注|图例|图题|表注|轴标|注释|单位|字号|错[字别]|标点|日期|署名|姓名|文本框|'
                   r'\b(?:slide|page|caption|title|typo|date|footer|header)\b',re.I)
_LOCAL_EDIT=re.compile(
    r'(?:只|仅|限于)(?:需|要|能|允许|可|对|把|将|在|修|更|调|校|替|做|进行)*'
    r'(?:改|动|修|调|换|替|更|删|纠|校正|变更|统一|润色|补充|添加)|'
    r'(?:修改|改动|调整|替换|更正|修正|改成|改为|改到|换成|删除|更新|改一下)|'
    r'\b(?:edit|change|fix|update|replace|correct|adjust|remove)\b',re.I)
_NEGATED_REDESIGN=re.compile(
    r'(?:不要|无需|不用|禁止|不得|不必|不允许|别|不)(?:对)?(?:整稿|全稿|整体|其他页面)?(?:重新)?'
    r'(?:重排|重做|改版|排版|设计|优化|重构|重制)|'
    r"\b(?:do not|don['’]t|no)\s+(?:redesign|rebuild|rework)\b",re.I)

def whole_requested(text):
    return bool(_WHOLE.search(_NEGATED_REDESIGN.sub('',text)))

def needs_scope(text):
    if not _LIMIT.search(text) or whole_requested(text):
        return False
    return bool(_TARGET.search(text) and _LOCAL_EDIT.search(text))

def limited(request, scope_file, baseline):
    """Err toward full production. A page number or a supplied PPTX alone confers no exception."""
    if not scope_file:
        if needs_scope(request):
            raise ValueError('原话含限定修改，请同时提供 --base 原稿.pptx 和 --scope scope.json，不能自动按完整制作处理')
        return None
    if not baseline:
        raise ValueError('局部编辑须给 --base 原稿')
    data=load(scope_file)
    if (not isinstance(data,dict) or set(data)!={'quote','pages'} or not isinstance(data.get('quote'),str)
        or not isinstance(data.get('pages'),dict) or not data['pages']):
        raise ValueError('局改范围用 quote 记录用户限制原话，pages 按实体页记录 ids 和 change')
    quote=data['quote'].strip()
    if (not quote or quote not in request or not _LIMIT.search(quote) or not _TARGET.search(quote)
            or whole_requested(request)):
        raise ValueError('原话未明确授权小范围编辑，或还要求整体优化。请按完整制作处理，不能从模板或工作量推断局改')
    specified=set(re.findall(r'第\s*([1-9]\d*)\s*页',quote))
    if specified and not re.search(r'\d\s*(?:至|到|[-—–、,，])',quote) and not set(data['pages'])<=specified:
        raise ValueError('登记页码超出用户明确指定的小修范围')
    for page,row in data['pages'].items():
        if (not re.fullmatch('[1-9][0-9]*',page) or not isinstance(row,dict)
                or set(row)!={'ids','change'} or not isinstance(row['change'],str) or not row['change'].strip()
                or not isinstance(row['ids'],list) or not row['ids']
                or any(type(i)!=int or i<1 for i in row['ids']) or len(set(row['ids']))!=len(row['ids'])):
            raise ValueError('局改 pages 中每项需非空 change 和原件内本页对象编号 ids 数组')
    return data

def route(args, request):
    mode=args.mode or ('custom' if args.template or args.base else 'portable')
    if not args.base and re.search(
            r'(?:重新优化|优化|重排|美化|重做|润色|改版|修改).{0,9}(?:原稿|已有稿|旧稿|演示稿|(?:这份|这套|这个|这版|已有|附件中?的?)\s*PPT)'
            r'|(?:原稿|旧稿|现有演示稿|已有演示稿).{0,12}(?:优化|重做|改版|重排|修改|美化)'
            r'|(?:redesign|revise|rework|improve) (?:the |this |my )?(?:existing |attached )?(?:deck|slides|presentation)\b',
            request,re.I) and not re.search(r'(?:主题|授课|讲解|讲授|如何|介绍).{0,9}(?:优化|改版|修改)(?:演示稿|PPT)',request,re.I):
        raise ValueError('原话指向已有稿件。用 --base 指定原稿，缺原件时说明缺失，勿从空白稿代替')
    if mode=='portable' and re.search(
            r'(?:套用|保留|沿用|使用|用我给的|用所附|用附件中).{0,7}(?:校徽|母版|原模板|我的模板|自带模板|附件模板|学校模板|绿色模板|指定模板)'
            r'|(?:use|keep|preserve) (?:my |the |this )?(?:original |supplied |attached )(?:template|master)',request,re.I):
        raise ValueError('原话指定了模板或保护对象。请绑定实际 --template 或 --base，核对后再制作')
    if args.template and mode!='custom':
        raise ValueError('用户提供的模板须按 custom 打开，不得退回默认版式')
    if args.base and mode!='custom':
        raise ValueError('已有稿请用 custom，从原件副本或明确指定的新模板开始，并核对原稿')
    if mode=='custom' and not (args.template or args.base):
        raise ValueError('custom 需要 --template 或 --base，缺原件不能自行换模板')
    if args.scope and not args.base:
        raise ValueError('限定修改须同时提供 --base 原稿.pptx 和 --scope scope.json')
    if args.scope and (args.template or mode!='custom'):
        raise ValueError('原稿局改只用 --base，换模板需按完整制作处理')
    scope=limited(request,args.scope,args.base)
    for p in (args.base,args.template):
        if p is not None and p.suffix.lower() not in ('.pptx','.potx'):
            raise ValueError('请提供可读的原始 PPTX 或非宏 POTX')
    if args.base and args.base.suffix.lower()!='.pptx':
        raise ValueError('已有稿需使用实际 PPTX，POTX 用 --template')
    return mode,scope

def overview(template,scope):
    """Read the actual canvas and existing object identities without saving it."""
    from template_guard import open_template
    p=open_template(checked(template,'模板原件'))
    pages={}
    for i,slide in enumerate(p.slides,1):
        ids={}
        for sh in slide.shapes:
            if str(sh.shape_id) in ids:raise ValueError(f'模板第 {i} 页有重复对象编号')
            ids[str(sh.shape_id)]={'name':sh.name,'type':int(sh.shape_type) if sh.shape_type is not None else None}
        pages[str(i)]=dict(visible=slide._element.get('show','1') not in ('0','false'),
                           layout=slide.slide_layout.name,objects=ids)
    if scope:
        for num,row in scope['pages'].items():
            if num not in pages or not pages[num]['visible']:
                raise ValueError(f'局改范围第 {num} 页不存在或不在放映页中')
            if missing:={str(k) for k in row['ids']}-set(pages[num]['objects']):
                raise ValueError(f'第 {num} 页无对象 {sorted(missing)}。请从模板检查记录核实编号')
    return dict(width_pt=p.slide_width.pt,height_pt=p.slide_height.pt,slides=pages,
                masters=len(p.slide_masters),layouts=sum(len(m.slide_layouts) for m in p.slide_masters))

def _ids(node):
    from template_guard import objects,object_identity,signature
    result={}
    for child in objects(node):
        ident=int(object_identity(child).get('id'))
        if ident in result:raise ValueError('原件或修订稿有重复对象编号')
        result[ident]=signature(child)
    return result

def local_diff(src,out,scope):
    """An object-limited edit may touch only the named objects in the slide XML.

    Ignore ZIP timestamps and relationship ordering. In particular, editing a
    linked resource or changing page order is not a small text/position edit.
    """
    from check_pptx_style import presentation_slide_parts
    from template_guard import package_xml_signature,objects,signature
    from xml.etree import ElementTree as ET
    changed={}
    with ZipFile(src) as a,ZipFile(out) as b:
        parts=presentation_slide_parts(a)
        if parts!=presentation_slide_parts(b):
            raise ValueError('局改不得调整页序、增删页或改变实体页身份')
        targets={parts[int(n)-1]:n for n in scope['pages']}
        for name in sorted(set(a.namelist())|set(b.namelist())):
            if name not in a.namelist() or name not in b.namelist():
                raise ValueError('局改增删了包内资源 '+name)
            left,right=a.read(name),b.read(name)
            if left==right:continue
            if name not in targets:
                if name.endswith(('.xml','.rels')) and package_xml_signature(left)==package_xml_signature(right):
                    continue
                raise ValueError('局改超出授权范围 '+name)
            before,after=ET.fromstring(left),ET.fromstring(right)
            n=targets[name]
            x,y=_ids(before),_ids(after)
            if list(x)!=list(y):
                raise ValueError(f'第 {n} 页增删或重排了对象，须按实质重排处理')
            ids={k for k in x if x[k]!=y[k]}
            if unexpected:=ids-set(scope['pages'][n]['ids']):
                raise ValueError(f'第 {n} 页修改了未指定对象 {sorted(unexpected)}')
            for root in (before,after):
                parent={c:p for p in root.iter() for c in p}
                for node in list(objects(root)):parent[node].remove(node)
            if signature(before)!=signature(after):
                raise ValueError(f'第 {n} 页更改了背景、可见性或其他页面属性')
            if ids:changed[n]=sorted(ids)
    if not changed:raise ValueError('未检测到指定对象的实际变化，不能把原件当作已修改稿')
    return changed

def template_proof(config, outfile, trace, task, mapping=None):
    """Check the exact source route. Never silently substitute a default deck."""
    from template_guard import template_differences,open_template
    from pptx import Presentation
    from production import _visible
    from check_pptx_style import presentation_slide_parts
    from structural_revision import verify
    if config['mode']!='custom':
        from template_guard import protect_new
        contract=load(outfile.with_suffix('.json'))
        with ZipFile(outfile) as z:
            issues=list(protect_new(z,presentation_slide_parts(z),contract))
        if issues:raise ValueError('未保留指定原生模板 '+str(issues[:3]))
        return dict(family=config['mode'],assets=sorted(trace['assets']))
    src=checked(config['template'],'指定原件')
    original=open_template(src)
    dest=Presentation(outfile)
    if (original.slide_width,original.slide_height)!=(dest.slide_width,dest.slide_height):
        raise ValueError('输出与指定原件画幅不符')
    if config.get('scope'):
        return dict(family='scoped',changed=local_diff(src,outfile,config['scope']))
    template=(task or {}).get('template')
    if template and template['sha256']!=config['template']['sha256']:
        raise ValueError('任务文件引用的模板与启动时不一致')
    page_map=template['map'] if template else {}
    if not page_map and len(original.slides)==len(dest.slides):
        page_map={str(i):i for i in range(1,len(dest.slides)+1)}
    issues=list(template_differences(src,outfile,page_map)) if page_map else []
    if issues:raise ValueError('原稿的版式、母版或主题链已变更，核对新旧页映射 '+str(issues[:4]))
    # For brand-new pages and layout-only templates verify actual dependencies.
    from hashlib import sha256
    from template_guard import package_xml_signature
    def templates(p):
        with ZipFile(p) as z:
            return {k:package_xml_signature(z.read(k)) if k.endswith(('.xml','.rels')) else sha256(z.read(k)).hexdigest()
                    for k in z.namelist() if not k.endswith('/') and k.startswith(('ppt/slideLayouts/','ppt/slideMasters/','ppt/theme/'))}
    before,after=templates(src),templates(outfile)
    altered=sorted(k for k,v in before.items() if after.get(k)!=v)
    if not before or altered:
        raise ValueError('指定模板版式资源发生变化，核原始文件和另存过程 '+str(altered[:4]))
    unmapped=sorted(set(range(1,len(dest.slides)+1))-set(map(int,page_map)))
    for n in unmapped:
        layout=str(dest.slides[n-1].slide_layout.part.partname).lstrip('/')
        if layout not in before:
            raise ValueError(f'第 {n} 页未继承原件版式')
    proof=dict(family='custom',mapped=page_map,using_original_layout=unmapped,
               layout_parts=len(before),fixed_content='另对照实页核原图、页码、标志与固定内容')
    if config.get('base'):
        base=checked(config['base'],'原稿')
        prior=Presentation(base)
        def substance(path):
            with ZipFile(path) as z:
                return {k:package_xml_signature(z.read(k)) if k.endswith(('.xml','.rels')) else sha256(z.read(k)).hexdigest()
                        for k in z.namelist() if k.startswith(('ppt/slides/','ppt/media/','ppt/charts/','ppt/notesSlides/',
                                                              'ppt/embeddings/','ppt/slideMasters/','ppt/slideLayouts/','ppt/theme/'))
                        or k=='ppt/presentation.xml'}
        if digest(outfile)==config['base']['sha256'] or substance(outfile)==substance(base):
            raise ValueError('原稿未发现实质文件差异。无需改动可说明审查依据，不能把重存称作已优化')
        changed=(len(prior.slides)!=len(dest.slides)
                 or [s.slide_id for s in prior.slides]!=[s.slide_id for s in dest.slides]
                 or [_visible(s) for s in prior.slides]!=[_visible(s) for s in dest.slides]
                 or config['base']!=config['template'])
        if changed and not mapping:
            raise ValueError('原稿改序、增删或换模板需在 review 指定 --mapping 页映射.json')
        if mapping:
            decision=verify(base,outfile,load(mapping))
            if decision['status']!='PASS':raise ValueError('新旧页映射不符 '+str(decision['issues'][:3]))
            proof['revision']=decision
    return proof
