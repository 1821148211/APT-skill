"""Check dependencies, extract figures or run an academic-ppt-formal CLI."""
import argparse
import runpy
import sys
from pathlib import Path


SCRIPTS = Path(__file__).resolve().parent
TOOLS = ('materials','template_guard','series_check','proof', 'locate', 'compare_layout', 'package_release', 'audit_native_content', 'layout_metrics', 'measure_row_centers', 'measure_pdf_edges', 'measure_slide_layout', 'recipient_delivery', 'structural_revision', 'textbox_geometry', 'wps_edit_probe')

def dispatch(tool):
    if tool not in TOOLS:
        raise SystemExit(f'Unknown academic-ppt-formal tool: {tool}')
    sys.path.insert(0, str(SCRIPTS))
    try:
        runpy.run_path(str(SCRIPTS / f'{tool}.py'), run_name='__main__')
    finally:
        sys.path.pop(0)


def doctor(mode='portable'):
    """Read-only. No Office application is started."""
    from importlib import import_module
    from importlib.metadata import version,PackageNotFoundError
    import json
    modules={'python-pptx':'pptx','lxml':'lxml.etree','Pillow':'PIL.Image',
             'PyMuPDF':'pymupdf','openpyxl':'openpyxl'}
    report={'executable':sys.executable,'python':sys.version.split()[0],'libraries':{},'missing':[]}
    report['skill']=str(SCRIPTS.parent)
    report['in_venv']=sys.prefix!=getattr(sys,'base_prefix',sys.prefix) or hasattr(sys,'real_prefix')
    if sys.version_info<(3,10):
        report['missing'].append('Python 3.10+')
        report['help']='请切换到 Python 3.10 或更高版本后再运行。'
        print(json.dumps(report,ensure_ascii=False,indent=2))
        return 1
    requirements=SCRIPTS.parent/'requirements.txt'
    minimum={name:tuple(map(int,v.split('.'))) for line in requirements.read_text('utf8').splitlines()
             if '>=' in line for name,v in [line.strip().split('>=',1)]}
    for package,module in modules.items():
        try:
            import_module(module)
            installed=report['libraries'][package]=version(package)
            if package in minimum:
                import re
                parts=re.match(r'^(\d+)\.(\d+)(?:\.(\d+))?',installed)
                if not parts or tuple(map(int,parts.groups('0')))<minimum[package]:
                    report['missing'].append(package)
        except (ImportError,OSError,PackageNotFoundError,AttributeError) as exc:
            report['missing'].append(package)
            report['libraries'][package]=str(exc)
    if report['missing']:
        import shlex
        if sys.platform=='win32':
            exe="& '"+sys.executable.replace("'","''")+"'"
            report['shell']='PowerShell'
        else:
            exe=shlex.quote(sys.executable)
            report['shell']='sh'
        if not report['in_venv']:
            env=Path('ppt-env')
            i=1
            while env.exists() or env.is_symlink():
                i+=1;env=Path(f'ppt-env-{i}')
            report['create_env']=exe+' -m venv '+str(env)
            exe=("& './"+str(env)+"/Scripts/python.exe'" if sys.platform=='win32'
                 else './'+str(env)+'/bin/python')
        req=("'"+str(requirements).replace("'","''")+"'" if sys.platform=='win32' else shlex.quote(str(requirements)))
        report['install']=exe+' -m pip install --only-binary=:all: -r '+req
        path=str(SCRIPTS/'run.py')
        name="'"+path.replace("'","''")+"'" if sys.platform=='win32' else shlex.quote(path)
        report['retry']=exe+' -B -X utf8 '+name+' doctor --mode '+mode
        report['help']='仅提示，不自动安装。有 create_env 时在可写工作区先新建环境。按 install、retry 顺序执行。离线补装用可信 wheel 目录，见 references/fieldwork.md。'
    if sys.platform=='win32':
        try:
            import_module('win32com.client')
            report['wps_bridge']='pywin32 available, WPS not started'
        except (ImportError,OSError):
            report['wps_bridge']='WPS 渲染需要 pywin32，或使用 LibreOffice 的 --engine office'
    else:
        report['wps_bridge']='use proof --engine office'
    report['mode']=mode
    if sys.platform=='win32':
        import os,winreg
        root=Path(os.environ.get('WINDIR','C:/Windows'))/'Fonts'
        report['font_files']={f:(root/f).is_file() for f in ('arial.ttf','msyh.ttc','wingding.ttf')}
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,r'KWPP.Application\CLSID') as key:
                report['wps_registration']=winreg.QueryValueEx(key,None)[0]
        except OSError:report['wps_registration']='未找到 KWPP 注册信息，请用实际导出验证'
    if 'font_files' in report:
        report['font_review']=[n for n,ok in report['font_files'].items() if not ok]
        if report['font_review']:
            report['font_help']='文件未在系统字体目录发现。核对用户字体和导出后的字形，检查中文断行、符号及数字，不自动装字体。'
    else:
        report['font_help']='字体未实测。核对中文、Arial 和 Wingdings 替换后的字形与断行。'
    from shutil import which
    report['soffice']=which('soffice')
    report['scope']='已查模块与依赖下限，渲染器仅查注册和命令路径。放映与实际导出另验。'
    if mode in ('blue','paper','sample','research'):
        from hashlib import sha256
        # Read assets only for the explicitly selected protected path.
        if report['missing']:
            report['assets']='请先安装缺失依赖'
        else:
            from template_guard import donor_path,RULE
            assets=report['assets']={}
            roles = ('body',) if mode == 'sample' else ('body','closing')
            if mode == 'paper':
                roles += ('paper_opening',)
            for role in roles:
                path=donor_path(role)
                try:
                    state='ok' if sha256(path.read_bytes()).hexdigest()==RULE[role]['sha256'] else '指纹不符'
                except OSError:state='缺失或不可读'
                assets[role]=dict(path=str(path),status=state)
                if state!='ok':report['missing'].append(role)
            report['asset_help']='paper_opening 仅单篇需要。通过 ACADEMIC_PPT_FORMAL_ASSETS 指向配套模板根目录，保留校验基准子目录。'
    print(json.dumps(report,ensure_ascii=False,indent=2))
    return int(bool(report['missing']))


def context_figures(page,regions):
    """Find caption-delimited candidates, including page-drawn symbols or vector-only panels.
    These are review aids, not replacements for a manual caption and axes check.
    """
    import re,pymupdf as pdf
    from PIL import Image,ImageChops
    W,H=page.rect.width,page.rect.height
    blocks=[(pdf.Rect(r[:4])*page.rotation_matrix,r[4].strip()) for r in page.get_text('blocks')
            if len(r)>6 and r[6]==0 and r[4].strip()]
    captions=[(r,t) for r,t in blocks if re.match(
        r'^(?:(?:supplementary|extended data)\s*)?(?:fig(?:ure)?\.?|图)\s*[AS附]?\s*\d+(?:\s*[|:：.．、–—-]|\s+[A-Za-z一-鿿])',t,re.I)
        and len(t)>7 and r.y0>H*.1]
    for cap,caption in captions:
        # Determine whether the text on the opposite side is a separate column.
        above=[r for r in regions if 0<=cap.y0-r.y1<=H*.12 and r.x0<cap.x1 and r.x1>cap.x0]
        wide=(cap.width>W*.56 or any(r.width>W*.54 for r in above)
              or any(r.width>W*.58 and r.y1<=cap.y0 and r.y1>cap.y0-H*.46 and
                     not any(k.y0>r.y1 and k.y1<cap.y0 and len(t)>180 for k,t in blocks)
                     for r in regions))
        narrow=not wide and cap.width<W*.51 and (cap.x0>=W*.49 or cap.x1<=W*.51)
        x0,x1=(max(0,cap.x0-6),min(W,cap.x1+6)) if narrow else (0,W)
        # Exclude preceding paragraphs, running heads and footnotes. Avoid using
        # image placement bounds as a bottom edge: charts often extend below them.
        lower=cap.y0-1
        fences=[r.y1 for r,t in blocks if r.x1>x0 and r.x0<x1 and r.y1<lower and
                ((r.y1<=H*.062 and (len(t)>30 or r.width>W*.48))
                 or (r.width>min(.28*W,.64*(x1-x0)) and len(t)>155 and
                     len(re.findall(r'[A-Za-z]{4,}|[一-鿿]',t))>15))]
        top=max(fences,default=0)+1.5
        if lower-top<40:continue
        # Trim only white margins. A separator rule outside the figure is not data.
        region=pdf.Rect(x0,top,x1,lower)
        pix=page.get_pixmap(matrix=pdf.Matrix(1.5,1.5),clip=region,colorspace=pdf.csGRAY,alpha=False)
        im=Image.frombytes('L',(pix.width,pix.height),pix.samples)
        ink=ImageChops.invert(im).point([0]*9+[255]*247)
        if not ink.getbbox():continue
        l,t,r,b=ink.getbbox()
        if b-t<48 or r-l<48:continue
        if t<9 and r-l>.75*pix.width:
            for pos in range(t+1,min(t+7,b)):
                if not ink.crop((0,pos,pix.width,min(pos+5,b))).getbbox():
                    ink.paste(0,(0,0,pix.width,pos+1));break
            if not ink.getbbox():continue
            l,t,r,b=ink.getbbox()
        box=pdf.Rect((pix.x+l)/1.5-2,(pix.y+t)/1.5-2,(pix.x+r)/1.5+2,(pix.y+b)/1.5+2)&region
        if box.height>=36 and box.width>=36:
            yield box,caption[:90].replace('\n',' ')


def context_map(image,path):
    """A separate coordinate ruler. Never draw the ruler over material used on the slide."""
    from PIL import Image,ImageDraw
    im=image.copy()
    im.thumbnail((1000,960))
    w,h=im.size
    out=Image.new('RGB',(w+70,h+50),'white')
    out.paste(im,(35,25))
    draw=ImageDraw.Draw(out)
    for i in range(11):
        x,y=round(35+i*w/10),round(25+i*h/10)
        for top in (0,h+25):
            draw.text((x-8,top+7),str(i*10),fill='#30455d')
        for left in (3,w+42):
            draw.text((left,y-6),str(i*10),fill='#30455d')
    draw.rectangle((34,24,w+35,h+25),outline='#a2afbd')
    out.save(path)


def checked_pages(doc,pages):
    if doc.needs_pass:
        raise ValueError('PDF 需先解锁。请在有权访问的阅读器中另存可读取的副本。')
    seq=list(dict.fromkeys(pages))
    bad=[n for n in seq if type(n)!=int or not 1<=n<=len(doc)]
    if bad:
        raise ValueError(f'PDF 实体页为 1 到 {len(doc)}，请修正页码 {bad}。本次尚未提取。')
    return seq


def write_outputs(payload):
    """Write one set of fresh artifacts. Never replace an existing file."""
    paths=set()
    for path,_ in payload:
        if path.exists() or path.is_symlink() or path.resolve() in paths:
            raise ValueError(f'保留已有文件，输出不能重名，请换新文件名 {path}')
        paths.add(path.resolve())
    created=[]
    try:
        for path,data in payload:
            with path.open('xb') as stream:
                created.append(path)
                stream.write(data)
    except BaseException:
        for path in created:
            try:path.unlink(missing_ok=True)
            except OSError:print('本次文件未完成，请检查',path,file=sys.stderr)
        raise


def _commit_files(pairs,base,*,cache=False):
    """Publish complete files only. Recover prior cache bytes on a failed batch."""
    from shutil import copyfileobj
    from tempfile import mkdtemp
    base=base.resolve()
    todo=[]
    for draft,dst in pairs:
        if dst.is_symlink() or not dst.resolve().is_relative_to(base):
            raise ValueError(f'目标路径不是普通文件位置，请换目录：{dst}')
        if dst.exists():
            if not dst.is_file():raise ValueError(f'目标位置被目录占用：{dst}')
            if draft.read_bytes()==dst.read_bytes():continue
            if not cache:raise ValueError(f'保留已有同名异内容文件 {dst}。请换一个新的输出目录。')
        todo.append((draft,dst,dst.exists()))
    saved=[]
    created=[]
    backup=None
    try:
        for draft,dst,replace in todo:
            dst.parent.mkdir(parents=True,exist_ok=True)
            if replace:
                if backup is None:backup=Path(mkdtemp(prefix='prior-cache-',dir=base))
                prior=backup/(str(len(saved))+'-'+dst.name)
                dst.rename(prior)
                saved.append((prior,dst))
            with draft.open('rb') as inp,dst.open('xb') as out:
                created.append(dst)
                copyfileobj(inp,out)
    except BaseException:
        for path in reversed(created):
            try:path.unlink(missing_ok=True)
            except OSError:print('未能移除本轮未完成文件',path,file=sys.stderr)
        for prior,dst in reversed(saved):
            try:
                if dst.exists():raise FileExistsError(str(dst))
                prior.rename(dst)
            except OSError:print('旧缓存保留在',prior,'，原位置',dst,file=sys.stderr)
        raise
    if saved:print('已重建变动的缓存。旧文件保留在',backup,file=sys.stderr)


def figures(source,folder,pages):
    """Preserve previously reviewed crops when a user repeats a command."""
    from tempfile import TemporaryDirectory
    with TemporaryDirectory() as d:
        work=Path(d)
        from contextlib import redirect_stdout
        from io import StringIO
        log=StringIO()
        with redirect_stdout(log):_extract_figures(source,work,pages)
        pairs=[(p,folder/p.relative_to(work)) for p in work.rglob('*') if p.is_file()]
        _commit_files(pairs,folder)
        print(log.getvalue().replace(str(work),str(folder)),end='')


def _extract_figures(source,folder,pages):
    """Render PDF image placements in page coordinates so overlaid legends are included."""
    import json
    from hashlib import sha256
    import pymupdf as pdf
    from PIL import Image,ImageDraw
    raw=source.read_bytes()
    digest=sha256(raw).hexdigest()
    out=folder/digest
    out.mkdir(exist_ok=True,parents=True)
    with pdf.open(stream=raw,filetype='pdf') as doc:
        for n in checked_pages(doc,pages):
            page=doc[n-1]
            regions=[]
            for item in page.get_image_info():
                box=(pdf.Rect(item['bbox'])*page.rotation_matrix)&page.rect
                if box.is_empty or min(box.width,box.height)<24:continue
                if any(box==r for r in regions):continue
                regions.append(box)
            # Always show the whole source page to expose labels outside the candidate box.
            whole=page.get_pixmap(alpha=False)
            proof=Image.frombytes('RGB',(whole.width,whole.height),whole.samples)
            pen=ImageDraw.Draw(proof)
            manifest=[]
            for i,box in enumerate(regions,1):
                name=f'p{n:04d}-{i:02d}.png'
                scale=min(4.5,3000/max(box.width,box.height))
                crop=page.get_pixmap(matrix=pdf.Matrix(scale,scale),clip=box,alpha=False)
                png=crop.tobytes('png')
                (out/name).write_bytes(png)
                pen.rectangle(tuple(box),outline='#bf2845',width=2)
                pen.text((box.x0+3,box.y0+3),str(i),fill='#bf2845')
                manifest.append(dict(name=name,box=list(box),sha256=sha256(png).hexdigest()))
                print('候选',out/name,tuple(round(x,1) for x in box))
            candidates=[]
            for j,(box,caption) in enumerate(context_figures(page,regions),1):
                name=f'p{n:04d}-context-{j:02d}.png'
                scale=min(5,3600/max(box.width,box.height))
                pix=page.get_pixmap(matrix=pdf.Matrix(scale,scale),clip=box,alpha=False)
                png=pix.tobytes('png')
                (out/name).write_bytes(png)
                context_map(Image.open(out/name),out/f'p{n:04d}-ruler-{j:02d}.png')
                candidates.append(dict(name=name,caption=caption,box=list(box),sha256=sha256(png).hexdigest()))
                print('图注上方候选',name,'配套 ruler 仅供读百分比，不入稿。核边缘和图注。')
            proof.save(out/f'p{n:04d}-map.png')
            (out/f'p{n:04d}-figures.json').write_text(json.dumps(dict(pdf=digest,page=n,
                rotation=page.rotation,figures=manifest,context=candidates),indent=2,ensure_ascii=False),'utf8')
            print('对照',out/f'p{n:04d}-map.png','。序号是页面图片顺序。检查图注、轴、全部分图和外置标注。' if regions else '。无可提取位图，按整页定位矢量图。')





def source_pages(source,folder,pages,dpi=180):
    from hashlib import sha256
    import pymupdf as pdf
    import json
    if not 72<=dpi<=600:
        raise ValueError('Use 72 to 600 dpi')
    raw=source.read_bytes()
    digest=sha256(raw).hexdigest()
    key=sha256(f'{digest}/{dpi}/{pdf.VersionBind}/v1'.encode()).hexdigest()
    out=folder/key
    from tempfile import TemporaryDirectory
    with pdf.open(stream=raw,filetype='pdf') as doc, TemporaryDirectory() as tmp:
        jobs=[]
        outputs=[]
        for n in checked_pages(doc,pages):
            path=out/f'p{n:04d}'
            meta=path.with_suffix('.json')
            png=path.with_suffix('.png')
            txt=path.with_suffix('.txt')
            params=dict(sha256=digest,page=n,dpi=dpi,renderer=pdf.VersionBind)
            try:
                record=json.loads(meta.read_text('utf8'))
                if record==dict(params,png=sha256(png.read_bytes()).hexdigest(),
                                text=sha256(txt.read_bytes()).hexdigest()):
                    outputs.append((n,'reuse',png))
                    continue
            except (OSError,ValueError):
                pass
            page=doc[n-1]
            image=page.get_pixmap(dpi=dpi,alpha=False).tobytes('png')
            text=page.get_text().encode('utf8')
            metadata=json.dumps(dict(params,png=sha256(image).hexdigest(),
                                     text=sha256(text).hexdigest())).encode('utf8')
            for dst,data in ((png,image),(txt,text),(meta,metadata)):
                draft=Path(tmp)/dst.name
                draft.write_bytes(data)
                jobs.append((draft,dst))
            outputs.append((n,'new',png))
        _commit_files(jobs,folder,cache=True)
    yield from outputs


if __name__ == '__main__':
    sys.path.insert(0, str(SCRIPTS))
    if sys.argv[1:2]==['figures']:
        ap=argparse.ArgumentParser(description='Locate and render PDF image candidates, pages start at 1')
        ap.add_argument('source',type=Path)
        ap.add_argument('folder',type=Path)
        ap.add_argument('pages',type=int,nargs='+')
        try:
            figures(**vars(ap.parse_args(sys.argv[2:])))
        except (OSError,ValueError,RuntimeError,ImportError) as exc:
            ap.error(f'请核对 PDF、实体页码和可写目录。{exc}')
        raise SystemExit(0)
    if sys.argv[1:2]==['source_pages']:
        sys.argv.pop(1)
        ap=argparse.ArgumentParser(description=__doc__)
        ap.add_argument('source',type=Path)
        ap.add_argument('folder',type=Path)
        ap.add_argument('pages',type=int,nargs='+')
        ap.add_argument('--dpi',type=int,default=180)
        try:
            for n,status,path in source_pages(**vars(ap.parse_args())):
                print(n,status,path)
        except (OSError,ValueError,RuntimeError,ImportError) as exc:
            ap.error(f'请核对 PDF、实体页码和可写目录。{exc}')
        raise SystemExit(0)
    if len(sys.argv)>1 and sys.argv[1] in TOOLS:
        dispatch(sys.argv.pop(1))
        raise SystemExit(0)

    ap=argparse.ArgumentParser(description='原生制作工具。独立命令有 '+', '.join(TOOLS)+', figures, source_pages')
    sub=ap.add_subparsers(dest='cmd',required=True)
    sub.add_parser('doctor').add_argument('--mode',default='portable',choices=['portable','sample','paper','research','blue'])
    sub.add_parser('guide')
    design=sub.add_parser('design')
    group=design.add_mutually_exclusive_group()
    group.add_argument('--text',type=Path,help='按段落编号查看原文')
    group.add_argument('--draft',type=Path,help='核对实稿中可提取的文字、数据和图表强调')
    group.add_argument('--api',help='按名称查参数')
    group.add_argument('--paper',type=Path,help='查图表及正文引用位置')
    group.add_argument('--task',nargs='?',const='all',help='按证据关系查部件，省略名称列出关系')
    design.add_argument('--basis',type=Path,help='和 --draft 配合使用，提供单页依据的 UTF-8 原文')
    design.add_argument('--page',type=int,help='与 --basis 合用，实体页从 1 开始')
    design.add_argument('--prose',choices=['background','strategy','mechanism','contribution','sketch'])
    design.add_argument('--focus',help='筛选图号、表号或相关段落术语')
    args=ap.parse_args()
    if args.cmd=='doctor':raise SystemExit(doctor(args.mode))
    if args.cmd=='guide':print((SCRIPTS.parent/'SKILL.md').read_text('utf8'))
    if args.cmd=='design':
        from locate import ROUTES,design_scan
        if (args.basis or args.page is not None) and not (args.basis and args.draft and args.page is not None):
            ap.error('--basis、--page 和 --draft 需同时使用')
        if args.text or args.draft:
            if args.focus or args.prose:ap.error('筛选选项仅用于 PDF')
            if args.text:
                for i,para in enumerate(args.text.read_text('utf-8-sig').splitlines(),1):
                    if para.strip():print(i,para)
            else:
                from pptx import Presentation
                from content_probe import visible_text
                from reading import first_read,readback
                from proof import layout_for
                deck=Presentation(args.draft)
                if args.basis and not 1<=args.page<=len(deck.slides):ap.error('所选页不存在')
                if args.basis:print('原文',args.basis.read_text('utf-8-sig'))
                alerts=[]
                views={v['slide']:v for v in first_read(deck,layout_for(args.draft,alerts))}
                for alert in alerts:print(alert['fix'])
                for n,slide in enumerate(deck.slides,1):
                    if args.page is not None and n!=args.page:continue
                    print('第',n,'页',visible_text(slide))
                    if n in views:
                        for line in readback([views[n]]):print(line)
            raise SystemExit(0)
        if args.prose:
            if not args.paper:ap.error('--prose 配合 --paper')
            from locate import show_prose
            show_prose(args.paper,args.focus,args.prose)
            raise SystemExit(0)
        if args.focus and not args.paper:ap.error('--focus 配合 --paper')
        if args.paper:
            try:design_scan(args.paper,args.focus)
            except (OSError,RuntimeError,ValueError) as exc:ap.error(str(exc))
            raise SystemExit(0)
        if not args.api:
            task=args.task or 'all'
            selected=({task:ROUTES[task]} if task in ROUTES else
                      {k:v for k,v in ROUTES.items() if task=='all' or task in ' '.join(v)})
            if not selected:ap.error('未找到该用途，运行 design 查看部件表')
            for key,(purpose,*names) in selected.items():print(key,purpose,' · '.join(names))
            if task=='all':raise SystemExit(0)
            queries=dict.fromkeys(name for row in selected.values() for name in row[1:])
        else:queries=[args.api]
        import research, materials
        import inspect, diagrams, studio, research_layout, evidence_parts, composition, visual_data, whole_page
        owners=(diagrams,studio,research,materials,materials.Paper,studio.Talk,studio.Page,research_layout,evidence_parts,composition,visual_data,whole_page)
        for query in queries:
            prefix,_,name=query.rpartition('.')
            for owner in owners:
                if prefix and prefix.split('.')[-1]!=owner.__name__:continue
                obj=getattr(owner,name,None)
                if not name.startswith('_') and callable(obj):
                    label=query if prefix else owner.__name__+'.'+name
                    print(label+str(inspect.signature(obj)))
                    doc=inspect.getdoc(obj) or ''
                    if args.api:print(doc)
                    elif doc:print(' ',doc.splitlines()[0])
                    break
            else:ap.error('没有找到该接口 '+query)
